const test = require('node:test');
const assert = require('node:assert/strict');

// PL-802 (D-3553): every non-job appointment write refuses a timesheet code before any HTTP call.
for (const k of ['RUN_SYNC_AUDIENCE', 'GRAPH_CLIENT_ID', 'GRAPH_CLIENT_SECRET', 'GRAPH_TENANT_ID',
  'SERVICETITAN_CLIENT_ID', 'SERVICETITAN_CLIENT_SECRET', 'SERVICETITAN_TENANT_ID', 'GOOGLE_SPREADSHEET_ID']) {
  process.env[k] = 'test';
}
delete process.env.ST_STRICT_EXTERNALDATA;

const SERVICETITAN = require.resolve('../src/api/servicetitan');
let servicetitan;
// A fresh module empties its token cache, so every "no token or fetch call" assertion can see a token fetch.
// Reloaded before each test and again by each stub(), so each loop iteration inside a test starts cold too.
function freshServicetitan() {
  delete require.cache[SERVICETITAN];
  servicetitan = require(SERVICETITAN);
}
test.beforeEach(freshServicetitan);
const { mapEventToServiceTitanPayloads } = require('../src/services/mapping');

const block = (id, over = {}) => ({
  id, active: true, technicianId: 100, name: 'Old', summary: null, timesheetCodeId: 0, showOnTechnicianSchedule: true,
  clearTechnicianView: false, clearDispatchBoard: false, removeTechnicianFromCapacityPlanning: true, ...over,
});
const data = (over = {}) => ({
  technicianId: '100', start: '2026-12-22T10:00:00.000-06:00', duration: '01:00:00', name: 'Block',
  allDay: false, showOnTechnicianSchedule: true, clearDispatchBoard: false, clearTechnicianView: false,
  removeTechnicianFromCapacityPlanning: true, active: true, ...over,
});

/** Counts every fetch (token included) and answers like ServiceTitan. */
function stub(records = [block(5)]) {
  freshServicetitan();
  const store = new Map(records.map((r) => [String(r.id), r]));
  const calls = [];
  const logs = [];
  global.fetch = async (url, options = {}) => {
    const reply = (status, body) => new Response(body === undefined ? null : JSON.stringify(body), { status });
    if (url.includes('auth.servicetitan.io')) {
      calls.push({ url, method: 'TOKEN', body: null });
      return reply(200, { access_token: 't', expires_in: 900 });
    }
    calls.push({ url, method: options.method || 'GET', body: options.body ? JSON.parse(options.body) : null });
    const id = (url.match(/non-job-appointments\/(\d+)/) || [])[1];
    if (options.method === 'POST') { store.set('901', block(901)); return reply(200, { id: 901 }); }
    if (options.method === 'PUT') store.set(id, { ...store.get(id), ...JSON.parse(options.body) });
    return store.has(id) ? reply(200, store.get(id)) : reply(404, {});
  };
  const quiet = async (fn) => {
    const saved = [console.log, console.warn, console.error];
    console.log = (...a) => logs.push(a);
    console.warn = (...a) => logs.push(a);
    console.error = (...a) => logs.push(a);
    try { return await fn(); } finally { [console.log, console.warn, console.error] = saved; }
  };
  const refusals = () => logs.filter((l) => l[0] === 'servicetitan.nonjob.timesheet_code_refused');
  return { calls, logs, quiet, refusals };
}

const isRefusal = (err) => err && err.code === 'NONJOB_TIMESHEET_CODE_REFUSED';

test('create carrying a timesheet code is refused, logged, and makes no HTTP call', async () => {
  const s = stub();
  await assert.rejects(s.quiet(() => servicetitan.createNonJob(data({ timesheetCodeId: 307 }))), isRefusal);
  assert.equal(s.calls.length, 0);
  assert.equal(s.refusals().length, 1);
  assert.deepEqual(s.refusals()[0][1].fields, ['timesheetCodeId']);
});

test('update carrying a timesheet code is refused before the GET, logged, and makes no HTTP call', async () => {
  const s = stub();
  await assert.rejects(s.quiet(() => servicetitan.updateNonJob(5, data({ timesheetCodeId: '307' }))), isRefusal);
  assert.equal(s.calls.length, 0);
  assert.equal(s.refusals().length, 1);
  assert.equal(s.refusals()[0][1].appointmentId, '5');
});

test('any timesheet or pay field is refused, nested too (case-insensitive)', async () => {
  for (const extra of [{ TimesheetCode: 642061206 }, { timesheetCodeId: { id: 307 } }, { payType: 'Paid' },
    { externalData: { payrollCode: 1 } }]) {
    const s = stub();
    await assert.rejects(s.quiet(() => servicetitan.createNonJob(data(extra))), isRefusal);
    assert.equal(s.calls.length, 0, JSON.stringify(extra));
  }
});

test('the ServiceTitan write seam itself refuses a body with a timesheet code (POST, PUT, PATCH), no HTTP call', async () => {
  for (const [method, endpoint] of [['POST', '/non-job-appointments'], ['PUT', '/non-job-appointments/5'],
    ['PATCH', '/non-job-appointments/5']]) {
    const s = stub();
    await assert.rejects(s.quiet(() => servicetitan.stApiRequest(endpoint, {
      method, body: JSON.stringify({ ...data(), timesheetCodeId: 307 }),
    })), isRefusal);
    assert.equal(s.calls.length, 0, method);
  }
});

test('null, 0 and an absent code mean "no code" and are written normally', async () => {
  for (const extra of [{}, { timesheetCodeId: null }, { timesheetCodeId: 0 }]) {
    const s = stub();
    const res = await s.quiet(() => servicetitan.createNonJob(data(extra)));
    assert.equal(res.id, 901);
    const post = s.calls.find((c) => c.method === 'POST');
    assert.ok(!('timesheetCodeId' in post.body));
    assert.equal(s.refusals().length, 0);
  }
});

test('a normal update (GET, merge, PUT) passes and sends no timesheet code', async () => {
  const s = stub([block(5, { timesheetCodeId: 307 })]);
  const res = await s.quiet(() => servicetitan.updateNonJob(5, data()));
  assert.equal(res.status, 'updated');
  const put = s.calls.find((c) => c.method === 'PUT');
  assert.ok(put);
  assert.ok(!('timesheetCodeId' in put.body));
  assert.equal(s.refusals().length, 0);
});

test('ST_TIMESHEET_CODE_ID set (307) has no effect: payloads and writes carry no code, nothing is refused', async () => {
  process.env.ST_TIMESHEET_CODE_ID = '307';
  try {
    const [payload] = mapEventToServiceTitanPayloads({
      subject: 'Block', showAs: 'busy', isAllDay: false,
      start: '2026-12-22T16:00:00Z', end: '2026-12-22T17:00:00Z',
    }, { st_technician_id: '100', st_timesheet_code_id: '307' });
    assert.ok(!Object.keys(payload).some((k) => /timesheet/i.test(k)));
    const s = stub();
    await s.quiet(() => servicetitan.createNonJob(payload));
    await s.quiet(() => servicetitan.updateNonJob(5, payload));
    const writes = s.calls.filter((c) => c.method === 'POST' || c.method === 'PUT');
    assert.equal(writes.length, 2);
    for (const w of writes) assert.ok(!JSON.stringify(w.body).includes('307'), w.method);
    assert.equal(s.refusals().length, 0);
  } finally {
    delete process.env.ST_TIMESHEET_CODE_ID;
  }
});

// Codex review (PL-802, P2): a body that is not a JSON string or a plain object could carry a code past the scan.
test('a non-job write whose body is not a JSON string or a plain object is refused, no token or fetch call', async () => {
  const json = JSON.stringify({ ...data(), timesheetCodeId: 307 });
  const clean = JSON.stringify(data());
  const bodies = {
    buffer: Buffer.from(json),
    uint8array: new TextEncoder().encode(json),
    arraybuffer: new TextEncoder().encode(clean).buffer,
    cleanBuffer: Buffer.from(clean),
    urlSearchParams: new URLSearchParams({ timesheetCodeId: '307' }),
    blob: new Blob([json]),
    unparsable: '{"timesheetCodeId":307',
  };
  for (const [name, body] of Object.entries(bodies)) {
    const s = stub();
    await assert.rejects(s.quiet(() => servicetitan.stApiRequest('/non-job-appointments', { method: 'POST', body })),
      isRefusal, name);
    assert.equal(s.calls.length, 0, name);
    assert.equal(s.refusals().length, 1, name);
  }
});

test('a DELETE with a timesheet field in its body is refused, no HTTP call', async () => {
  const s = stub();
  await assert.rejects(s.quiet(() => servicetitan.stApiRequest('/non-job-appointments/5', {
    method: 'DELETE', body: JSON.stringify({ timesheetCodeId: 307 }),
  })), isRefusal);
  assert.equal(s.calls.length, 0);
});

test('a plain DELETE (no body) passes', async () => {
  const s = stub();
  await s.quiet(() => servicetitan.deleteNonJob(5));
  assert.equal(s.calls.filter((c) => c.method === 'DELETE').length, 1);
  assert.equal(s.refusals().length, 0);
});
