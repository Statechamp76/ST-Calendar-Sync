const test = require('node:test');
const assert = require('node:assert/strict');

// Dummy settings: every network call in this file goes to the fetch stub below.
for (const k of ['RUN_SYNC_AUDIENCE', 'GRAPH_CLIENT_ID', 'GRAPH_CLIENT_SECRET', 'GRAPH_TENANT_ID',
  'SERVICETITAN_CLIENT_ID', 'SERVICETITAN_CLIENT_SECRET', 'SERVICETITAN_TENANT_ID', 'GOOGLE_SPREADSHEET_ID']) {
  process.env[k] = 'test';
}
process.env.ST_TIMESHEET_CODE_ID = '642061206'; // set on the live service; must be ignored
delete process.env.ST_STRICT_EXTERNALDATA;
delete process.env.ST_CLEAR_DISPATCH_BOARD;
delete process.env.DISABLE_HUDDLE_SYNC;

const servicetitan = require('../src/api/servicetitan');
const stateStore = require('../src/services/stateStore');
const { processUserEvents, createSummary } = require('../src/services/sync');
const { isOurSyncLikeAppointment } = require('../src/services/cleanup');
const { normalizeGraphEvent, getEventDedupeKey, getStableEventKey } = require('../src/utils/normalize');

const USER = { outlook_upn: 'tech@example.com', st_technician_id: '100' };
const rawEvent = (over = {}) => ({
  id: 'gid-1',
  iCalUId: 'uid-1',
  subject: 'Block',
  start: { dateTime: '2026-12-16T16:00:00', timeZone: 'UTC' },
  end: { dateTime: '2026-12-16T17:00:00', timeZone: 'UTC' },
  showAs: 'busy',
  lastModifiedDateTime: '2026-12-08T12:00:00Z',
  ...over,
});
const block = (id, over = {}) => ({
  id, active: true, technicianId: 100, name: 'Old', summary: null, timesheetCodeId: 0, showOnTechnicianSchedule: true,
  clearTechnicianView: false, clearDispatchBoard: false, removeTechnicianFromCapacityPlanning: true, ...over,
});

/**
 * In-memory ServiceTitan + EventMap. `failGet(id, nth)` answers a status to fail that GET with (no retries: 403/404).
 */
function harness({ blocks = [], mapping = null, failGet = () => 0, failPut = () => 0, dropCapacity = false } = {}) {
  const records = new Map(blocks.map((b) => [String(b.id), b]));
  const calls = [];
  const gets = {};
  const saved = [];
  const logs = [];
  let map = mapping;
  let nextId = 900;
  const reply = (status, body) => new Response(body === undefined ? null : JSON.stringify(body), { status });

  global.fetch = async (url, options = {}) => {
    if (url.includes('auth.servicetitan.io')) return reply(200, { access_token: 't', expires_in: 900 });
    const { method } = options;
    const id = (url.match(/non-job-appointments\/(\d+)/) || [])[1];
    const body = options.body ? JSON.parse(options.body) : null;
    calls.push({ method, id, body });
    if (method === 'POST') {
      nextId += 1;
      records.set(String(nextId), { ...block(nextId), ...body, ...(dropCapacity ? { removeTechnicianFromCapacityPlanning: false } : {}) });
      return reply(200, { id: nextId });
    }
    if (method === 'GET' && !id) return reply(200, { data: [] });
    if (method === 'GET') {
      gets[id] = (gets[id] || 0) + 1;
      const status = failGet(id, gets[id]);
      if (status) return reply(status, {});
    }
    if (!records.has(id)) return reply(404, {});
    if (method === 'PUT') {
      if (failPut(id)) return reply(failPut(id), {});
      records.set(id, { ...records.get(id), ...body, ...(dropCapacity ? { removeTechnicianFromCapacityPlanning: false } : {}) });
    }
    if (method === 'DELETE') {
      records.delete(id);
      return reply(204);
    }
    return reply(200, records.get(id));
  };

  stateStore.getEventMap = async () => map;
  stateStore.markEventMapRolledBack = async () => {};
  stateStore.upsertEventMap = async (_upn, _key, ids, hash) => {
    saved.push({ ids: ids.map(String), hash });
    map = { st_nonjob_ids_json: JSON.stringify(ids.map(String)), last_hash: hash };
  };

  const run = async (event) => {
    const summary = createSummary();
    const log = console.log;
    const warn = console.warn;
    console.log = (...a) => logs.push(a);
    console.warn = (...a) => logs.push(a);
    try {
      await processUserEvents(USER, [event], summary);
    } finally {
      console.log = log;
      console.warn = warn;
    }
    return summary;
  };
  const of = (method) => calls.filter((c) => c.method === method);
  return { run, of, saved, logs, records, calls };
}
const mapped = (ids, hash = 'old') => ({ st_nonjob_ids_json: JSON.stringify(ids), last_hash: hash });
const keyOf = (event) => getEventDedupeKey(normalizeGraphEvent(event));
const capacityLog = (h) => h.logs.filter((l) => l[0] === 'sync.capacity.readback').map((l) => JSON.parse(l[1]));

test('create: no timesheet code, Remove from Dispatch Board false, capacity true; read-back counted', async () => {
  const h = harness();
  const summary = await h.run(rawEvent());
  assert.equal(h.of('POST').length, 1);
  const { body } = h.of('POST')[0];
  assert.ok(!('timesheetCodeId' in body));
  assert.equal(body.clearDispatchBoard, false);
  assert.equal(body.removeTechnicianFromCapacityPlanning, true);
  assert.deepEqual(summary.capacity, { sent: 1, kept: 1, droppedIds: [], unreadIds: [] });
  assert.deepEqual(capacityLog(h), [{ sent: 1, kept: 1, droppedIds: [], unreadIds: [] }]);
});

test('update: GET, merge, PUT keeps the office fields and the capacity box, sends no timesheet code', async () => {
  const h = harness({
    blocks: [block(5, { summary: 'office note', showOnTechnicianSchedule: false, clearTechnicianView: true, timesheetCodeId: 77 })],
    mapping: mapped(['5']),
  });
  const summary = await h.run(rawEvent());
  assert.deepEqual(h.calls.filter((c) => c.id === '5').map((c) => c.method), ['GET', 'PUT', 'GET']);
  const { body } = h.of('PUT')[0];
  assert.ok(!('timesheetCodeId' in body));
  assert.equal(body.summary, 'office note');
  assert.equal(body.showOnTechnicianSchedule, false);
  assert.equal(body.clearTechnicianView, true);
  assert.equal(body.clearDispatchBoard, false);
  assert.equal(body.removeTechnicianFromCapacityPlanning, true);
  assert.equal(body.name, 'Block');
  assert.equal(summary.capacity.kept, 1);
  assert.equal(h.of('POST').length, 0);
});

test('update: an empty-string summary is kept and a null one is not sent (the Lex bot reads null as "made by the sync")', async () => {
  for (const [summaryField, sent] of [['', true], [null, false]]) {
    const h = harness({ blocks: [block(5, { summary: summaryField })], mapping: mapped(['5']) });
    await h.run(rawEvent());
    assert.equal('summary' in h.of('PUT')[0].body, sent);
  }
});

test('capacity dropped by ServiceTitan is logged by id, and the next write still sends it', async () => {
  const h = harness({ blocks: [block(5)], mapping: mapped(['5']), dropCapacity: true });
  const first = await h.run(rawEvent());
  assert.deepEqual(first.capacity, { sent: 1, kept: 0, droppedIds: ['5'], unreadIds: [] });
  await h.run(rawEvent({ subject: 'Changed' }));
  assert.deepEqual(h.of('PUT').map((c) => c.body.removeTechnicianFromCapacityPlanning), [true, true]);
});

test('a failed read-back neither fails the sync nor writes again', async () => {
  const created = harness({ failGet: () => 403 });
  let summary = await created.run(rawEvent());
  assert.equal(created.of('POST').length, 1);
  assert.equal(created.of('DELETE').length, 0);
  assert.deepEqual(summary.errors, []);
  assert.deepEqual(summary.capacity, { sent: 1, kept: 0, droppedIds: [], unreadIds: ['901'] });

  const updated = harness({ blocks: [block(5)], mapping: mapped(['5']), failGet: (_id, nth) => (nth > 1 ? 403 : 0) });
  summary = await updated.run(rawEvent());
  assert.equal(updated.of('PUT').length, 1);
  assert.equal(updated.of('POST').length, 0);
  assert.deepEqual(summary.errors, []);
  assert.equal(updated.saved.at(-1).hash, keyOf(rawEvent()));
});

test('a failed read-back in strict externalData mode also keeps the block', async () => {
  process.env.ST_STRICT_EXTERNALDATA = 'true';
  try {
    const h = harness({ failGet: () => 403 });
    await h.run(rawEvent());
    assert.equal(h.of('POST').length, 1);
    assert.equal(h.of('DELETE').length, 0);
  } finally {
    delete process.env.ST_STRICT_EXTERNALDATA;
  }
});

test('the GET before an update fails: no PUT, no create, no delete, not marked synced', async () => {
  const h = harness({ blocks: [block(5)], mapping: mapped(['5']), failGet: () => 403 });
  const summary = await h.run(rawEvent());
  assert.deepEqual(h.calls.map((c) => c.method), ['GET']);
  assert.equal(summary.errors.length, 1);
  assert.equal(h.saved.filter((s) => s.hash === keyOf(rawEvent())).length, 0);
});

test('a refused PUT is an error, not a second block', async () => {
  const h = harness({ blocks: [block(5)], mapping: mapped(['5']), failPut: () => 400 });
  const summary = await h.run(rawEvent());
  assert.equal(h.of('POST').length, 0);
  assert.equal(h.of('DELETE').length, 0);
  assert.equal(summary.errors.length, 1);
  assert.equal(h.saved.filter((s) => s.hash === keyOf(rawEvent())).length, 0);
});

test('an inactive mapped block (office saved it in the ServiceTitan screen) is left alone and not marked synced', async () => {
  const h = harness({ blocks: [block(5, { active: false })], mapping: mapped(['5']) });
  const summary = await h.run(rawEvent());
  assert.deepEqual(h.calls.map((c) => c.method), ['GET']);
  assert.deepEqual(summary.errors, []);
  assert.equal(summary.eventsSkipped, 1);
  assert.equal(summary.eventsUpserted, 0);
  assert.equal(h.saved.length, 0);
  assert.deepEqual(h.logs.filter((l) => l[0] === 'sync.upsert.block.inactive').map((l) => l[1]), [{ appointmentId: '5' }]);
});

test('a mapped block that is gone (404) is created again once', async () => {
  const h = harness({ mapping: mapped(['5']) });
  await h.run(rawEvent());
  assert.equal(h.of('POST').length, 1);
  assert.deepEqual(h.saved, [{ ids: ['901'], hash: keyOf(rawEvent()) }]);
});

test('a multi-day event that fails part-way keeps the new id, so the retry makes no duplicate', async () => {
  let broken = true;
  const twoDays = rawEvent({ end: { dateTime: '2026-12-17T17:00:00', timeZone: 'UTC' } });
  const h = harness({ blocks: [block(6)], mapping: mapped(['5', '6']), failGet: (id) => (broken && id === '6' ? 403 : 0) });
  const first = await h.run(twoDays); // 5 is gone and re-created as 901; 6 cannot be read
  assert.equal(first.errors.length, 1);
  assert.deepEqual(h.saved, [{ ids: ['901', '6'], hash: 'old' }]);
  broken = false;
  const second = await h.run(twoDays);
  assert.deepEqual(second.errors, []);
  assert.equal(h.of('POST').length, 1);
  assert.deepEqual(h.saved.at(-1), { ids: ['901', '6'], hash: keyOf(twoDays) });
});

for (const [label, suffix] of [['no suffix (before PR 5)', ''], ['an empty PR 5 suffix', ':tsc='], ['a PR 5 code suffix', ':tsc=642061206']]) {
  test(`first run after deploy, stored key with ${label}: unchanged event writes nothing, changed event writes once`, async () => {
    const stored = `${keyOf(rawEvent())}${suffix}`;
    const same = harness({ blocks: [block(5)], mapping: mapped(['5'], stored) });
    const summary = await same.run(rawEvent());
    assert.deepEqual(same.calls, []);
    assert.equal(summary.eventsSkipped, 1);

    for (const change of [{ subject: 'New title' }, { lastModifiedDateTime: '2026-12-08T13:00:00Z' }]) {
      const changed = harness({ blocks: [block(5)], mapping: mapped(['5'], stored) });
      await changed.run(rawEvent(change));
      assert.equal(changed.of('PUT').length, 1);
      assert.equal(changed.saved.at(-1).hash, keyOf(rawEvent(change)));
    }
  });
}

test('a cleared stored key still writes', async () => {
  const h = harness({ blocks: [block(5)], mapping: mapped(['5'], '') });
  await h.run(rawEvent());
  assert.equal(h.of('PUT').length, 1);
});

test('cleanup recognises blocks with either dispatch-board value and any timesheet code', () => {
  for (const clearDispatchBoard of [true, false]) {
    for (const timesheetCodeId of [0, null, undefined, 642061206]) {
      assert.equal(isOurSyncLikeAppointment(block(1, { clearDispatchBoard, timesheetCodeId })), true);
    }
  }
  // Inactive or capacity-dropped blocks are never candidates for deletion.
  assert.equal(isOurSyncLikeAppointment(block(1, { active: false })), false);
  assert.equal(isOurSyncLikeAppointment(block(1, { removeTechnicianFromCapacityPlanning: false })), false);
});

test('a block the sync just wrote is recognised by cleanup', async () => {
  const h = harness();
  await h.run(rawEvent());
  assert.equal(isOurSyncLikeAppointment(h.records.get('901')), true);
});

test('the stable event key is unchanged, so existing mappings are still found', () => {
  assert.equal(getStableEventKey(normalizeGraphEvent(rawEvent())), 'uid-1:2026-12-16T16:00:00.000Z:2026-12-16T17:00:00.000Z');
});

test('dedupe cleanup deletes a same-named or Busy copy, never another title in the same slot (an office block)', async (t) => {
  const sheets = require('../src/services/sheets');
  const { dedupeNonJobsThisWeekForward } = require('../src/services/cleanup');
  t.mock.method(sheets, 'readSheetRows', async () => [['', '', '["10"]']]);
  t.mock.method(sheets, 'getTechMap', async () => [{ enabled: true, st_technician_id: '100', outlook_upn: 'tech@example.com' }]);
  const slot = { start: '2026-12-16T16:00:00Z', duration: '01:00:00' };
  t.mock.method(servicetitan, 'listNonJobs', async () => [
    block(9, { ...slot, name: 'Office training' }),
    block(10, { ...slot, name: 'Block' }),
    block(11, { ...slot, name: 'Block' }),
    block(12, { ...slot, name: 'Busy' }),
  ]);
  const deleted = [];
  t.mock.method(servicetitan, 'deleteNonJob', async (id) => { deleted.push(id); });
  await dedupeNonJobsThisWeekForward({ dryRun: false });
  assert.deepEqual(deleted.sort(), ['11', '12']);
});
