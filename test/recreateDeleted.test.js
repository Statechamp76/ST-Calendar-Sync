const test = require('node:test');
const assert = require('node:assert/strict');

// Dummy settings: every network call in this file goes to the fetch stub below.
for (const k of ['RUN_SYNC_AUDIENCE', 'GRAPH_CLIENT_ID', 'GRAPH_CLIENT_SECRET', 'GRAPH_TENANT_ID',
  'SERVICETITAN_CLIENT_ID', 'SERVICETITAN_CLIENT_SECRET', 'SERVICETITAN_TENANT_ID', 'GOOGLE_SPREADSHEET_ID']) {
  process.env[k] = 'test';
}
const stateStore = require('../src/services/stateStore');
const { processUserEvents, createSummary } = require('../src/services/sync');
const { normalizeGraphEvent, getEventDedupeKey } = require('../src/utils/normalize');

const USER = { outlook_upn: 'tech@example.com', st_technician_id: '100' };
const HOUR = 3600e3;
// Wednesday 18:00Z at least a week out: no huddle slot, always in the future.
const next = new Date(Date.now() + 7 * 24 * HOUR);
next.setUTCDate(next.getUTCDate() + ((3 - next.getUTCDay() + 7) % 7));
next.setUTCHours(18, 0, 0, 0);
const at = (ms) => ({ dateTime: new Date(ms).toISOString().slice(0, 19), timeZone: 'UTC' });
const rawEvent = (startMs = next.getTime(), over = {}) => ({
  id: 'gid-1', iCalUId: 'uid-1', subject: 'Block', start: at(startMs), end: at(startMs + HOUR),
  showAs: 'busy', lastModifiedDateTime: '2026-12-08T12:00:00Z', ...over,
});
const keyOf = (event) => getEventDedupeKey(normalizeGraphEvent(event));
const deleted = (event, status = 'DELETED') => ({ st_nonjob_ids_json: '[]', last_hash: keyOf(event), status });

function harness({ mapping, officeBlocks = [], jobs = [], jobStatus = 200, failSave = false, failPostAfter = Infinity }) {
  const calls = [];
  const blocks = new Map();
  let map = mapping;
  const state = { failSave, failPostAfter };
  const reply = (status, body) => new Response(body === undefined ? null : JSON.stringify(body), { status });
  global.fetch = async (url, options = {}) => {
    if (url.includes('auth.servicetitan.io')) return reply(200, { access_token: 't', expires_in: 900 });
    const method = options.method || 'GET';
    calls.push({ method, url });
    if (url.includes('/jpm/v2/')) return reply(jobStatus, { data: jobs });
    const id = (url.match(/non-job-appointments\/(\d+)/) || [])[1];
    if (method === 'POST') {
      if (blocks.size >= state.failPostAfter) return reply(400, {});
      const newId = 901 + blocks.size;
      blocks.set(String(newId), { id: newId, active: true, ...JSON.parse(options.body) });
      return reply(200, { id: newId });
    }
    if (method === 'GET' && !id) return reply(200, { data: [...blocks.values(), ...officeBlocks] });
    if (method === 'DELETE') { blocks.delete(id); return reply(204); }
    return blocks.has(id) ? reply(200, blocks.get(id)) : reply(404, {});
  };
  stateStore.getEventMap = async () => map;
  stateStore.markEventMapRolledBack = async () => { map = { ...map, status: 'ROLLED_BACK' }; };
  stateStore.upsertEventMap = async (_u, _k, ids, hash, status) => {
    if (state.failSave) throw new Error('save failed');
    map = { st_nonjob_ids_json: JSON.stringify(ids.map(String)), last_hash: hash, status };
  };
  const run = async (event) => {
    const summary = createSummary();
    const { log, warn } = console;
    console.log = () => {};
    console.warn = () => {};
    try { await processUserEvents(USER, [event], summary); } finally { console.log = log; console.warn = warn; }
    return summary;
  };
  return { run, calls, blocks, state, map: () => map, reset: (m) => { map = m; }, posts: () => calls.filter((c) => c.method === 'POST').length };
}
const job = (event, over = {}) => ({ id: 7, start: `${event.start.dateTime}Z`, status: 'Scheduled', ...over });

test('an unedited event whose block the sync deleted gets one block back, and only one', async () => {
  const event = rawEvent();
  const h = harness({ mapping: deleted(event) });
  const first = await h.run(event);
  assert.equal(first.eventsUpserted, 1);
  assert.equal(first.blocksRecreated, 1);
  assert.equal(h.map().status, 'ACTIVE');
  const second = await h.run(event);
  assert.deepEqual(second.skipReasons, { unchanged: 1 });
  assert.equal(h.posts(), 1);
  const url = new URL(h.calls.find((c) => c.url.includes('/jpm/v2/')).url);
  assert.equal(url.pathname, '/jpm/v2/tenant/test/appointments');
  assert.equal(url.searchParams.get('technicianId'), '100');
  assert.ok(url.searchParams.get('startsBefore'));
  // The non-job list ignores startsBefore.
  const blockUrl = new URL(h.calls.find((c) => c.url.includes('/non-job-appointments?')).url);
  assert.ok(blockUrl.searchParams.get('startsOnOrBefore'));
});

test('an event already booked as a job for that technician gets no non-job copy, on any run', async () => {
  const event = rawEvent();
  const h = harness({ mapping: deleted(event), jobs: [job(event)] });
  for (let i = 0; i < 2; i += 1) {
    const summary = await h.run(event);
    assert.deepEqual(summary.skipReasons, { deleted_job_already_booked: 1 });
    assert.equal(summary.blocksRecreated, 0);
  }
  assert.equal(h.posts(), 0);
});

test('a block already there for that technician at that time (saved by the office) gets no second copy', async () => {
  const event = rawEvent();
  const copy = { id: 55, active: true, technicianId: 100, start: `${event.start.dateTime}Z` };
  const h = harness({ mapping: deleted(event), officeBlocks: [copy] });
  const summary = await h.run(event);
  assert.deepEqual(summary.skipReasons, { deleted_block_already_there: 1 });
  assert.equal(h.posts(), 0);
  for (const other of [{ ...copy, active: false }, { ...copy, technicianId: 200 }]) {
    const h2 = harness({ mapping: deleted(event), officeBlocks: [other] });
    await h2.run(event);
    assert.equal(h2.posts(), 1);
  }
});

test('a canceled job, or a job at another time, does not hold the block back', async () => {
  const event = rawEvent();
  for (const jobs of [[job(event, { status: 'Canceled' })], [job(event, { start: new Date(next.getTime() + HOUR / 2).toISOString() })]]) {
    const h = harness({ mapping: deleted(event), jobs });
    await h.run(event);
    assert.equal(h.posts(), 1);
  }
});

test('when the job check cannot be read, nothing is created', async () => {
  const event = rawEvent();
  const h = harness({ mapping: deleted(event), jobStatus: 403 });
  const summary = await h.run(event);
  assert.deepEqual(summary.skipReasons, { deleted_slot_check_failed: 1 });
  assert.equal(h.posts(), 0);
});

test('a past event is not recreated, and no job check is made', async () => {
  const event = rawEvent(next.getTime() - 28 * 24 * HOUR);
  const h = harness({ mapping: deleted(event) });
  const summary = await h.run(event);
  assert.deepEqual(summary.skipReasons, { deleted_event_past: 1 });
  assert.equal(h.calls.length, 0);
});

test('an ACTIVE unchanged mapping makes no ServiceTitan call at all (as before)', async () => {
  const event = rawEvent();
  const h = harness({ mapping: { st_nonjob_ids_json: '["5"]', last_hash: keyOf(event), status: 'ACTIVE' } });
  const summary = await h.run(event);
  assert.deepEqual(summary.skipReasons, { unchanged: 1 });
  assert.equal(h.calls.length, 0);
});

test('if saving the mapping fails, the new block is rolled back and the next run tries again', async () => {
  const event = rawEvent();
  const h = harness({ mapping: deleted(event), failSave: true });
  const first = await h.run(event);
  assert.equal(first.errors.length, 1);
  assert.equal(h.blocks.size, 0);
  h.state.failSave = false;
  const second = await h.run(event);
  assert.equal(second.blocksRecreated, 1);
  assert.equal(h.blocks.size, 1);
});

test('a two-day event that fails half way is finished on the next run without a duplicate', async () => {
  const event = rawEvent(next.getTime(), { end: at(next.getTime() + 24 * HOUR) });
  const h = harness({ mapping: deleted(event), failPostAfter: 1 });
  const first = await h.run(event);
  assert.equal(first.errors.length, 1);
  assert.equal(h.blocks.size, 1);
  h.state.failPostAfter = Infinity;
  // The stub answers a PUT with the stored block.
  const second = await h.run(event);
  assert.deepEqual(second.errors, []);
  assert.equal(h.blocks.size, 2);
});

test('a failed mapping save rolls back only the blocks this run created, not one it found', async () => {
  const event = rawEvent(next.getTime(), { end: at(next.getTime() + 24 * HOUR) });
  // First pass makes both days' blocks; keep the second day's as the block that was already there.
  const h = harness({ mapping: deleted(event) });
  await h.run(event);
  assert.equal(h.blocks.size, 2);
  h.blocks.delete('901');
  h.blocks.set('900', h.blocks.get('902'));
  h.blocks.delete('902');
  h.blocks.get('900').id = 900;
  h.reset(deleted(event));
  h.state.failSave = true;
  const summary = await h.run(event);
  assert.equal(summary.errors.length, 1);
  assert.deepEqual([...h.blocks.keys()], ['900']);
});

test('a listed appointment with no readable start fails the check, so nothing is created', async () => {
  const event = rawEvent();
  const h = harness({ mapping: deleted(event), officeBlocks: [{ id: 55, active: true, technicianId: 100, start: null }] });
  const summary = await h.run(event);
  assert.deepEqual(summary.skipReasons, { deleted_slot_check_failed: 1 });
  assert.equal(h.posts(), 0);
});
