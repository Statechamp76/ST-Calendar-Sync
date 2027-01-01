const test = require('node:test');
const assert = require('node:assert/strict');

// Dummy settings; no network call is expected in this file.
for (const k of ['RUN_SYNC_AUDIENCE', 'GRAPH_CLIENT_ID', 'GRAPH_CLIENT_SECRET', 'GRAPH_TENANT_ID',
  'SERVICETITAN_CLIENT_ID', 'SERVICETITAN_CLIENT_SECRET', 'SERVICETITAN_TENANT_ID', 'GOOGLE_SPREADSHEET_ID']) {
  process.env[k] = 'test';
}
process.env.CANONICAL_HUDDLE_MAILBOX = 'canonical@example.com';

const servicetitan = require('../src/api/servicetitan');
const stateStore = require('../src/services/stateStore');
const sheets = require('../src/services/sheets');
const graph = require('../src/api/graph');
const { normalizeGraphEvent, getEventDedupeKey, getStableEventKey } = require('../src/utils/normalize');
const { hashStableKey } = require('../src/utils/stableKey');

const SYNC_PATH = require.resolve('../src/services/sync');
// sync.js reads its config once, at load.
function loadSync(env = {}) {
  const before = {};
  for (const [k, v] of Object.entries(env)) { before[k] = process.env[k]; process.env[k] = v; }
  delete require.cache[SYNC_PATH];
  const sync = require('../src/services/sync');
  for (const [k, v] of Object.entries(before)) { if (v === undefined) delete process.env[k]; else process.env[k] = v; }
  return sync;
}

const SECRET = 'Secret subject';
const USER = { outlook_upn: 'tech@example.com', st_technician_id: '100', enabled: true };
const rawEvent = (over = {}) => ({
  id: 'gid-1',
  iCalUId: 'uid-1',
  subject: SECRET,
  start: { dateTime: '2026-12-16T16:00:00', timeZone: 'UTC' }, // Wednesday 10:00 Central
  end: { dateTime: '2026-12-16T17:00:00', timeZone: 'UTC' },
  showAs: 'busy',
  lastModifiedDateTime: '2026-12-08T12:00:00Z',
  ...over,
});
const keyOf = (event) => getEventDedupeKey(normalizeGraphEvent(event));
const mapped = (event, over = {}) => ({
  st_nonjob_ids_json: '["5"]', last_hash: keyOf(event), status: 'ACTIVE', ...over,
});

async function capture(fn) {
  const logs = [];
  const { log, warn } = console;
  console.log = (...a) => logs.push(a);
  console.warn = (...a) => logs.push(a);
  try { await fn(); } finally { console.log = log; console.warn = warn; }
  return logs;
}

async function run(events, { mapping = null, env = {}, update } = {}) {
  const sync = loadSync(env);
  const writes = [];
  stateStore.getEventMap = async () => mapping;
  stateStore.getEventMapByGraphId = async () => null;
  stateStore.upsertEventMap = async () => {};
  stateStore.markEventMapDeleted = async () => {};
  servicetitan.listNonJobs = async () => [];
  servicetitan.createNonJob = async () => { writes.push('create'); return { id: 901, capacity: 'kept' }; };
  servicetitan.updateNonJob = async () => { writes.push('update'); return update || { status: 'updated', capacity: 'kept' }; };
  servicetitan.deleteNonJob = async () => { writes.push('delete'); };
  const summary = sync.createSummary();
  const logs = await capture(() => sync.processUserEvents(USER, events, summary));
  assert.deepEqual(summary.errors, []);
  return { summary, writes, logs, skips: logs.filter((l) => l[0] === 'sync.event.skipped').map((l) => JSON.parse(l[1])) };
}

const huddle = {
  start: { dateTime: '2026-12-14T14:30:00', timeZone: 'UTC' }, // Monday 08:30 Central
  end: { dateTime: '2026-12-14T15:00:00', timeZone: 'UTC' },
};
const allDay = {
  isAllDay: true,
  subject: 'Company holiday',
  start: { dateTime: '2026-12-25T00:00:00', timeZone: 'UTC' },
  end: { dateTime: '2026-12-26T00:00:00', timeZone: 'UTC' },
};
const CASES = [
  ['removed', { id: 'gid-1', '@removed': { reason: 'deleted' } }, {}],
  ['missing_start_or_end', rawEvent({ end: null }), {}],
  ['all_day_excluded', rawEvent(allDay), {}],
  ['huddle_sync_disabled', rawEvent(huddle), { env: { DISABLE_HUDDLE_SYNC: 'true' } }],
  ['huddle_other_mailbox', rawEvent(huddle), { env: { DISABLE_HUDDLE_SYNC: 'false' } }],
  ['show_as_free', rawEvent({ showAs: 'free' }), {}],
  ['unchanged', rawEvent(), { mapping: mapped(rawEvent()) }],
  ['deleted_event_past', rawEvent(), { mapping: mapped(rawEvent(), { status: 'DELETED', st_nonjob_ids_json: '[]' }) }],
  ['block_inactive_in_servicetitan', rawEvent(), { mapping: mapped(rawEvent(), { last_hash: 'old' }), update: { status: 'inactive' } }],
];

for (const [reason, event, opts] of CASES) {
  test(`skip reason: ${reason}`, async () => {
    const { summary, skips, logs, writes } = await run([event], opts);
    assert.equal(summary.eventsSkipped, 1);
    assert.deepEqual(summary.skipReasons, { [reason]: 1 });
    const normalized = normalizeGraphEvent(event);
    assert.deepEqual(skips, [{
      userUpn: USER.outlook_upn,
      eventIdHash: hashStableKey(getStableEventKey(normalized)),
      reason,
      startUtcIso: normalized.start,
    }]);
    assert.ok(!writes.includes('create'), 'a skipped event creates nothing');
    assert.ok(!JSON.stringify(logs).includes(SECRET));
    assert.ok(!JSON.stringify(skips).includes('uid-1') && !JSON.stringify(skips).includes('gid-1'));
  });
}

test('skip reason: duplicate_in_batch counts only the second copy', async () => {
  const { summary, skips } = await run([rawEvent(), rawEvent()], { mapping: mapped(rawEvent()) });
  assert.deepEqual(summary.skipReasons, { unchanged: 1, duplicate_in_batch: 1 });
  assert.equal(summary.eventsSkipped, 2);
  assert.deepEqual(skips.map((s) => s.reason), ['unchanged', 'duplicate_in_batch']);
});

test('skip reason: missing_id', async () => {
  const { summary, writes } = await run([rawEvent({ id: undefined })]);
  assert.deepEqual(summary.skipReasons, { missing_id: 1 });
  assert.deepEqual(writes, []);
});

test('a synced event logs no skip and counts no reason', async () => {
  const { summary, skips, writes } = await run([rawEvent()]);
  assert.deepEqual(writes, ['create']);
  assert.equal(summary.eventsUpserted, 1);
  assert.deepEqual(summary.skipReasons, {});
  assert.deepEqual(skips, []);
});

test('/run-sync adds the reasons up across users, as a JSON line and per user', async () => {
  const sync = loadSync();
  const users = [USER, { ...USER, outlook_upn: 'other@example.com', st_technician_id: '200' }];
  sheets.getTechMap = async () => users;
  stateStore.acquireLock = async () => ({ acquired: true });
  stateStore.releaseLock = async () => {};
  stateStore.getDeltaState = async () => ({ deltaToken: null });
  stateStore.setDeltaState = async () => {};
  stateStore.getEventMap = async () => null;
  graph.getDeltaEvents = async (upn) => ({
    events: upn === USER.outlook_upn
      ? [rawEvent({ showAs: 'free' })]
      : [rawEvent({ showAs: 'free' }), { id: 'gone', '@removed': {} }],
    nextDeltaLink: 'next',
  });
  stateStore.getEventMapByGraphId = async () => null;
  let summary;
  const logs = await capture(async () => { summary = await sync.runSyncCycle(); });
  assert.deepEqual(summary.skipReasons, { show_as_free: 2, removed: 1 });
  assert.equal(summary.eventsSkipped, 3);
  const line = logs.find((l) => l[0] === 'sync.cycle.skip_reasons');
  assert.deepEqual(JSON.parse(line[1]), { show_as_free: 2, removed: 1 });
  const perUser = logs.filter((l) => l[0] === 'sync.user.skip_reasons').map((l) => JSON.parse(l[1]));
  assert.deepEqual(perUser, [
    { userUpn: 'tech@example.com', eventsFetched: 1, eventsUpserted: 0, blocksRecreated: 0, skipReasons: { show_as_free: 1 } },
    { userUpn: 'other@example.com', eventsFetched: 2, eventsUpserted: 0, blocksRecreated: 0, skipReasons: { show_as_free: 1, removed: 1 } },
  ]);
});
