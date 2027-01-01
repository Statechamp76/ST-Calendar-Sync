const test = require('node:test');
const assert = require('node:assert/strict');

// Dummy settings: Firestore and every network call are stubbed below.
for (const k of ['RUN_SYNC_AUDIENCE', 'GRAPH_CLIENT_ID', 'GRAPH_CLIENT_SECRET', 'GRAPH_TENANT_ID',
  'SERVICETITAN_CLIENT_ID', 'SERVICETITAN_CLIENT_SECRET', 'SERVICETITAN_TENANT_ID', 'GOOGLE_SPREADSHEET_ID']) {
  process.env[k] = 'test';
}
process.env.FIRESTORE_ENABLED = 'true';
const firestore = require('../src/services/firestore');
const { processUserEvents, createSummary } = require('../src/services/sync');

const REP_A = { outlook_upn: 'a@example.com', st_technician_id: '100' };
const REP_B = { outlook_upn: 'b@example.com', st_technician_id: '200' };
// The same meeting in two calendars: same iCalUId and times. `id` is the one thing Outlook makes per mailbox.
const shared = (id) => ({
  id, iCalUId: 'uid-shared', subject: 'Meeting', showAs: 'busy', lastModifiedDateTime: '2026-12-08T12:00:00Z',
  start: { dateTime: '2027-01-04T17:00:00', timeZone: 'UTC' }, end: { dateTime: '2027-01-04T18:00:00', timeZone: 'UTC' },
});

// The real stateStore runs, on an in-memory Firestore.
function harness() {
  const docs = new Map();
  firestore.getFirestore = () => ({
    collection: () => ({
      doc: (id) => ({
        get: async () => ({ id, exists: docs.has(id), data: () => docs.get(id) }),
        set: async (value) => { docs.set(id, { ...docs.get(id), ...value }); },
      }),
    }),
  });
  const blocks = new Map();
  const reply = (body) => new Response(JSON.stringify(body), { status: 200 });
  global.fetch = async (url, options = {}) => {
    if (url.includes('auth.servicetitan.io')) return reply({ access_token: 't', expires_in: 900 });
    const id = (url.match(/non-job-appointments\/(\d+)/) || [])[1];
    if (options.method === 'POST') {
      const newId = 901 + blocks.size;
      blocks.set(String(newId), { id: newId, active: true, ...JSON.parse(options.body) });
      return reply({ id: newId });
    }
    // Lists answer with every technician's blocks: the match itself must tell the reps apart.
    return reply(id ? blocks.get(id) : { data: [...blocks.values()] });
  };
  const run = async (user, event) => {
    const summary = createSummary();
    const { log, warn } = console;
    console.log = () => {};
    console.warn = () => {};
    try { await processUserEvents(user, [event], summary); } finally { console.log = log; console.warn = warn; }
    return summary;
  };
  return { run, docs, blocks };
}

for (const [name, idB] of [['its own id per mailbox', 'gid-b'], ['the same id in both', 'gid-a']]) {
  test(`one meeting in two reps' calendars gives each rep a block, and only one (${name})`, async () => {
    const h = harness();
    for (let pass = 0; pass < 2; pass += 1) {
      for (const [rep, id] of [[REP_A, 'gid-a'], [REP_B, idB]]) {
        const summary = await h.run(rep, shared(id));
        assert.deepEqual(summary.errors, []);
        assert.deepEqual(summary.skipReasons, pass === 0 ? {} : { unchanged: 1 });
      }
    }
    assert.deepEqual([...h.blocks.values()].map((b) => String(b.technicianId)).sort(), ['100', '200']);
    assert.equal(h.docs.size, 2);
  });
}

test('an old mapping saved without a mailbox belongs to its own rep only', async () => {
  const h = harness();
  await h.run(REP_A, shared('gid-a'));
  const [scopedId, doc] = [...h.docs.entries()][0];
  h.docs.clear();
  h.docs.set(scopedId.replace('a@example.com::', ''), doc);
  assert.deepEqual((await h.run(REP_A, shared('gid-a'))).skipReasons, { unchanged: 1 });
  await h.run(REP_B, shared('gid-b'));
  assert.deepEqual([...h.blocks.values()].map((b) => String(b.technicianId)).sort(), ['100', '200']);
});
