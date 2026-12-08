const test = require('node:test');
const assert = require('node:assert/strict');
const { mapEventToServiceTitanPayloads } = require('../src/services/mapping');

test('mapEventToServiceTitanPayloads maps single block event', () => {
  const userConfig = {
    st_technician_id: '100',
    st_timesheet_code_id: '200',
  };
  const event = {
    subject: 'Maintenance',
    isPrivate: false,
    showAs: 'busy',
    start: '2026-02-10T16:00:00.000Z',
    end: '2026-02-10T17:30:00.000Z',
  };

  const payloads = mapEventToServiceTitanPayloads(event, userConfig);

  assert.equal(payloads.length, 1);
  assert.equal(payloads[0].technicianId, '100');
  assert.ok(!('timesheetCodeId' in payloads[0]));
  assert.equal(payloads[0].duration, '01:30:00');
  assert.equal(payloads[0].name, 'Maintenance');
  assert.equal(payloads[0].showOnTechnicianSchedule, true);
  assert.equal(payloads[0].clearDispatchBoard, false);
  assert.equal(payloads[0].removeTechnicianFromCapacityPlanning, true);
});

test('mapEventToServiceTitanPayloads never carries a timesheet code and always sends capacity true', () => {
  process.env.ST_TIMESHEET_CODE_ID = '642061206';
  process.env.ST_REMOVE_FROM_CAPACITY = 'false';
  const event = { subject: 'Maintenance', start: '2026-02-10T16:00:00.000Z', end: '2026-02-10T17:30:00.000Z' };
  const [payload] = mapEventToServiceTitanPayloads(event, { st_technician_id: '100', st_timesheet_code_id: '200' });
  delete process.env.ST_TIMESHEET_CODE_ID;
  delete process.env.ST_REMOVE_FROM_CAPACITY;
  assert.ok(!('timesheetCodeId' in payload));
  assert.equal(payload.removeTechnicianFromCapacityPlanning, true);
});

test('mapEventToServiceTitanPayloads: only ST_CLEAR_DISPATCH_BOARD=true removes blocks from the dispatch board', () => {
  const event = { subject: 'Maintenance', start: '2026-02-10T16:00:00.000Z', end: '2026-02-10T17:30:00.000Z' };
  for (const [value, expected] of [['', false], ['false', false], ['yes', false], [' TRUE ', true]]) {
    process.env.ST_CLEAR_DISPATCH_BOARD = value;
    const [payload] = mapEventToServiceTitanPayloads(event, { st_technician_id: '100' });
    assert.equal(payload.clearDispatchBoard, expected, `value=${JSON.stringify(value)}`);
  }
  delete process.env.ST_CLEAR_DISPATCH_BOARD;
});

test('mapEventToServiceTitanPayloads masks private event subject', () => {
  const userConfig = {
    st_technician_id: '100',
    st_timesheet_code_id: '200',
  };
  const event = {
    subject: 'Confidential',
    isPrivate: true,
    showAs: 'busy',
    start: '2026-02-10T16:00:00.000Z',
    end: '2026-02-10T16:30:00.000Z',
  };

  const payloads = mapEventToServiceTitanPayloads(event, userConfig);
  assert.equal(payloads[0].name, 'Private');
});
