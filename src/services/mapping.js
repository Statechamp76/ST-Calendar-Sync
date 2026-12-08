const { DateTime, Interval } = require('luxon');
const { splitMultiDayEvent, TIMEZONE } = require('../utils/time');

function getMaskedSubject(event) {
  const showAs = String(event.showAs || 'busy').toLowerCase();
  // Policy: never copy Outlook subjects for PRIVATE events.
  if (event.isPrivate) {
    return 'Private';
  }

  // For non-private events, keep the Outlook subject (this is what the user wants to see in ST).
  const subject = String(event.subject || '').trim();
  if (subject) {
    return subject;
  }

  // Fallbacks when Outlook subject is empty.
  if (showAs === 'oof') return 'Out of Office';
  return 'Busy';
}

function mapEventToServiceTitanPayloads(event, userConfig) {
  const subject = getMaskedSubject(event);
  const eventBlocks = splitMultiDayEvent(event.start, event.end);

  // Policy: Outlook is the source of truth; these blocks are always visible on the technician
  // mobile schedule.
  // Never a timesheet code (PL-715): ST_TIMESHEET_CODE_ID is ignored.
  const showOnTechnicianSchedule = true;
  // Keep these as configuration knobs; they affect where the blocks show up in ST.
  const clearDispatchBoard = String(process.env.ST_CLEAR_DISPATCH_BOARD || '').trim().toLowerCase() === 'true';
  const clearTechnicianView = (String(process.env.ST_CLEAR_TECHNICIAN_VIEW || '').trim().toLowerCase() === 'true') ? true : false;

  return eventBlocks.map((block) => {
    const startDateTime = DateTime.fromISO(block.start, { zone: TIMEZONE });
    const endDateTime = DateTime.fromISO(block.end, { zone: TIMEZONE });
    const duration = Interval.fromDateTimes(startDateTime, endDateTime).toDuration().toFormat('hh:mm:ss');

    return {
      technicianId: userConfig.st_technician_id,
      start: startDateTime.toISO(),
      duration,
      name: subject,
      allDay: Boolean(event.isAllDay),
      showOnTechnicianSchedule,
      clearDispatchBoard,
      clearTechnicianView,
      // Always sent on (PL-715), even if ServiceTitan drops it.
      removeTechnicianFromCapacityPlanning: true,
      active: true,
    };
  });
}

module.exports = {
  mapEventToServiceTitanPayloads,
};
