// PL-802 (D-3553): no non-job appointment write may carry a timesheet code. On 2026-12-01 a paid "Meeting" code (307)
// rode on every block and ServiceTitan made a paid timesheet for each one. Matches Elevated OS PL-778 (D-3371).

const PAY_FIELD = /timesheet|paid|payroll|paytype|earning/i;

/** null, absent, '' and 0 mean "no code". */
function isEmptyCode(value) {
  return value === undefined || value === null || value === '' || value === 0 || value === '0';
}

function findPayFields(value, path, out) {
  if (!value || typeof value !== 'object') return out;
  for (const [key, inner] of Object.entries(value)) {
    const here = path ? `${path}.${key}` : key;
    if (PAY_FIELD.test(key) && !isEmptyCode(inner)) out.push(here);
    else findPayFields(inner, here, out);
  }
  return out;
}

function refuse(op, appointmentId, fields, reason) {
  console.error('servicetitan.nonjob.timesheet_code_refused', {
    code: 'NONJOB_TIMESHEET_CODE_REFUSED',
    op,
    appointmentId: appointmentId === null || appointmentId === undefined ? null : String(appointmentId),
    fields,
    ...(reason ? { reason } : {}),
  });
  const why = reason ? 'its body cannot be checked for a timesheet code' : 'a timesheet code must never be sent';
  const error = new Error(`Refused ServiceTitan non-job ${op}: ${why} (PL-802)`);
  error.code = 'NONJOB_TIMESHEET_CODE_REFUSED';
  throw error;
}

/**
 * Throws (code NONJOB_TIMESHEET_CODE_REFUSED) and logs ids and field names only when `payload` sets any timesheet or
 * pay field. Call before any HTTP request so a refused write sends nothing.
 */
function assertNoTimesheetCode(payload, { op, appointmentId = null } = {}) {
  const fields = findPayFields(payload, '', []);
  if (fields.length > 0) refuse(op, appointmentId, fields);
}

function isPlainObject(value) {
  if (!value || typeof value !== 'object') return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null || Array.isArray(value);
}

/**
 * The request-seam check: a body must be absent, a JSON string or a plain object, else it is refused (fail closed:
 * a Buffer, typed array, ArrayBuffer, Blob, URLSearchParams, FormData or stream cannot be inspected).
 */
function assertRequestBodyHasNoTimesheetCode(body, { op, appointmentId = null } = {}) {
  if (body === undefined || body === null) return;
  if (typeof body === 'string') {
    let parsed;
    try { parsed = JSON.parse(body); } catch (_) { refuse(op, appointmentId, [], 'unparsable_body'); }
    assertNoTimesheetCode(parsed, { op, appointmentId });
    return;
  }
  if (!isPlainObject(body)) refuse(op, appointmentId, [], 'uninspectable_body');
  assertNoTimesheetCode(body, { op, appointmentId });
}

module.exports = { assertNoTimesheetCode, assertRequestBodyHasNoTimesheetCode };
