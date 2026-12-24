// The write guard of the local calendar API: no event with an invitee is
// ever created or modified. Pure functions, no I/O; each returns null when
// the request may proceed, or the refusal message. Anything unexpected is a
// refusal (fail closed).

const WRITABLE_FIELDS = Object.freeze([
  'subject', 'body', 'start', 'end', 'location', 'isAllDay', 'showAs',
  'sensitivity', 'categories', 'isReminderOn', 'reminderMinutesBeforeStart',
]);

// What update and delete read from the event before touching it.
const PRE_READ_SELECT = 'id,attendees,isOrganizer,type,seriesMasterId';

// Graph REST ids are URL-safe base64. Anything else ('/', '?', '#', '.', '%',
// whitespace) could change the request path, so it is not an id.
const ID_PATTERN = /^[A-Za-z0-9_=-]{1,1024}$/;

function checkId(id) {
  return typeof id === 'string' && ID_PATTERN.test(id)
    ? null
    : 'Refused: the event id is not an opaque single path segment';
}

// A create body or an update patch: only allowlisted top-level keys.
function checkWritable(fields) {
  if (fields === null || typeof fields !== 'object' || Array.isArray(fields)) {
    return 'Refused: the event fields must be a JSON object';
  }
  const keys = Object.keys(fields);
  if (keys.length === 0) return 'Refused: no field given';
  for (const key of keys) {
    if (!WRITABLE_FIELDS.includes(key)) {
      return `Refused: field "${key}" is not writable through this API ` +
        `(writable: ${WRITABLE_FIELDS.join(', ')}). Events with invitees are never created or modified here.`;
    }
  }
  return null;
}

// The pre-read of an event about to be updated or deleted, as returned by
// GraphApiClient.makeRequest: { success, data }.
function checkExisting(preRead) {
  const event = preRead?.success === true ? preRead.data : null;
  if (event === null || typeof event !== 'object') {
    return 'Refused: the event could not be read before the write';
  }
  if (!Array.isArray(event.attendees)) {
    return 'Refused: the event\'s attendees could not be determined';
  }
  if (event.attendees.length > 0) {
    return 'Refused: the event has attendees; events with invitees are never modified or deleted here';
  }
  if (event.isOrganizer !== true) {
    return 'Refused: the event is organized by someone else';
  }
  return null;
}

module.exports = { WRITABLE_FIELDS, PRE_READ_SELECT, checkId, checkWritable, checkExisting };
