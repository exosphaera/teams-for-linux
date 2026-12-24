'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { WRITABLE_FIELDS, checkId, checkWritable, checkExisting } = require('../../app/te/calendarGuard');

const own = (extra = {}) => ({ success: true, data: { id: 'AAA', attendees: [], isOrganizer: true, ...extra } });

test('every writable field is accepted, alone and together', () => {
  assert.deepEqual([...WRITABLE_FIELDS].sort(), [
    'body', 'categories', 'end', 'isAllDay', 'isReminderOn', 'location',
    'reminderMinutesBeforeStart', 'sensitivity', 'showAs', 'start', 'subject',
  ]);
  for (const field of WRITABLE_FIELDS) assert.equal(checkWritable({ [field]: 'x' }), null, field);
  assert.equal(checkWritable(Object.fromEntries(WRITABLE_FIELDS.map((f) => [f, 'x']))), null);
});

test('any other key is refused and named', () => {
  const refused = [
    'attendees', 'isOnlineMeeting', 'onlineMeeting', 'onlineMeetingProvider', 'organizer', 'recurrence',
    'locations', 'responseRequested', 'allowNewTimeProposals', 'hideAttendees', 'Attendees', 'attendees ',
    'attendees@odata.bind', '__proto__x', 'anythingUnknown',
  ];
  for (const key of refused) {
    const message = checkWritable({ subject: 'ok', [key]: [] });
    assert.match(message, /^Refused/, key);
    assert.ok(message.includes(`"${key}"`), key);
  }
});

test('an attendees key is refused even when empty', () => {
  assert.match(checkWritable({ attendees: [] }), /"attendees"/);
});

test('non-objects and empty objects are refused', () => {
  for (const value of [null, undefined, 'x', 1, true, [], [{ subject: 'x' }], {}]) {
    assert.match(String(checkWritable(value)), /^Refused/);
  }
});

test('an own event without attendees may be modified', () => {
  assert.equal(checkExisting(own()), null);
});

test('an event with any attendee is refused', () => {
  assert.match(checkExisting(own({ attendees: [{ type: 'required' }] })), /attendees/);
  assert.match(checkExisting(own({ attendees: [{}] })), /attendees/);
});

test('an event organized by someone else is refused', () => {
  for (const isOrganizer of [false, undefined, null, 'true', 1]) {
    assert.match(checkExisting(own({ isOrganizer })), /someone else/);
  }
});

test('a failed or malformed pre-read is refused', () => {
  const bad = [
    null, undefined, {}, { success: false, error: 'x' }, { success: false, data: own().data },
    { success: true }, { success: true, data: null }, { success: true, data: 'x' },
    { success: 'true', data: own().data },
    own({ attendees: undefined }), own({ attendees: null }), own({ attendees: {} }), own({ attendees: 'none' }),
  ];
  for (const preRead of bad) assert.match(String(checkExisting(preRead)), /^Refused/);
});

test('ids are opaque single path segments', () => {
  for (const id of ['AAMkAGI2_-abc=', 'A', 'a'.repeat(1024)]) assert.equal(checkId(id), null, id);
  const bad = [
    '', 'a/b', '/', 'a?b', 'a#b', '..', 'a..b', '.', 'a b', 'a%2Fb', 'a\\b', 'a\nb', 'a+b', "a'b",
    'a'.repeat(1025), null, undefined, 1, {}, ['a'],
  ];
  for (const id of bad) assert.match(String(checkId(id)), /^Refused/, String(id));
});
