'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const net = require('node:net');
const os = require('node:os');
const path = require('node:path');
const { once } = require('node:events');
const { SOCKET_NAME, createHandler, listen, start } = require('../../app/te/localApi');

const quiet = { info() {}, warn() {}, error() {} };

// A GraphApiClient stand-in that records calls. `events` maps id -> event.
function fakeClient(events = {}) {
  const calls = [];
  const ok = (data) => ({ success: true, data });
  return {
    calls,
    isEnabled: () => true,
    async makeRequest(endpoint) {
      calls.push(['makeRequest', endpoint]);
      const id = endpoint.split('/').pop().split('?')[0];
      return events[id] ? ok(events[id]) : { success: false, error: 'not found', status: 404 };
    },
    async getCalendarView(start, end, options) {
      calls.push(['getCalendarView', start, end, options]);
      return ok({ value: Object.values(events) });
    },
    async createCalendarEvent(event) { calls.push(['create', event]); return ok({ id: 'NEW', ...event }); },
    async updateCalendarEvent(id, patch) { calls.push(['update', id, patch]); return ok({ id, ...patch }); },
    async deleteCalendarEvent(id) { calls.push(['delete', id]); return ok(null); },
  };
}

const EVENTS = {
  OWN: { id: 'OWN', attendees: [], isOrganizer: true },
  MEETING: { id: 'MEETING', attendees: [{ type: 'required' }], isOrganizer: true },
  INVITED: { id: 'INVITED', attendees: [], isOrganizer: false },
};

async function call(client, method, params, log = quiet) {
  return createHandler(client, log)(JSON.stringify({ id: 7, method, params }));
}
const writes = (client) => client.calls.filter(([name]) => ['create', 'update', 'delete'].includes(name));

test('calendar.list pages through the client and returns the events', async () => {
  const client = fakeClient(EVENTS);
  const response = await call(client, 'calendar.list', { start: '2026-01-01T00:00:00Z', end: '2026-01-02T00:00:00Z' });
  assert.equal(response.id, 7);
  assert.equal(response.result.events.length, 3);
  assert.equal(response.result.truncated, false);
  assert.equal(client.calls[0][0], 'getCalendarView');
});

test('calendar.list refuses non-dates', async () => {
  for (const params of [{}, { start: 'x', end: 'y' }, { start: 1, end: 2 }]) {
    assert.equal((await call(fakeClient(), 'calendar.list', params)).error.code, 'invalid_params');
  }
});

test('calendar.get reads /me/events/{id}', async () => {
  const client = fakeClient(EVENTS);
  assert.equal((await call(client, 'calendar.get', { id: 'OWN' })).result.id, 'OWN');
  assert.deepEqual(client.calls, [['makeRequest', '/me/events/OWN']]);
});

test('a bad id never reaches the client', async () => {
  for (const method of ['calendar.get', 'calendar.update', 'calendar.delete']) {
    const client = fakeClient(EVENTS);
    const response = await call(client, method, { id: 'OWN/../x', patch: { subject: 's' } });
    assert.equal(response.error.code, 'refused', method);
    assert.deepEqual(client.calls, [], method);
  }
});

test('calendar.create writes an allowlisted event', async () => {
  const client = fakeClient();
  const response = await call(client, 'calendar.create', { event: { subject: 's' } });
  assert.equal(response.result.id, 'NEW');
  assert.deepEqual(writes(client), [['create', { subject: 's' }]]);
});

test('calendar.create with attendees is refused before any Graph call', async () => {
  const client = fakeClient();
  const response = await call(client, 'calendar.create', { event: { subject: 's', attendees: [{}] } });
  assert.equal(response.error.code, 'refused');
  assert.match(response.error.message, /"attendees"/);
  assert.deepEqual(client.calls, []);
});

test('calendar.update pre-reads, then patches an own event', async () => {
  const client = fakeClient(EVENTS);
  const response = await call(client, 'calendar.update', { id: 'OWN', patch: { subject: 's' } });
  assert.equal(response.result.id, 'OWN');
  assert.deepEqual(client.calls, [
    ['makeRequest', '/me/events/OWN?$select=id,attendees,isOrganizer,type,seriesMasterId'],
    ['update', 'OWN', { subject: 's' }],
  ]);
});

test('update and delete are refused on a meeting, an invitation, and a failed pre-read', async () => {
  for (const method of ['calendar.update', 'calendar.delete']) {
    for (const id of ['MEETING', 'INVITED', 'MISSING']) {
      const client = fakeClient(EVENTS);
      const response = await call(client, method, { id, patch: { subject: 's' } });
      assert.equal(response.error.code, 'refused', `${method} ${id}`);
      assert.deepEqual(writes(client), [], `${method} ${id}`);
    }
  }
});

test('a pre-read that throws is a refusal', async () => {
  const client = fakeClient(EVENTS);
  client.makeRequest = async () => { throw new Error('boom'); };
  assert.equal((await call(client, 'calendar.delete', { id: 'OWN' })).error.code, 'refused');
  assert.deepEqual(writes(client), []);
});

test('calendar.update with a forbidden key is refused before the pre-read', async () => {
  const client = fakeClient(EVENTS);
  const response = await call(client, 'calendar.update', { id: 'OWN', patch: { isOnlineMeeting: true } });
  assert.equal(response.error.code, 'refused');
  assert.deepEqual(client.calls, []);
});

test('calendar.delete deletes an own event', async () => {
  const client = fakeClient(EVENTS);
  assert.deepEqual((await call(client, 'calendar.delete', { id: 'OWN' })).result, { deleted: true });
  assert.deepEqual(writes(client), [['delete', 'OWN']]);
});

test('only the five methods exist', async () => {
  const unknown = ['calendar.forward', 'calendar.accept', 'calendar.decline', 'calendar.cancel',
    'graph.request', 'token.get', 'makeRequest', 'constructor', 'toString', '__proto__'];
  for (const method of unknown) {
    const client = fakeClient(EVENTS);
    assert.equal((await call(client, method, { id: 'OWN' })).error.code, 'unknown_method', method);
    assert.deepEqual(client.calls, []);
  }
});

test('malformed requests get an error, not a crash', async () => {
  const handler = createHandler(fakeClient(), quiet);
  assert.deepEqual((await handler('not json')).error.code, 'parse_error');
  assert.deepEqual((await handler('[]')).error.code, 'invalid_request');
  assert.deepEqual((await handler('null')).error.code, 'invalid_request');
  assert.deepEqual((await handler('{"id":1,"method":"calendar.get"}')).error.code, 'invalid_params');
  assert.deepEqual((await handler('{"id":1,"method":"calendar.get","params":[]}')).error.code, 'invalid_params');
});

test('a Graph failure comes back as graph_error and an exception as internal', async () => {
  const client = fakeClient();
  client.createCalendarEvent = async () => ({ success: false, error: 'ErrorAccessDenied' });
  const failed = await call(client, 'calendar.create', { event: { subject: 's' } });
  assert.deepEqual(failed.error, { code: 'graph_error', message: 'ErrorAccessDenied' });
  client.createCalendarEvent = async () => { throw new Error('secret detail'); };
  const thrown = await call(client, 'calendar.create', { event: { subject: 's' } });
  assert.deepEqual(thrown.error, { code: 'internal', message: 'Internal error' });
});

test('logs carry the method and the outcome only', async () => {
  const lines = [];
  const log = { info: (...a) => lines.push(a), warn: (...a) => lines.push(a), error: (...a) => lines.push(a) };
  const client = fakeClient(EVENTS);
  await call(client, 'calendar.create', { event: { subject: 'SECRET-SUBJECT' } }, log);
  await call(client, 'calendar.update', { id: 'MEETING', patch: { subject: 'SECRET-SUBJECT' } }, log);
  await call(client, 'calendar.get', { id: 'OWN' }, log);
  const text = JSON.stringify(lines);
  assert.equal(lines.length, 3);
  for (const secret of ['SECRET-SUBJECT', 'MEETING', 'OWN']) assert.ok(!text.includes(secret), secret);
  assert.match(text, /calendar\.update/);
});

// --- the socket itself -----------------------------------------------------

function tmpDir(t) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'te-api-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  return dir;
}

async function roundTrip(socketPath, text) {
  const socket = net.createConnection(socketPath);
  socket.setEncoding('utf8');
  let buffer = '';
  socket.on('data', (chunk) => { buffer += chunk; });
  await once(socket, 'connect');
  socket.end(text);
  await once(socket, 'close');
  return buffer.trim().split('\n').map((line) => JSON.parse(line));
}

test('the socket is 0600, replaces a stale one, and frames by newline', async (t) => {
  const socketPath = path.join(tmpDir(t), SOCKET_NAME);
  const stale = net.createServer().listen(socketPath);
  await once(stale, 'listening');
  stale.unref(); // left behind: a crashed instance's socket file
  const server = listen(socketPath, createHandler(fakeClient(EVENTS), quiet), quiet);
  t.after(() => { server.close(); stale.close(); });
  await once(server, 'listening');
  assert.equal(fs.statSync(socketPath).mode & 0o777, 0o600);

  const responses = await roundTrip(socketPath,
    '{"id":"a","method":"calendar.get","params":{"id":"OWN"}}\n\n{"id":"b","method":"nope","params":{}}\n');
  assert.equal(responses.length, 2);
  assert.equal(responses.find((r) => r.id === 'a').result.id, 'OWN');
  assert.equal(responses.find((r) => r.id === 'b').error.code, 'unknown_method');
});

test('listen refuses a path taken by a regular file', (t) => {
  const socketPath = path.join(tmpDir(t), SOCKET_NAME);
  fs.writeFileSync(socketPath, 'x');
  assert.throws(() => listen(socketPath, async () => ({}), quiet));
  assert.equal(fs.readFileSync(socketPath, 'utf8'), 'x');
});

function fakeApp(userData) {
  const handlers = {};
  return { getPath: () => userData, on: (name, fn) => { handlers[name] = fn; }, handlers };
}

test('start stays off without the client, the opt-in, or XDG_RUNTIME_DIR', (t) => {
  const dir = tmpDir(t);
  const env = { XDG_RUNTIME_DIR: dir };
  const socketPath = path.join(dir, SOCKET_NAME);
  const optIn = path.join(dir, 'te.json');

  assert.equal(start(fakeClient(), fakeApp(dir), env, quiet), null, 'no te.json');
  for (const content of ['{"localApi": false}', '{"localApi": "true"}', '{}', 'not json']) {
    fs.writeFileSync(optIn, content);
    assert.equal(start(fakeClient(), fakeApp(dir), env, quiet), null, content);
  }
  fs.writeFileSync(optIn, '{"localApi": true}');
  assert.equal(start(null, fakeApp(dir), env, quiet), null, 'graphApi disabled: no client');
  assert.equal(start({ isEnabled: () => false }, fakeApp(dir), env, quiet), null, 'client disabled');

  const warnings = [];
  assert.equal(start(fakeClient(), fakeApp(dir), {}, { ...quiet, warn: (m) => warnings.push(m) }), null);
  assert.equal(warnings.length, 1, 'one line when XDG_RUNTIME_DIR is unset');
  assert.equal(fs.existsSync(socketPath), false);
});

test('start opens the socket when opted in and removes it at quit', async (t) => {
  const dir = tmpDir(t);
  const socketPath = path.join(dir, SOCKET_NAME);
  fs.writeFileSync(path.join(dir, 'te.json'), '{"localApi": true}');
  const app = fakeApp(dir);
  const server = start(fakeClient(EVENTS), app, { XDG_RUNTIME_DIR: dir }, quiet);
  assert.ok(server);
  await once(server, 'listening');
  assert.equal(fs.statSync(socketPath).mode & 0o777, 0o600);
  app.handlers['will-quit']();
  assert.equal(fs.existsSync(socketPath), false);
});
