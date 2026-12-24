// A local API for the calendar, on a unix domain socket in XDG_RUNTIME_DIR.
// Newline-delimited JSON: {id, method, params} -> {id, result} or
// {id, error: {code, message}}. The methods below are the whole surface:
// no generic Graph passthrough, and the token never leaves GraphApiClient.
// See README.md in this folder.
//
// Logging: method name and outcome only. Never an event's subject, body,
// attendees, id or times.

const fs = require('node:fs');
const net = require('node:net');
const path = require('node:path');
const { PRE_READ_SELECT, checkId, checkWritable, checkExisting } = require('./calendarGuard');

const SOCKET_NAME = 'teams-for-linux-te.sock';
const OPT_IN_FILE = 'te.json';
const MAX_LINE_BYTES = 1024 * 1024;
// calendar.list returns these fields; calendar.get returns the full event.
const LIST_SELECT = 'id,subject,bodyPreview,start,end,location,isAllDay,showAs,sensitivity,categories,' +
  'organizer,attendees,isOrganizer,isCancelled,isOnlineMeeting,type,seriesMasterId,webLink';

class ApiError extends Error {
  constructor(code, message) {
    super(message);
    this.code = code;
  }
}

const refuseIf = (message) => {
  if (message) throw new ApiError('refused', message);
};

// The result of a GraphApiClient call, or a graph_error carrying Graph's own
// message (returned to the caller, never logged).
function unwrap(result) {
  if (result?.success !== true) {
    throw new ApiError('graph_error', String(result?.error ?? 'Graph request failed'));
  }
  return result.data ?? null;
}

const isIsoDate = (value) => typeof value === 'string' && !Number.isNaN(Date.parse(value));

function createMethods(client) {
  const guardExisting = async (id) => {
    refuseIf(checkId(id));
    let preRead;
    try {
      preRead = await client.makeRequest(`/me/events/${id}?$select=${PRE_READ_SELECT}`);
    } catch {
      preRead = null;
    }
    refuseIf(checkExisting(preRead));
  };

  return {
    'calendar.list': async ({ start, end }) => {
      if (!isIsoDate(start) || !isIsoDate(end)) {
        throw new ApiError('invalid_params', 'start and end must be ISO 8601 date-time strings');
      }
      const data = unwrap(await client.getCalendarView(start, end, { top: 100, select: LIST_SELECT }));
      return { events: data?.value ?? [], truncated: Boolean(data?.['@odata.nextLink']) };
    },
    'calendar.get': async ({ id }) => {
      refuseIf(checkId(id));
      return unwrap(await client.makeRequest(`/me/events/${id}`));
    },
    'calendar.create': async ({ event }) => {
      refuseIf(checkWritable(event));
      return unwrap(await client.createCalendarEvent(event));
    },
    'calendar.update': async ({ id, patch }) => {
      refuseIf(checkWritable(patch));
      await guardExisting(id);
      return unwrap(await client.updateCalendarEvent(id, patch));
    },
    'calendar.delete': async ({ id }) => {
      await guardExisting(id);
      unwrap(await client.deleteCalendarEvent(id));
      return { deleted: true };
    },
  };
}

// One request line in, one response object out. Never throws.
function createHandler(client, log = console) {
  const methods = createMethods(client);

  return async (line) => {
    let id = null;
    let method;
    try {
      let request;
      try {
        request = JSON.parse(line);
      } catch {
        throw new ApiError('parse_error', 'The request is not valid JSON');
      }
      if (request === null || typeof request !== 'object' || Array.isArray(request)) {
        throw new ApiError('invalid_request', 'The request must be a JSON object');
      }
      if (typeof request.id === 'string' || typeof request.id === 'number') id = request.id;
      if (typeof request.method !== 'string' || !Object.hasOwn(methods, request.method)) {
        throw new ApiError('unknown_method', `Unknown method; available: ${Object.keys(methods).join(', ')}`);
      }
      method = request.method;
      const { params } = request;
      if (params === null || typeof params !== 'object' || Array.isArray(params)) {
        throw new ApiError('invalid_params', 'params must be a JSON object');
      }
      const result = await methods[method](params);
      log.info('[TE_API] Request served', { method, outcome: 'ok' });
      return { id, result };
    } catch (error) {
      const code = error instanceof ApiError ? error.code : 'internal';
      log.warn('[TE_API] Request not served', { ...(method && { method }), outcome: code });
      return { id, error: { code, message: error instanceof ApiError ? error.message : 'Internal error' } };
    }
  };
}

// Serve `handler` on a unix socket at socketPath, mode 0600.
function listen(socketPath, handler, log = console) {
  // Replace a stale socket left by a crash; refuse to touch anything else.
  const existing = fs.lstatSync(socketPath, { throwIfNoEntry: false });
  if (existing) {
    if (!existing.isSocket()) throw new Error('socket path is taken by a non-socket file');
    fs.unlinkSync(socketPath);
  }

  const server = net.createServer((socket) => {
    let buffer = '';
    socket.setEncoding('utf8');
    socket.on('error', () => socket.destroy());
    socket.on('data', async (chunk) => {
      buffer += chunk;
      let newline;
      while ((newline = buffer.indexOf('\n')) !== -1) {
        const line = buffer.slice(0, newline);
        buffer = buffer.slice(newline + 1);
        if (line.trim() === '') continue;
        const response = await handler(line);
        if (!socket.destroyed) socket.write(`${JSON.stringify(response)}\n`);
      }
      if (buffer.length > MAX_LINE_BYTES) socket.destroy();
    });
  });
  server.on('error', (error) => log.error('[TE_API] Socket error', { code: error?.code ?? 'unknown' }));

  // The bind happens inside listen(), synchronously: the umask makes the
  // socket 0600 from its first instant, the chmod states it.
  const previousUmask = process.umask(0o177);
  try {
    server.listen(socketPath);
    fs.chmodSync(socketPath, 0o600);
  } finally {
    process.umask(previousUmask);
  }
  return server;
}

function optedIn(userDataPath) {
  try {
    return JSON.parse(fs.readFileSync(path.join(userDataPath, OPT_IN_FILE), 'utf8'))?.localApi === true;
  } catch {
    return false; // absent or unreadable: off
  }
}

// Called once from app/index.js after the Graph client is constructed.
// Off unless graphApi.enabled (the client exists) AND te.json opts in.
function start(client, app, env = process.env, log = console) {
  if (!client?.isEnabled() || !optedIn(app.getPath('userData'))) return null;
  if (!env.XDG_RUNTIME_DIR) {
    log.warn('[TE_API] XDG_RUNTIME_DIR is unset; the local API is not started');
    return null;
  }
  const socketPath = path.join(env.XDG_RUNTIME_DIR, SOCKET_NAME);
  try {
    const server = listen(socketPath, createHandler(client, log), log);
    app.on('will-quit', () => {
      server.close();
      fs.rmSync(socketPath, { force: true });
    });
    log.info('[TE_API] Local API listening');
    return server;
  } catch (error) {
    log.error('[TE_API] Local API not started', { code: error?.code ?? 'unknown' });
    return null;
  }
}

module.exports = { SOCKET_NAME, createHandler, listen, start };
