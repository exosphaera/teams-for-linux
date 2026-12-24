#!/usr/bin/env node
// A stdio MCP server for the calendar, with no dependency: a thin client of
// the local API socket the app opens (app/te/README.md). It holds no token
// and enforces nothing: the write guard is in the app, and its refusal text
// comes back as a tool error.
//
// Speaks both MCP eras: the stateless revision 2026-07-28 (server/discover,
// per-request _meta) and the initialize handshake of earlier revisions.

const net = require('node:net');
const path = require('node:path');
const readline = require('node:readline');

const SERVER_INFO = { name: 'teams-for-linux-te-calendar', version: '1.0.0' };
const MODERN_VERSIONS = ['2026-07-28'];
const LEGACY_VERSIONS = ['2025-11-25', '2025-06-18', '2025-03-26', '2024-11-05'];
const VERSION_KEY = 'io.modelcontextprotocol/protocolVersion';
const CALL_TIMEOUT_MS = 60000;

const GUARD_RULE = 'This server never creates or modifies an event that has invitees: the user is the one who ' +
  'invites. Do not try to add attendees or an online meeting; such a request is refused by the app.';
const WRITE_RULE = 'Refused if the event has any attendee or was organized by someone else.';

const dateTime = {
  type: 'object',
  description: 'A Graph dateTimeTimeZone, e.g. {"dateTime": "2026-01-15T14:00:00", "timeZone": "Europe/Paris"}',
  properties: { dateTime: { type: 'string' }, timeZone: { type: 'string' } },
  required: ['dateTime', 'timeZone'],
};
const eventFields = {
  type: 'object',
  description: 'Microsoft Graph event fields. Only these are writable; any other key (attendees, ' +
    'isOnlineMeeting, onlineMeeting, organizer, recurrence, ...) is refused.',
  additionalProperties: false,
  properties: {
    subject: { type: 'string' },
    body: {
      type: 'object',
      properties: { contentType: { type: 'string', enum: ['text', 'html'] }, content: { type: 'string' } },
    },
    start: dateTime,
    end: dateTime,
    location: { type: 'object', properties: { displayName: { type: 'string' } } },
    isAllDay: { type: 'boolean' },
    showAs: { type: 'string', enum: ['free', 'tentative', 'busy', 'oof', 'workingElsewhere'] },
    sensitivity: { type: 'string', enum: ['normal', 'personal', 'private', 'confidential'] },
    categories: { type: 'array', items: { type: 'string' } },
    isReminderOn: { type: 'boolean' },
    reminderMinutesBeforeStart: { type: 'integer' },
  },
};
const eventId = { type: 'string', description: 'The event id, as returned by calendar_list' };

// name -> the socket method is the same name with a dot.
const TOOLS = [
  {
    name: 'calendar_list',
    description: 'List the events of the user\'s default calendar between two instants (recurring events ' +
      'expanded). Times are returned in UTC. Read-only.',
    inputSchema: {
      type: 'object',
      properties: {
        start: { type: 'string', description: 'ISO 8601 start, e.g. 2026-01-12T00:00:00Z' },
        end: { type: 'string', description: 'ISO 8601 end' },
      },
      required: ['start', 'end'],
    },
  },
  {
    name: 'calendar_get',
    description: 'Get one event in full by id. Read-only.',
    inputSchema: { type: 'object', properties: { id: eventId }, required: ['id'] },
  },
  {
    name: 'calendar_create',
    description: `Create an event without invitees (a personal block, a reminder) in the user's default calendar. ${GUARD_RULE}`,
    inputSchema: { type: 'object', properties: { event: eventFields }, required: ['event'] },
  },
  {
    name: 'calendar_update',
    description: `Change fields of an event that has no invitees. ${WRITE_RULE} ${GUARD_RULE}`,
    inputSchema: { type: 'object', properties: { id: eventId, patch: eventFields }, required: ['id', 'patch'] },
  },
  {
    name: 'calendar_delete',
    description: `Delete an event that has no invitees. ${WRITE_RULE} A meeting cannot be cancelled or declined here.`,
    inputSchema: { type: 'object', properties: { id: eventId }, required: ['id'] },
  },
];

function socketPath() {
  if (process.env.TE_SOCKET) return process.env.TE_SOCKET;
  // An agent host may launch us without XDG_RUNTIME_DIR; this is its standard value.
  const runtimeDir = process.env.XDG_RUNTIME_DIR || `/run/user/${process.getuid()}`;
  return path.join(runtimeDir, 'teams-for-linux-te.sock');
}

// One connection per call: a request line out, a response line back.
function callApp(method, params) {
  return new Promise((resolve, reject) => {
    const socket = net.createConnection(socketPath());
    let buffer = '';
    socket.setEncoding('utf8');
    socket.setTimeout(CALL_TIMEOUT_MS, () => socket.destroy(new Error('timeout')));
    socket.on('connect', () => socket.write(`${JSON.stringify({ id: 1, method, params })}\n`));
    socket.on('data', (chunk) => {
      buffer += chunk;
      const newline = buffer.indexOf('\n');
      if (newline === -1) return;
      socket.end();
      try {
        resolve(JSON.parse(buffer.slice(0, newline)));
      } catch (error) {
        reject(error);
      }
    });
    socket.on('error', reject);
    socket.on('close', () => reject(new Error('closed without a response')));
  });
}

async function callTool(name, args) {
  let response;
  try {
    response = await callApp(name.replace('_', '.'), args ?? {});
  } catch {
    return toolResult('Teams for Linux is not running, or its local calendar API is not enabled ' +
      '(see app/te/README.md in the teams-for-linux checkout).', true);
  }
  if (response?.error) return toolResult(String(response.error.message ?? response.error.code), true);
  return toolResult(JSON.stringify(response?.result ?? null, null, 2), false);
}

const toolResult = (text, isError) => ({ resultType: 'complete', content: [{ type: 'text', text }], isError });

class RpcError extends Error {
  constructor(code, message, data) {
    super(message);
    this.code = code;
    this.data = data;
  }
}

const serverMeta = { 'io.modelcontextprotocol/serverInfo': SERVER_INFO };

async function dispatch(method, params) {
  if (method !== 'initialize') {
    const requested = params?._meta?.[VERSION_KEY];
    if (requested !== undefined && ![...MODERN_VERSIONS, ...LEGACY_VERSIONS].includes(requested)) {
      throw new RpcError(-32022, 'Unsupported protocol version',
        { supported: [...MODERN_VERSIONS, ...LEGACY_VERSIONS], requested });
    }
  }
  switch (method) {
    case 'initialize':
      return {
        protocolVersion: LEGACY_VERSIONS.includes(params?.protocolVersion) ? params.protocolVersion : LEGACY_VERSIONS[0],
        capabilities: { tools: {} },
        serverInfo: SERVER_INFO,
      };
    case 'server/discover':
      return {
        resultType: 'complete',
        supportedVersions: MODERN_VERSIONS,
        capabilities: { tools: {} },
        _meta: serverMeta,
        ttlMs: 3600000,
        cacheScope: 'public',
      };
    case 'ping':
      return {};
    case 'tools/list':
      return { resultType: 'complete', tools: TOOLS, ttlMs: 3600000, cacheScope: 'public', _meta: serverMeta };
    case 'tools/call': {
      if (!TOOLS.some((tool) => tool.name === params?.name)) {
        throw new RpcError(-32602, 'Unknown tool');
      }
      return { ...(await callTool(params.name, params.arguments)), _meta: serverMeta };
    }
    default:
      throw new RpcError(-32601, 'Method not found');
  }
}

// One JSON-RPC line in; the response object, or null for a notification.
async function handleLine(line) {
  let message;
  try {
    message = JSON.parse(line);
  } catch {
    return { jsonrpc: '2.0', id: null, error: { code: -32700, message: 'Parse error' } };
  }
  if (message === null || typeof message !== 'object' || typeof message.method !== 'string') {
    return { jsonrpc: '2.0', id: message?.id ?? null, error: { code: -32600, message: 'Invalid request' } };
  }
  const isNotification = message.id === undefined;
  try {
    const result = await dispatch(message.method, message.params);
    return isNotification ? null : { jsonrpc: '2.0', id: message.id, result };
  } catch (error) {
    if (isNotification) return null; // notifications/initialized, notifications/cancelled, ...
    const rpc = error instanceof RpcError ? error : new RpcError(-32603, 'Internal error');
    return {
      jsonrpc: '2.0',
      id: message.id,
      error: { code: rpc.code, message: rpc.message, ...(rpc.data && { data: rpc.data }) },
    };
  }
}

if (require.main === module) {
  const lines = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
  lines.on('line', async (line) => {
    if (line.trim() === '') return;
    const response = await handleLine(line);
    if (response) process.stdout.write(`${JSON.stringify(response)}\n`);
  });
}

module.exports = { TOOLS, handleLine };
