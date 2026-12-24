'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const net = require('node:net');
const os = require('node:os');
const path = require('node:path');
const { once } = require('node:events');
const { spawn } = require('node:child_process');
const { TOOLS } = require('../../scripts/te-mcp');

const SCRIPT = path.join(__dirname, '../../scripts/te-mcp.js');

// A stand-in for the app's socket: records requests, answers from `reply`.
async function fakeApp(t, reply) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'te-mcp-'));
  const socketPath = path.join(dir, 'app.sock');
  const requests = [];
  const server = net.createServer((socket) => {
    socket.setEncoding('utf8');
    socket.on('data', (chunk) => {
      const request = JSON.parse(chunk);
      requests.push(request);
      socket.write(`${JSON.stringify({ id: request.id, ...reply(request) })}\n`);
    });
  }).listen(socketPath);
  await once(server, 'listening');
  t.after(() => { server.close(); fs.rmSync(dir, { recursive: true, force: true }); });
  return { socketPath, requests };
}

// Run the real script over stdio: send the lines, collect the response lines.
async function mcp(socketPath, messages) {
  const child = spawn(process.execPath, [SCRIPT], { env: { ...process.env, TE_SOCKET: socketPath } });
  let out = '';
  child.stdout.setEncoding('utf8').on('data', (chunk) => { out += chunk; });
  child.stdin.end(messages.map((m) => `${typeof m === 'string' ? m : JSON.stringify(m)}\n`).join(''));
  await once(child, 'close');
  return out.trim().split('\n').filter(Boolean).map((line) => JSON.parse(line));
}
const byId = (responses, id) => responses.find((r) => r.id === id);

test('legacy handshake: initialize, initialized, ping, tools/list', async () => {
  const responses = await mcp('/nonexistent', [
    { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '0' } } },
    { jsonrpc: '2.0', method: 'notifications/initialized' },
    { jsonrpc: '2.0', id: 2, method: 'ping' },
    { jsonrpc: '2.0', id: 3, method: 'tools/list' },
  ]);
  assert.equal(responses.length, 3, 'the notification gets no response');
  const init = byId(responses, 1).result;
  assert.equal(init.protocolVersion, '2025-06-18');
  assert.deepEqual(init.capabilities, { tools: {} });
  assert.equal(typeof init.serverInfo.name, 'string');
  assert.equal(typeof init.serverInfo.version, 'string');
  assert.deepEqual(byId(responses, 2), { jsonrpc: '2.0', id: 2, result: {} });
  const { tools } = byId(responses, 3).result;
  assert.deepEqual(tools.map((tool) => tool.name),
    ['calendar_list', 'calendar_get', 'calendar_create', 'calendar_update', 'calendar_delete']);
  for (const tool of tools) {
    assert.equal(tool.inputSchema.type, 'object', tool.name);
    assert.ok(tool.description.length > 20, tool.name);
  }
});

test('initialize answers an unknown version with one the server speaks', async () => {
  const [response] = await mcp('/nonexistent', [
    { jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '1999-01-01' } },
  ]);
  assert.equal(response.result.protocolVersion, '2025-11-25');
});

test('stateless era: server/discover, per-request version, unsupported version', async () => {
  const meta = (version) => ({ _meta: { 'io.modelcontextprotocol/protocolVersion': version } });
  const responses = await mcp('/nonexistent', [
    { jsonrpc: '2.0', id: 'd', method: 'server/discover', params: meta('2026-07-28') },
    { jsonrpc: '2.0', id: 'l', method: 'tools/list', params: meta('2026-07-28') },
    { jsonrpc: '2.0', id: 'u', method: 'tools/list', params: meta('1900-01-01') },
  ]);
  const discover = byId(responses, 'd').result;
  assert.equal(discover.resultType, 'complete');
  assert.deepEqual(discover.supportedVersions, ['2026-07-28']);
  assert.deepEqual(discover.capabilities, { tools: {} });
  assert.ok(discover._meta['io.modelcontextprotocol/serverInfo'].name);
  assert.equal(typeof discover.ttlMs, 'number');
  const list = byId(responses, 'l').result;
  assert.equal(list.resultType, 'complete');
  assert.equal(list.tools.length, 5);
  assert.ok(list.cacheScope);
  const unsupported = byId(responses, 'u').error;
  assert.equal(unsupported.code, -32022);
  assert.equal(unsupported.data.requested, '1900-01-01');
  assert.ok(unsupported.data.supported.includes('2026-07-28'));
});

test('tools/call forwards to the socket method and returns the result as text', async (t) => {
  const app = await fakeApp(t, () => ({ result: { id: 'NEW' } }));
  const [response] = await mcp(app.socketPath, [
    { jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'calendar_create', arguments: { event: { subject: 's' } } } },
  ]);
  assert.deepEqual(app.requests.map(({ method, params }) => ({ method, params })),
    [{ method: 'calendar.create', params: { event: { subject: 's' } } }]);
  assert.equal(response.result.isError, false);
  assert.equal(response.result.resultType, 'complete');
  assert.deepEqual(JSON.parse(response.result.content[0].text), { id: 'NEW' });
  assert.equal(response.result.content[0].type, 'text');
});

test('tools/call returns the app\'s refusal text as a tool error', async (t) => {
  const refusal = 'Refused: the event has attendees';
  const app = await fakeApp(t, () => ({ error: { code: 'refused', message: refusal } }));
  const [response] = await mcp(app.socketPath, [
    { jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'calendar_update', arguments: { id: 'X', patch: { subject: 's' } } } },
  ]);
  assert.equal(response.error, undefined, 'a refusal is a tool result, not a protocol error');
  assert.equal(response.result.isError, true);
  assert.deepEqual(response.result.content, [{ type: 'text', text: refusal }]);
});

test('tools/call without the app running is a tool error', async () => {
  const [response] = await mcp('/nonexistent/app.sock', [
    { jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'calendar_list', arguments: { start: 'a', end: 'b' } } },
  ]);
  assert.equal(response.result.isError, true);
  assert.match(response.result.content[0].text, /not running|not enabled/);
});

test('protocol errors: unknown tool, unknown method, bad JSON', async (t) => {
  const app = await fakeApp(t, () => ({ result: {} }));
  const responses = await mcp(app.socketPath, [
    { jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'calendar_forward', arguments: {} } },
    { jsonrpc: '2.0', id: 2, method: 'resources/list' },
    'not json',
  ]);
  assert.equal(byId(responses, 1).error.code, -32602);
  assert.equal(byId(responses, 2).error.code, -32601);
  assert.equal(byId(responses, null).error.code, -32700);
  assert.deepEqual(app.requests, [], 'an unknown tool never reaches the app');
});

test('the write tools state the guard\'s rule and expose no attendee field', () => {
  for (const name of ['calendar_create', 'calendar_update', 'calendar_delete']) {
    assert.match(TOOLS.find((tool) => tool.name === name).description, /invitees|attendee/, name);
  }
  assert.ok(!JSON.stringify(TOOLS.map((tool) => tool.inputSchema.properties)).includes('"attendees"'));
});
