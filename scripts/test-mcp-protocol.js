'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const {
  LATEST_PROTOCOL_VERSION,
  McpToolInputError,
  createMcpProtocolHandler,
} = require('../src/mcp-protocol');

function createHandler() {
  return createMcpProtocolHandler({
    serverInfo: { name: 'worldshot-log', version: '0.0.0-test' },
    instructions: 'test instructions',
    tools: {
      list: () => [{ name: 'echo', description: 'Echo', inputSchema: { type: 'object' } }],
      call: async (name, args) => {
        if (args.fail) throw new McpToolInputError('bad input');
        if (args.crash) throw new Error('secret internal detail');
        return { name, args };
      },
    },
  });
}

test('initialize returns the requested supported version, else the latest', async () => {
  const handler = createHandler();
  const supported = await handler.handleMessage({
    jsonrpc: '2.0', id: 1, method: 'initialize',
    params: { protocolVersion: '2025-03-26', capabilities: {}, clientInfo: { name: 't', version: '1' } },
  });
  assert.equal(supported.result.protocolVersion, '2025-03-26');
  assert.deepEqual(supported.result.capabilities, { tools: { listChanged: false } });
  assert.equal(supported.result.serverInfo.name, 'worldshot-log');
  assert.equal(supported.result.instructions, 'test instructions');

  const unknown = await handler.handleMessage({
    jsonrpc: '2.0', id: 2, method: 'initialize', params: { protocolVersion: '1999-01-01' },
  });
  assert.equal(unknown.result.protocolVersion, LATEST_PROTOCOL_VERSION);
});

test('notifications and client responses get no reply', async () => {
  const handler = createHandler();
  assert.equal(await handler.handleMessage({ jsonrpc: '2.0', method: 'notifications/initialized' }), null);
  assert.equal(await handler.handleMessage({ jsonrpc: '2.0', id: 5, result: {} }), null);
});

test('ping, tools/list and tools/call', async () => {
  const handler = createHandler();
  assert.deepEqual((await handler.handleMessage({ jsonrpc: '2.0', id: 'a', method: 'ping' })).result, {});
  const listed = await handler.handleMessage({ jsonrpc: '2.0', id: 3, method: 'tools/list' });
  assert.equal(listed.result.tools[0].name, 'echo');
  const called = await handler.handleMessage({
    jsonrpc: '2.0', id: 4, method: 'tools/call', params: { name: 'echo', arguments: { x: 1 } },
  });
  assert.equal(called.result.isError, false);
  assert.deepEqual(JSON.parse(called.result.content[0].text), { name: 'echo', args: { x: 1 } });
});

test('tool input errors come back as readable tool errors', async () => {
  const handler = createHandler();
  const response = await handler.handleMessage({
    jsonrpc: '2.0', id: 6, method: 'tools/call', params: { name: 'echo', arguments: { fail: true } },
  });
  assert.equal(response.result.isError, true);
  assert.equal(response.result.content[0].text, 'bad input');
});

test('unexpected errors do not leak their message', async () => {
  const handler = createHandler();
  const response = await handler.handleMessage({
    jsonrpc: '2.0', id: 7, method: 'tools/call', params: { name: 'echo', arguments: { crash: true } },
  });
  assert.equal(response.error.code, -32603);
  assert.equal(response.error.message, 'Internal error');
});

test('unknown methods, unknown tools and malformed requests', async () => {
  const handler = createHandler();
  assert.equal((await handler.handleMessage({ jsonrpc: '2.0', id: 8, method: 'resources/list' })).error.code, -32601);
  assert.equal((await handler.handleMessage({
    jsonrpc: '2.0', id: 9, method: 'tools/call', params: { name: 'nope' },
  })).error.code, -32602);
  assert.equal((await handler.handleMessage({ id: 10, method: 'ping' })).error.code, -32600);
  assert.equal((await handler.handleMessage([])).error.code, -32600);
  assert.equal((await handler.handleMessage({ jsonrpc: '2.0', id: {}, method: 'ping' })).error.code, -32600);
});

test('batches answer requests in order and skip notifications', async () => {
  const handler = createHandler();
  const replies = await handler.handlePayload([
    { jsonrpc: '2.0', method: 'notifications/initialized' },
    { jsonrpc: '2.0', id: 1, method: 'ping' },
    { jsonrpc: '2.0', id: 2, method: 'ping' },
  ]);
  assert.deepEqual(replies.map((reply) => reply.id), [1, 2]);
  assert.equal(await handler.handlePayload([{ jsonrpc: '2.0', method: 'notifications/initialized' }]), null);
  assert.equal((await handler.handlePayload([])).error.code, -32600);
});
