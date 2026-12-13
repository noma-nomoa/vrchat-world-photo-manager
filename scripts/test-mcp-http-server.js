'use strict';

const assert = require('node:assert/strict');
const http = require('node:http');
const { test } = require('node:test');
const { MAX_BODY_BYTES, createMcpHttpServer } = require('../src/mcp-http-server');
const { createMcpProtocolHandler } = require('../src/mcp-protocol');

const TOKEN = 'a'.repeat(43);

function request(port, { method = 'POST', path = '/mcp', headers = {}, body = '' } = {}) {
  return new Promise((resolve, reject) => {
    const req = http.request({
      host: '127.0.0.1', port, method, path,
      headers: {
        Host: `127.0.0.1:${port}`,
        Authorization: `Bearer ${TOKEN}`,
        'Content-Type': 'application/json',
        ...headers,
      },
    }, (res) => {
      const chunks = [];
      res.on('data', (chunk) => chunks.push(chunk));
      res.on('end', () => resolve({ status: res.statusCode, headers: res.headers, body: Buffer.concat(chunks).toString('utf8') }));
    });
    req.on('error', reject);
    req.end(body);
  });
}

async function withServer(run) {
  let token = TOKEN;
  const protocol = createMcpProtocolHandler({
    serverInfo: { name: 'test', version: '1' },
    tools: { list: () => [], call: async () => ({}) },
  });
  const server = createMcpHttpServer({ handlePayload: protocol.handlePayload, getToken: () => token });
  const state = await server.start(0);
  assert.equal(state.status, 'listening');
  try {
    await run(state.port, server, (nextToken) => { token = nextToken; });
  } finally {
    await server.stop();
  }
}

const PING = JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'ping' });

test('answers a request with JSON and a notification with 202', async () => {
  await withServer(async (port) => {
    const reply = await request(port, { body: PING });
    assert.equal(reply.status, 200);
    assert.match(reply.headers['content-type'], /application\/json/);
    assert.deepEqual(JSON.parse(reply.body), { jsonrpc: '2.0', id: 1, result: {} });

    const notification = await request(port, { body: JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }) });
    assert.equal(notification.status, 202);
    assert.equal(notification.body, '');
  });
});

test('refuses a wrong path, browser origins, foreign hosts and bad tokens', async () => {
  await withServer(async (port, _server, setToken) => {
    assert.equal((await request(port, { path: '/other', body: PING })).status, 404);
    assert.equal((await request(port, { headers: { Origin: 'https://example.com' }, body: PING })).status, 403);
    assert.equal((await request(port, { headers: { Host: `evil.example:${port}` }, body: PING })).status, 403);
    assert.equal((await request(port, { headers: { Host: `localhost:${port}` }, body: PING })).status, 200);
    assert.equal((await request(port, { headers: { Authorization: '' }, body: PING })).status, 401);
    assert.equal((await request(port, { headers: { Authorization: `Bearer ${'b'.repeat(43)}` }, body: PING })).status, 401);

    setToken('c'.repeat(43));
    assert.equal((await request(port, { body: PING })).status, 401, 'a regenerated token applies at once');

    setToken('');
    assert.equal((await request(port, { headers: { Authorization: 'Bearer ' }, body: PING })).status, 401, 'an empty token never matches');
  });
});

test('refuses GET, oversized bodies and invalid JSON', async () => {
  await withServer(async (port) => {
    const get = await request(port, { method: 'GET' });
    assert.equal(get.status, 405);
    assert.equal(get.headers.allow, 'POST');
    assert.equal((await request(port, { body: 'x'.repeat(MAX_BODY_BYTES + 1) })).status, 413);
    const invalid = await request(port, { body: '{' });
    assert.equal(invalid.status, 400);
    assert.equal(JSON.parse(invalid.body).error.code, -32700);
  });
});

test('reports a port that is in use and stops cleanly', async () => {
  await withServer(async (port) => {
    const second = createMcpHttpServer({ handlePayload: async () => null, getToken: () => TOKEN });
    const state = await second.start(port);
    assert.equal(state.status, 'port-in-use');
    assert.equal((await second.stop()).status, 'stopped');
  });
});
