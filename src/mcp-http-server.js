'use strict';

// Loopback-only Streamable HTTP endpoint for the MCP handler. One POST
// carries one JSON-RPC payload and gets one JSON reply; there are no
// sessions, no server-sent events and no GET stream. Checks, in order:
// path, Origin (any browser page is refused), Host, bearer token, size.

const http = require('node:http');
const { timingSafeEqual } = require('node:crypto');
const {
  JSON_RPC_ERRORS,
  createErrorResponse,
} = require('./mcp-protocol');

const MCP_HOST = '127.0.0.1';
const MCP_PATH = '/mcp';
const MAX_BODY_BYTES = 1024 * 1024;

function tokensMatch(expected, received) {
  if (typeof expected !== 'string' || expected.length === 0) {
    return false;
  }

  const expectedBytes = Buffer.from(expected, 'utf8');
  const receivedBytes = Buffer.from(typeof received === 'string' ? received : '', 'utf8');

  if (expectedBytes.length !== receivedBytes.length) {
    return false;
  }

  return timingSafeEqual(expectedBytes, receivedBytes);
}

function readBearerToken(request) {
  const header = request.headers.authorization;
  const matched =
    typeof header === 'string' ? header.match(/^Bearer\s+(.+)$/i) : null;
  return matched ? matched[1].trim() : '';
}

function isAllowedHost(hostHeader, port) {
  return hostHeader === `${MCP_HOST}:${port}` || hostHeader === `localhost:${port}`;
}

function sendJson(response, statusCode, body, extraHeaders = {}) {
  const text = JSON.stringify(body);
  response.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(text),
    'Cache-Control': 'no-store',
    ...extraHeaders,
  });
  response.end(text);
}

function sendEmpty(response, statusCode, extraHeaders = {}) {
  response.writeHead(statusCode, { 'Content-Length': 0, ...extraHeaders });
  response.end();
}

function readBody(request) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    let tooLarge = false;

    request.on('data', (chunk) => {
      if (tooLarge) {
        return;
      }

      size += chunk.length;

      if (size > MAX_BODY_BYTES) {
        tooLarge = true;
        chunks.length = 0;
        return;
      }

      chunks.push(chunk);
    });
    request.on('end', () => {
      resolve(tooLarge ? null : Buffer.concat(chunks).toString('utf8'));
    });
    request.on('error', reject);
  });
}

// handlePayload(payload) -> reply object/array, or null for no reply.
// getToken() is read on every request so a regenerated token applies at once.
function createMcpHttpServer({ handlePayload, getToken, onError = () => {} }) {
  let server = null;
  let state = { status: 'stopped', port: null };

  async function handleHttpRequest(request, response) {
    const port = state.port;
    const requestPath = (request.url || '').split('?')[0];

    if (requestPath !== MCP_PATH) {
      sendEmpty(response, 404);
      return;
    }

    if (request.headers.origin !== undefined) {
      sendEmpty(response, 403);
      return;
    }

    if (!isAllowedHost(request.headers.host, port)) {
      sendEmpty(response, 403);
      return;
    }

    if (!tokensMatch(getToken(), readBearerToken(request))) {
      sendEmpty(response, 401, { 'WWW-Authenticate': 'Bearer' });
      return;
    }

    if (request.method !== 'POST') {
      sendEmpty(response, 405, { Allow: 'POST' });
      return;
    }

    const body = await readBody(request);

    if (body === null) {
      sendEmpty(response, 413);
      return;
    }

    let payload;

    try {
      payload = JSON.parse(body);
    } catch {
      sendJson(
        response,
        400,
        createErrorResponse(null, JSON_RPC_ERRORS.parseError, 'Parse error')
      );
      return;
    }

    const reply = await handlePayload(payload);

    if (reply === null) {
      sendEmpty(response, 202);
      return;
    }

    sendJson(response, 200, reply);
  }

  function start(port) {
    if (server) {
      return Promise.resolve(getState());
    }

    state = { status: 'starting', port };

    return new Promise((resolve) => {
      const nextServer = http.createServer((request, response) => {
        handleHttpRequest(request, response).catch((error) => {
          onError(error);

          if (!response.headersSent) {
            sendJson(
              response,
              500,
              createErrorResponse(null, JSON_RPC_ERRORS.internalError, 'Internal error')
            );
          } else {
            response.destroy();
          }
        });
      });

      nextServer.once('error', (error) => {
        state = {
          status: error?.code === 'EADDRINUSE' ? 'port-in-use' : 'error',
          port,
        };
        onError(error);
        resolve(getState());
      });
      nextServer.listen(port, MCP_HOST, () => {
        server = nextServer;
        state = { status: 'listening', port: nextServer.address().port };
        resolve(getState());
      });
    });
  }

  function stop() {
    const runningServer = server;
    server = null;
    state = { status: 'stopped', port: null };

    if (!runningServer) {
      return Promise.resolve(getState());
    }

    return new Promise((resolve) => {
      runningServer.close(() => resolve(getState()));
      runningServer.closeAllConnections?.();
    });
  }

  function getState() {
    return { ...state };
  }

  return { start, stop, getState };
}

module.exports = {
  MCP_HOST,
  MCP_PATH,
  MAX_BODY_BYTES,
  createMcpHttpServer,
};
