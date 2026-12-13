'use strict';

// Minimal Model Context Protocol (JSON-RPC 2.0) handler for the tools-only
// server. It knows nothing about HTTP or Electron: the HTTP layer passes a
// parsed message in and sends back whatever this returns (null means the
// message was a notification or a response and needs no reply).

const SUPPORTED_PROTOCOL_VERSIONS = Object.freeze([
  '2025-11-25',
  '2025-06-18',
  '2025-03-26',
  '2024-11-05',
]);
const LATEST_PROTOCOL_VERSION = SUPPORTED_PROTOCOL_VERSIONS[0];

const JSON_RPC_ERRORS = Object.freeze({
  parseError: -32700,
  invalidRequest: -32600,
  methodNotFound: -32601,
  invalidParams: -32602,
  internalError: -32603,
});

class McpToolInputError extends Error {}

function negotiateProtocolVersion(requestedVersion) {
  return SUPPORTED_PROTOCOL_VERSIONS.includes(requestedVersion)
    ? requestedVersion
    : LATEST_PROTOCOL_VERSION;
}

function createErrorResponse(id, code, message) {
  return { jsonrpc: '2.0', id: id ?? null, error: { code, message } };
}

function createResultResponse(id, result) {
  return { jsonrpc: '2.0', id, result };
}

function isValidId(id) {
  return typeof id === 'string' || (typeof id === 'number' && Number.isFinite(id));
}

// tools: { list(): [{ name, description, inputSchema, annotations }],
//          call(name, args): Promise<any> | any }
// call throws McpToolInputError for bad arguments or a missing item; the
// message goes back to the AI as a tool error it can read and correct.
function createMcpProtocolHandler({ serverInfo, instructions = '', tools }) {
  async function handleRequest(method, params) {
    switch (method) {
      case 'initialize':
        return {
          protocolVersion: negotiateProtocolVersion(params?.protocolVersion),
          capabilities: { tools: { listChanged: false } },
          serverInfo,
          ...(instructions ? { instructions } : {}),
        };
      case 'ping':
        return {};
      case 'tools/list':
        return { tools: tools.list() };
      case 'tools/call': {
        const name = params?.name;
        const toolExists =
          typeof name === 'string' &&
          tools.list().some((tool) => tool.name === name);

        if (!toolExists) {
          const error = new Error(`Unknown tool: ${String(name)}`);
          error.code = JSON_RPC_ERRORS.invalidParams;
          throw error;
        }

        try {
          const result = await tools.call(name, params?.arguments ?? {});
          return {
            content: [{ type: 'text', text: JSON.stringify(result) }],
            isError: false,
          };
        } catch (error) {
          if (error instanceof McpToolInputError) {
            return {
              content: [{ type: 'text', text: error.message }],
              isError: true,
            };
          }

          throw error;
        }
      }
      default: {
        const error = new Error(`Method not found: ${String(method)}`);
        error.code = JSON_RPC_ERRORS.methodNotFound;
        throw error;
      }
    }
  }

  async function handleMessage(message) {
    if (!message || typeof message !== 'object' || Array.isArray(message)) {
      return createErrorResponse(null, JSON_RPC_ERRORS.invalidRequest, 'Invalid request');
    }

    const hasId = Object.prototype.hasOwnProperty.call(message, 'id');

    // Responses from the client and notifications need no reply.
    if (!message.method && (hasId && ('result' in message || 'error' in message))) {
      return null;
    }

    if (message.jsonrpc !== '2.0' || typeof message.method !== 'string') {
      return createErrorResponse(
        hasId && isValidId(message.id) ? message.id : null,
        JSON_RPC_ERRORS.invalidRequest,
        'Invalid request'
      );
    }

    if (!hasId) {
      return null;
    }

    if (!isValidId(message.id)) {
      return createErrorResponse(null, JSON_RPC_ERRORS.invalidRequest, 'Invalid request id');
    }

    try {
      return createResultResponse(
        message.id,
        await handleRequest(message.method, message.params)
      );
    } catch (error) {
      return createErrorResponse(
        message.id,
        Number.isInteger(error?.code) ? error.code : JSON_RPC_ERRORS.internalError,
        Number.isInteger(error?.code) ? error.message : 'Internal error'
      );
    }
  }

  // The 2025-03-26 transport allowed a JSON array of messages. Answer each
  // request in order and drop notifications; reply nothing when none remain.
  async function handlePayload(payload) {
    if (Array.isArray(payload)) {
      if (payload.length === 0) {
        return createErrorResponse(null, JSON_RPC_ERRORS.invalidRequest, 'Empty batch');
      }

      const responses = [];

      for (const message of payload) {
        const response = await handleMessage(message);

        if (response) {
          responses.push(response);
        }
      }

      return responses.length > 0 ? responses : null;
    }

    return handleMessage(payload);
  }

  return { handleMessage, handlePayload };
}

module.exports = {
  SUPPORTED_PROTOCOL_VERSIONS,
  LATEST_PROTOCOL_VERSION,
  JSON_RPC_ERRORS,
  McpToolInputError,
  negotiateProtocolVersion,
  createErrorResponse,
  createMcpProtocolHandler,
};
