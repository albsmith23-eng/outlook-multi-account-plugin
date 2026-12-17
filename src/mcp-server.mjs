#!/usr/bin/env node
import readline from 'node:readline';
import { pathToFileURL } from 'node:url';
import { PLUGIN_NAME, PLUGIN_VERSION } from './constants.mjs';
import { createPluginRuntime } from './index.mjs';
import { createToolDispatcher, TOOL_DEFINITIONS } from './tools.mjs';
import { debugLog } from './utils.mjs';

const SUPPORTED_PROTOCOL_VERSIONS = new Set([
  '2024-11-05',
  '2025-03-26',
  '2025-06-18',
]);

const DEFAULT_PROTOCOL_VERSION = '2025-03-26';

export function createMcpServer(options = {}) {
  const runtime = options.runtime || createPluginRuntime(options);
  const { store, oauth } = runtime;
  const dispatchTool = createToolDispatcher(runtime);

  const resources = [
    {
      uri: 'outlook://accounts',
      name: 'Connected Outlook & Microsoft 365 Accounts',
      description: 'Live summary of all configured named Outlook/Microsoft 365 accounts and token health.',
      mimeType: 'application/json',
    },
  ];

  async function handleRequest(message) {
    if (!message || typeof message !== 'object' || message.jsonrpc !== '2.0') {
      return {
        jsonrpc: '2.0',
        id: message?.id ?? null,
        error: { code: -32600, message: 'Invalid JSON-RPC 2.0 request.' },
      };
    }

    const { id, method, params } = message;
    const isNotification = id === undefined;

    if (typeof method !== 'string') {
      if (isNotification) return null;
      return {
        jsonrpc: '2.0',
        id,
        error: { code: -32600, message: 'Missing method name.' },
      };
    }

    try {
      switch (method) {
        case 'initialize': {
          const requested = params?.protocolVersion;
          const protocolVersion = SUPPORTED_PROTOCOL_VERSIONS.has(requested)
            ? requested
            : DEFAULT_PROTOCOL_VERSION;
          return {
            jsonrpc: '2.0',
            id,
            result: {
              protocolVersion,
              capabilities: {
                tools: { listChanged: false },
                resources: { subscribe: false, listChanged: false },
              },
              serverInfo: {
                name: PLUGIN_NAME,
                version: PLUGIN_VERSION,
              },
            },
          };
        }

        case 'notifications/initialized':
        case 'notifications/cancelled':
          return null;

        case 'ping':
          return { jsonrpc: '2.0', id, result: {} };

        case 'tools/list':
          return {
            jsonrpc: '2.0',
            id,
            result: { tools: TOOL_DEFINITIONS },
          };

        case 'tools/call': {
          const toolName = params?.name;
          const toolArgs = params?.arguments || {};
          if (!toolName || typeof toolName !== 'string') {
            return {
              jsonrpc: '2.0',
              id,
              error: { code: -32602, message: 'tools/call requires a string params.name.' },
            };
          }

          try {
            const output = await dispatchTool(toolName, toolArgs);
            return {
              jsonrpc: '2.0',
              id,
              result: {
                content: [
                  {
                    type: 'text',
                    text: JSON.stringify(output, null, 2),
                  },
                ],
                isError: false,
              },
            };
          } catch (err) {
            return {
              jsonrpc: '2.0',
              id,
              result: {
                content: [
                  {
                    type: 'text',
                    text: JSON.stringify(
                      {
                        error: err?.message || String(err),
                        code: err?.code || null,
                        status: err?.status || null,
                      },
                      null,
                      2
                    ),
                  },
                ],
                isError: true,
              },
            };
          }
        }

        case 'resources/list':
          return {
            jsonrpc: '2.0',
            id,
            result: { resources },
          };

        case 'resources/read': {
          const uri = params?.uri;
          if (uri !== 'outlook://accounts') {
            return {
              jsonrpc: '2.0',
              id,
              error: { code: -32602, message: `Unknown resource URI: ${uri}` },
            };
          }
          const config = store.getConfig();
          const accounts = store.listAccounts();
          return {
            jsonrpc: '2.0',
            id,
            result: {
              contents: [
                {
                  uri,
                  mimeType: 'application/json',
                  text: JSON.stringify(
                    {
                      count: accounts.length,
                      defaultAccount: config.defaultAccount,
                      accounts,
                    },
                    null,
                    2
                  ),
                },
              ],
            },
          };
        }

        default:
          if (isNotification) return null;
          return {
            jsonrpc: '2.0',
            id,
            error: { code: -32601, message: `Method not found: ${method}` },
          };
      }
    } catch (err) {
      if (isNotification) return null;
      return {
        jsonrpc: '2.0',
        id,
        error: { code: -32603, message: err?.message || 'Internal server error' },
      };
    }
  }

  function startStdio(input = process.stdin, output = process.stdout) {
    const rl = readline.createInterface({ input, crlfDelay: Infinity });
    const writeJson = (obj) => {
      output.write(`${JSON.stringify(obj)}\n`);
    };

    rl.on('line', async (line) => {
      const trimmed = line.trim();
      if (!trimmed) return;

      let parsed;
      try {
        parsed = JSON.parse(trimmed);
      } catch {
        writeJson({
          jsonrpc: '2.0',
          id: null,
          error: { code: -32700, message: 'Parse error: invalid JSON.' },
        });
        return;
      }

      if (Array.isArray(parsed)) {
        const responses = (await Promise.all(parsed.map((item) => handleRequest(item)))).filter(
          Boolean
        );
        if (responses.length) {
          writeJson(responses);
        }
        return;
      }

      const response = await handleRequest(parsed);
      if (response) {
        writeJson(response);
      }
    });

    const shutdown = () => {
      debugLog('Shutting down MCP server');
      oauth.closeAllSessions();
    };

    rl.on('close', shutdown);
    return { rl, shutdown };
  }

  return { runtime, handleRequest, startStdio };
}

const isDirectEntry =
  process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href;

if (isDirectEntry) {
  const server = createMcpServer();
  const { shutdown } = server.startStdio();
  process.on('SIGINT', () => {
    shutdown();
    process.exit(0);
  });
  process.on('SIGTERM', () => {
    shutdown();
    process.exit(0);
  });
}
