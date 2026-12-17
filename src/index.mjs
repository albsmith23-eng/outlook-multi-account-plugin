export * from './constants.mjs';
export * from './utils.mjs';
export { AccountStore } from './store.mjs';
export { OAuthManager } from './oauth.mjs';
export { GraphClient, GraphApiError } from './graph.mjs';
export { MultiAccountService } from './fanout.mjs';
export { TOOL_DEFINITIONS, createToolDispatcher } from './tools.mjs';
export { createMcpServer } from './mcp-server.mjs';
export { runCli } from './cli.mjs';

import { AccountStore } from './store.mjs';
import { OAuthManager } from './oauth.mjs';
import { GraphClient } from './graph.mjs';
import { MultiAccountService } from './fanout.mjs';

export function createPluginRuntime(options = {}) {
  const store = new AccountStore({
    configDir: options.configDir,
    encryptionKey: options.encryptionKey,
    env: options.env,
  });
  const oauth = new OAuthManager({
    store,
    env: options.env,
    authBaseUrl: options.authBaseUrl,
    graphBaseUrl: options.graphBaseUrl,
    fetchImpl: options.fetchImpl,
  });
  const graph = new GraphClient({
    oauth,
    env: options.env,
    graphBaseUrl: options.graphBaseUrl,
    fetchImpl: options.fetchImpl,
    maxRetries: options.maxRetries,
    baseRetryDelayMs: options.baseRetryDelayMs,
  });
  const service = new MultiAccountService({
    store,
    oauth,
    graph,
    concurrency: options.concurrency,
  });
  return { store, oauth, graph, service };
}
