import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';
import { AccountStore } from '../src/store.mjs';
import { makeTempDir, startMockMicrosoftServer } from './helpers/mock-servers.mjs';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const MCP_SERVER_PATH = path.join(REPO_ROOT, 'src', 'mcp-server.mjs');

class StdioMcpClient {
  constructor(child) {
    this.child = child;
    this.pending = new Map();
    this.nextId = 1;
    this.rl = readline.createInterface({ input: child.stdout });
    this.rl.on('line', (line) => {
      const trimmed = line.trim();
      if (!trimmed) return;
      const msg = JSON.parse(trimmed);
      const entry = this.pending.get(msg.id);
      if (entry) {
        this.pending.delete(msg.id);
        entry.resolve(msg);
      }
    });
  }

  request(method, params) {
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`Timeout waiting for MCP response to ${method}`));
      }, 5000);
      this.pending.set(id, {
        resolve: (msg) => {
          clearTimeout(timer);
          resolve(msg);
        },
      });
      this.child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`);
    });
  }

  notify(method, params) {
    this.child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', method, params })}\n`);
  }

  async close() {
    this.rl.close();
    this.child.stdin.end();
    await new Promise((resolve) => this.child.once('exit', resolve));
  }
}

test('Stdio MCP server end-to-end: initialize, tools/list, resources/read, cross-account tools/call, and errors', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer();

  const store = new AccountStore({ configDir: dir });
  const future = Date.now() + 3600_000;
  store.saveAccount('work', {
    clientId: 'cid-test',
    tenantId: 'common',
    email: 'alex@contoso.com',
    displayName: 'Alex Work',
    accessToken: 'tok-work',
    refreshToken: 'ref-tok-work',
    expiresAt: future,
  });
  store.saveAccount('personal', {
    clientId: 'cid-test',
    tenantId: 'consumers',
    email: 'alex.personal@outlook.com',
    displayName: 'Alex Personal',
    accessToken: 'tok-personal',
    refreshToken: 'ref-tok-personal',
    expiresAt: future,
  });

  const child = spawn(process.execPath, [MCP_SERVER_PATH], {
    env: {
      ...process.env,
      OUTLOOK_CONFIG_DIR: dir,
      OUTLOOK_CLIENT_ID: 'cid-test',
      OUTLOOK_AUTH_BASE_URL: mock.authBaseUrl,
      OUTLOOK_GRAPH_BASE_URL: mock.graphBaseUrl,
    },
    stdio: ['pipe', 'pipe', 'pipe'],
  });

  const client = new StdioMcpClient(child);
  try {
    // 1. Initialize handshake
    const init = await client.request('initialize', {
      protocolVersion: '2025-03-26',
      capabilities: {},
      clientInfo: { name: 'test-harness', version: '1.0.0' },
    });
    assert.equal(init.result.protocolVersion, '2025-03-26');
    assert.equal(init.result.serverInfo.name, 'outlook-multi-account');
    client.notify('notifications/initialized', {});

    // 2. Ping
    const ping = await client.request('ping', {});
    assert.deepEqual(ping.result, {});

    // 3. tools/list
    const toolsRes = await client.request('tools/list', {});
    const toolNames = toolsRes.result.tools.map((t) => t.name);
    assert.ok(toolNames.includes('outlook_list_accounts'));
    assert.ok(toolNames.includes('outlook_auth_pkce_start'));
    assert.ok(toolNames.includes('outlook_auth_device_start'));
    assert.ok(toolNames.includes('outlook_list_messages'));
    assert.ok(toolNames.includes('outlook_search_messages'));
    assert.ok(toolNames.includes('outlook_list_events'));
    assert.ok(toolNames.length >= 25);

    // 4. resources/list & resources/read
    const resList = await client.request('resources/list', {});
    assert.equal(resList.result.resources[0].uri, 'outlook://accounts');
    const resRead = await client.request('resources/read', { uri: 'outlook://accounts' });
    const parsedAccounts = JSON.parse(resRead.result.contents[0].text);
    assert.equal(parsedAccounts.count, 2);

    // 5. Cross-account "all" mail search via MCP tools/call
    const searchCall = await client.request('tools/call', {
      name: 'outlook_search_messages',
      arguments: { account: 'all', query: 'budget' },
    });
    assert.equal(searchCall.result.isError, false);
    const searchPayload = JSON.parse(searchCall.result.content[0].text);
    assert.deepEqual(searchPayload.accountsQueried, ['personal', 'work']);
    assert.equal(searchPayload.items.length, 2);
    assert.deepEqual(
      searchPayload.items.map((m) => m._account),
      ['personal', 'work']
    );

    // 6. Cross-account "all" calendarView via MCP tools/call
    const calCall = await client.request('tools/call', {
      name: 'outlook_list_events',
      arguments: {
        account: 'all',
        startDateTime: '2026-12-18T00:00:00Z',
        endDateTime: '2026-12-19T00:00:00Z',
      },
    });
    assert.equal(calCall.result.isError, false);
    const calPayload = JSON.parse(calCall.result.content[0].text);
    assert.deepEqual(
      calPayload.items.map((e) => e._account),
      ['personal', 'work']
    );

    // 7. PKCE start via MCP returns prompt=select_account URL
    const pkceCall = await client.request('tools/call', {
      name: 'outlook_auth_pkce_start',
      arguments: { alias: 'board' },
    });
    assert.equal(pkceCall.result.isError, false);
    const pkcePayload = JSON.parse(pkceCall.result.content[0].text);
    assert.equal(pkcePayload.prompt, 'select_account');
    assert.match(pkcePayload.authorizationUrl, /prompt=select_account/);
    assert.match(pkcePayload.authorizationUrl, /code_challenge_method=S256/);

    // 8. Sending mail with account="all" returns tool isError=true
    const badSend = await client.request('tools/call', {
      name: 'outlook_send_mail',
      arguments: { account: 'all', to: 'a@b.com', subject: 'Hi', body: 'Test' },
    });
    assert.equal(badSend.result.isError, true);
    assert.match(badSend.result.content[0].text, /single explicit account/i);

    // 9. Unknown method returns JSON-RPC -32601
    const unknown = await client.request('nonexistent/method', {});
    assert.equal(unknown.error.code, -32601);
  } finally {
    await client.close();
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
