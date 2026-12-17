import test from 'node:test';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { AccountStore } from '../src/store.mjs';
import { makeTempDir, startMockMicrosoftServer } from './helpers/mock-servers.mjs';

const execFileAsync = promisify(execFile);
const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const CLI_PATH = path.join(REPO_ROOT, 'bin', 'outlook-multi.mjs');

async function runCliSubprocess(args, env = {}) {
  try {
    const { stdout, stderr } = await execFileAsync(process.execPath, [CLI_PATH, ...args], {
      env: { ...process.env, ...env },
    });
    return { code: 0, stdout, stderr };
  } catch (err) {
    return { code: err.code ?? 1, stdout: err.stdout || '', stderr: err.stderr || '' };
  }
}

test('CLI supports --help, --version, config, accounts, and cross-account mail/search/calendar queries', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer();
  try {
    const env = {
      OUTLOOK_CONFIG_DIR: dir,
      OUTLOOK_AUTH_BASE_URL: mock.authBaseUrl,
      OUTLOOK_GRAPH_BASE_URL: mock.graphBaseUrl,
    };

    const help = await runCliSubprocess(['--help'], env);
    assert.equal(help.code, 0);
    assert.match(help.stdout, /outlook-multi <command>/);

    const ver = await runCliSubprocess(['--version'], env);
    assert.equal(ver.code, 0);
    assert.match(ver.stdout, /outlook-multi-account 1\.0\.0/);

    const cfgSet = await runCliSubprocess(
      ['config', 'set', '--client-id', 'cid-cli-test', '--tenant', 'common', '--json'],
      env
    );
    assert.equal(cfgSet.code, 0);
    assert.equal(JSON.parse(cfgSet.stdout).clientId, 'cid-cli-test');

    // Seed two accounts
    const store = new AccountStore({ configDir: dir });
    const future = Date.now() + 3600_000;
    store.saveAccount('work', {
      clientId: 'cid-cli-test',
      tenantId: 'common',
      email: 'alex@contoso.com',
      accessToken: 'tok-work',
      refreshToken: 'ref-tok-work',
      expiresAt: future,
    });
    store.saveAccount('personal', {
      clientId: 'cid-cli-test',
      tenantId: 'consumers',
      email: 'alex.personal@outlook.com',
      accessToken: 'tok-personal',
      refreshToken: 'ref-tok-personal',
      expiresAt: future,
    });

    const accountsRes = await runCliSubprocess(['accounts', 'list', '--json'], env);
    assert.equal(accountsRes.code, 0);
    assert.equal(JSON.parse(accountsRes.stdout).count, 2);

    const mailList = await runCliSubprocess(
      ['mail', 'list', '--account', 'all', '--unread', '--json'],
      env
    );
    assert.equal(mailList.code, 0);
    const mailJson = JSON.parse(mailList.stdout);
    assert.equal(mailJson.items.length, 2);
    assert.deepEqual(
      mailJson.items.map((m) => m._account),
      ['personal', 'work']
    );

    const mailSearch = await runCliSubprocess(
      ['mail', 'search', 'budget', '--account', 'all', '--json'],
      env
    );
    assert.equal(mailSearch.code, 0);
    assert.equal(JSON.parse(mailSearch.stdout).items.length, 2);

    const calList = await runCliSubprocess(
      [
        'calendar',
        'list',
        '--account',
        'all',
        '--start',
        '2026-12-18T00:00:00Z',
        '--end',
        '2026-12-19T00:00:00Z',
        '--json',
      ],
      env
    );
    assert.equal(calList.code, 0);
    const calJson = JSON.parse(calList.stdout);
    assert.deepEqual(
      calJson.items.map((e) => [e._account, e.subject]),
      [
        ['personal', 'Dentist Appointment'],
        ['work', 'Architecture Review'],
      ]
    );

    const badCmd = await runCliSubprocess(['unknown-cmd'], env);
    assert.equal(badCmd.code, 1);
    assert.match(badCmd.stderr, /Unknown command/);
  } finally {
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
