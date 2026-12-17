import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import { AccountStore } from '../src/store.mjs';
import { OAuthManager } from '../src/oauth.mjs';
import { generateCodeChallenge, generateCodeVerifier } from '../src/utils.mjs';
import { makeTempDir, startMockMicrosoftServer } from './helpers/mock-servers.mjs';

test('PKCE S256 verifier/challenge conforms to RFC 7636', () => {
  const verifier = generateCodeVerifier();
  assert.ok(verifier.length >= 43 && verifier.length <= 128);
  assert.match(verifier, /^[A-Za-z0-9_-]+$/);

  const challenge = generateCodeChallenge(verifier);
  const expected = crypto
    .createHash('sha256')
    .update(verifier, 'ascii')
    .digest('base64url');
  assert.equal(challenge, expected);
});

test('PKCE flow enforces prompt=select_account, validates state, exchanges code, and persists /me profile', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer();
  try {
    const store = new AccountStore({ configDir: dir });
    const oauth = new OAuthManager({
      store,
      authBaseUrl: mock.authBaseUrl,
      graphBaseUrl: mock.graphBaseUrl,
      env: { OUTLOOK_CLIENT_ID: '11111111-2222-3333-4444-555555555555' },
    });

    const started = await oauth.startPkceLogin({
      alias: 'work',
      tenantId: 'common',
      loginHint: 'alex@contoso.com',
    });

    const authUrl = new URL(started.authorizationUrl);
    assert.equal(authUrl.pathname, '/common/oauth2/v2.0/authorize');
    assert.equal(authUrl.searchParams.get('prompt'), 'select_account');
    assert.equal(authUrl.searchParams.get('code_challenge_method'), 'S256');
    assert.ok(authUrl.searchParams.get('code_challenge'));
    assert.equal(authUrl.searchParams.get('state'), started.state);
    assert.equal(authUrl.searchParams.get('login_hint'), 'alex@contoso.com');
    assert.match(started.redirectUri, /^http:\/\/localhost:\d+\/callback$/);

    // Simulate browser redirect hitting the loopback callback server
    const callbackUrl = new URL(started.redirectUri);
    callbackUrl.hostname = '127.0.0.1';
    callbackUrl.searchParams.set('code', 'code-work-123');
    callbackUrl.searchParams.set('state', started.state);

    const [cbRes, account] = await Promise.all([
      fetch(callbackUrl.toString()),
      oauth.completePkceLogin({ sessionId: started.sessionId, waitTimeoutMs: 5000 }),
    ]);

    assert.equal(cbRes.status, 200);
    assert.equal(account.alias, 'work');
    assert.equal(account.email, 'alex@contoso.com');
    assert.equal(account.displayName, 'Alex Work');
    assert.equal(account.tokenStatus, 'valid');

    // Verify PKCE code_verifier was sent to token endpoint
    const tokenReq = mock.state.authRequests.find((r) => r.endpoint === 'token');
    assert.equal(tokenReq.params.grant_type, 'authorization_code');
    assert.equal(tokenReq.params.code, 'code-work-123');
    assert.ok(tokenReq.params.code_verifier.length >= 43);
  } finally {
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('PKCE flow rejects mismatched CSRF state in callbackUrl', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer();
  try {
    const store = new AccountStore({ configDir: dir });
    const oauth = new OAuthManager({
      store,
      authBaseUrl: mock.authBaseUrl,
      graphBaseUrl: mock.graphBaseUrl,
      env: { OUTLOOK_CLIENT_ID: '11111111-2222-3333-4444-555555555555' },
    });

    const started = await oauth.startPkceLogin({ alias: 'personal' });
    await assert.rejects(
      () =>
        oauth.completePkceLogin({
          sessionId: started.sessionId,
          callbackUrl: `${started.redirectUri}?code=abc&state=wrong-state`,
        }),
      /state mismatch/i
    );
    oauth.closeAllSessions();
  } finally {
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('Device Code flow handles authorization_pending, slow_down, and completes authentication', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer({ deviceCodeSlowDownOnSecondPoll: true });
  try {
    const store = new AccountStore({ configDir: dir });
    const oauth = new OAuthManager({
      store,
      authBaseUrl: mock.authBaseUrl,
      graphBaseUrl: mock.graphBaseUrl,
      env: { OUTLOOK_CLIENT_ID: '11111111-2222-3333-4444-555555555555' },
    });

    const started = await oauth.startDeviceCodeLogin({ alias: 'personal', readonly: true });
    assert.equal(started.userCode, 'ABCD-1234');
    assert.equal(started.verificationUri, 'https://microsoft.com/devicelogin');

    const pendingEvents = [];
    const result = await oauth.pollDeviceCodeLogin({
      sessionId: started.sessionId,
      wait: true,
      maxWaitMs: 5000,
      pollIntervalMsOverride: 10,
      onPending: (ev) => pendingEvents.push(ev.error),
    });

    assert.deepEqual(pendingEvents, ['authorization_pending', 'slow_down']);
    assert.equal(result.status, 'authenticated');
    assert.equal(result.account.alias, 'personal');
    assert.equal(result.account.email, 'alex.personal@outlook.com');
  } finally {
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('Concurrent token refreshes for the same account deduplicate into a single OAuth request', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer();
  try {
    const store = new AccountStore({ configDir: dir });
    store.saveAccount('work', {
      clientId: '11111111-2222-3333-4444-555555555555',
      tenantId: 'common',
      email: 'alex@contoso.com',
      accessToken: 'expired-token',
      refreshToken: 'ref-tok-work',
      expiresAt: Date.now() - 10_000,
    });

    const oauth = new OAuthManager({
      store,
      authBaseUrl: mock.authBaseUrl,
      graphBaseUrl: mock.graphBaseUrl,
    });

    const tokens = await Promise.all([
      oauth.getValidAccessToken('work'),
      oauth.getValidAccessToken('work'),
      oauth.getValidAccessToken('work'),
      oauth.getValidAccessToken('work'),
    ]);

    assert.deepEqual(tokens, ['tok-work', 'tok-work', 'tok-work', 'tok-work']);
    assert.equal(mock.state.refreshCallsByToken.get('ref-tok-work'), 1);

    // Rotated refresh token was persisted
    assert.equal(store.getAccount('work').refreshToken, 'ref-tok-work-rotated');
  } finally {
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
