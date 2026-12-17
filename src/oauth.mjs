import http from 'node:http';
import {
  cleanEnv,
  DEFAULT_SCOPES,
  DEFAULT_TENANT_ID,
  getAuthBaseUrl,
  getGraphBaseUrl,
  parseScopes,
  READONLY_SCOPES,
  TOKEN_REFRESH_BUFFER_MS,
} from './constants.mjs';
import {
  debugLog,
  decodeJwtPayload,
  generateCodeChallenge,
  generateCodeVerifier,
  generateSessionId,
  generateState,
  sleep,
  validateAlias,
} from './utils.mjs';

const CALLBACK_SUCCESS_HTML = `<!doctype html>
<html lang="en">
<head><meta charset="utf-8"><title>Outlook Connected</title>
<style>body{font-family:system-ui,-apple-system,sans-serif;max-width:520px;margin:64px auto;padding:0 20px;color:#111}
.card{border:1px solid #e5e7eb;border-radius:12px;padding:24px;box-shadow:0 4px 16px rgba(0,0,0,.06)}
h1{font-size:20px;margin:0 0 8px;color:#0f766e}p{color:#374151;line-height:1.5}</style></head>
<body><div class="card"><h1>Microsoft Account Connected</h1>
<p>Authentication succeeded. You can close this browser tab and return to Antigravity or your terminal.</p></div></body></html>`;

function renderCallbackErrorHtml(message) {
  const escaped = String(message)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
  return `<!doctype html>
<html lang="en">
<head><meta charset="utf-8"><title>Authentication Error</title>
<style>body{font-family:system-ui,-apple-system,sans-serif;max-width:520px;margin:64px auto;padding:0 20px;color:#111}
.card{border:1px solid #fecaca;border-radius:12px;padding:24px;background:#fef2f2}
h1{font-size:20px;margin:0 0 8px;color:#b91c1c}p{color:#374151;line-height:1.5}</style></head>
<body><div class="card"><h1>Authentication Failed</h1><p>${escaped}</p></div></body></html>`;
}

export class OAuthManager {
  constructor(options = {}) {
    this.store = options.store;
    this.env = options.env || process.env;
    this.authBaseUrl = (options.authBaseUrl || getAuthBaseUrl(this.env)).replace(/\/+$/, '');
    this.graphBaseUrl = (options.graphBaseUrl || getGraphBaseUrl(this.env)).replace(/\/+$/, '');
    this.fetchImpl = options.fetchImpl || globalThis.fetch;

    this.refreshLocks = new Map();
    this.deviceSessions = new Map();
    this.pkceSessions = new Map();
  }

  resolveClientConfig(overrides = {}, accountRecord = null) {
    const storeConfig = this.store.getConfig();
    const clientId =
      cleanEnv(overrides.clientId) ||
      cleanEnv(accountRecord?.clientId) ||
      cleanEnv(storeConfig.clientId) ||
      cleanEnv(this.env.OUTLOOK_CLIENT_ID);

    if (!clientId) {
      throw new Error(
        'Missing Microsoft Entra ID Application (Client) ID. Set OUTLOOK_CLIENT_ID, pass clientId, or run outlook_configure / `outlook-multi config set --client-id <uuid>`.'
      );
    }

    const tenantId =
      cleanEnv(overrides.tenantId) ||
      cleanEnv(accountRecord?.tenantId) ||
      cleanEnv(storeConfig.tenantId) ||
      cleanEnv(this.env.OUTLOOK_TENANT_ID) ||
      DEFAULT_TENANT_ID;

    let scopes;
    if (overrides.scopes) {
      scopes = parseScopes(overrides.scopes);
    } else if (overrides.readonly) {
      scopes = [...READONLY_SCOPES];
    } else if (accountRecord?.scopes?.length) {
      scopes = parseScopes(accountRecord.scopes);
    } else if (storeConfig.scopes) {
      scopes = parseScopes(storeConfig.scopes);
    } else if (cleanEnv(this.env.OUTLOOK_SCOPES)) {
      scopes = parseScopes(cleanEnv(this.env.OUTLOOK_SCOPES));
    } else {
      scopes = [...DEFAULT_SCOPES];
    }

    // Ensure offline_access is present so refresh tokens are issued.
    if (!scopes.includes('offline_access')) {
      scopes.unshift('offline_access');
    }

    const redirectPort =
      overrides.port !== undefined && overrides.port !== null
        ? Number(overrides.port)
        : storeConfig.redirectPort !== null && storeConfig.redirectPort !== undefined
          ? Number(storeConfig.redirectPort)
          : cleanEnv(this.env.OUTLOOK_REDIRECT_PORT)
            ? Number(cleanEnv(this.env.OUTLOOK_REDIRECT_PORT))
            : 0;

    return { clientId, tenantId, scopes, redirectPort };
  }

  buildAuthorizationUrl({
    clientId,
    tenantId = DEFAULT_TENANT_ID,
    redirectUri,
    scopes = DEFAULT_SCOPES,
    codeChallenge,
    state,
    prompt = 'select_account',
    loginHint,
  }) {
    const url = new URL(`${this.authBaseUrl}/${encodeURIComponent(tenantId)}/oauth2/v2.0/authorize`);
    url.searchParams.set('client_id', clientId);
    url.searchParams.set('response_type', 'code');
    url.searchParams.set('redirect_uri', redirectUri);
    url.searchParams.set('response_mode', 'query');
    url.searchParams.set('scope', parseScopes(scopes).join(' '));
    url.searchParams.set('code_challenge', codeChallenge);
    url.searchParams.set('code_challenge_method', 'S256');
    url.searchParams.set('state', state);
    if (prompt) {
      url.searchParams.set('prompt', prompt);
    }
    if (loginHint) {
      url.searchParams.set('login_hint', loginHint);
    }
    return url.toString();
  }

  async _postForm(url, params) {
    const body = new URLSearchParams(params);
    const res = await this.fetchImpl(url, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        Accept: 'application/json',
      },
      body: body.toString(),
    });
    const text = await res.text();
    let json = {};
    if (text) {
      try {
        json = JSON.parse(text);
      } catch {
        json = { raw: text };
      }
    }
    return { status: res.status, ok: res.ok, json };
  }

  async _fetchProfileMetadata(accessToken, idToken) {
    const claims = decodeJwtPayload(idToken) || {};
    let profile = {
      email: claims.email || claims.preferred_username || claims.upn || null,
      userPrincipalName: claims.preferred_username || claims.upn || claims.email || null,
      displayName: claims.name || null,
      userId: claims.oid || claims.sub || null,
    };

    try {
      const res = await this.fetchImpl(
        `${this.graphBaseUrl}/me?$select=id,displayName,mail,userPrincipalName`,
        {
          headers: {
            Authorization: `Bearer ${accessToken}`,
            Accept: 'application/json',
          },
        }
      );
      if (res.ok) {
        const me = await res.json();
        profile = {
          email: me.mail || me.userPrincipalName || profile.email,
          userPrincipalName: me.userPrincipalName || me.mail || profile.userPrincipalName,
          displayName: me.displayName || profile.displayName,
          userId: me.id || profile.userId,
        };
      }
    } catch (err) {
      debugLog('Best-effort /me lookup failed:', err.message);
    }

    return profile;
  }

  async _persistTokenResponse({ alias, clientId, tenantId, scopes, tokenData }) {
    const expiresInSec = Number(tokenData.expires_in) || 3600;
    const expiresAt = Date.now() + expiresInSec * 1000;
    const grantedScopes = tokenData.scope ? parseScopes(tokenData.scope) : parseScopes(scopes);
    const profile = await this._fetchProfileMetadata(tokenData.access_token, tokenData.id_token);

    return this.store.saveAccount(alias, {
      clientId,
      tenantId,
      scopes: grantedScopes,
      accessToken: tokenData.access_token,
      refreshToken: tokenData.refresh_token || null,
      idToken: tokenData.id_token || null,
      expiresAt,
      email: profile.email,
      userPrincipalName: profile.userPrincipalName,
      displayName: profile.displayName,
      userId: profile.userId,
    });
  }

  // ---------------------------------------------------------------------------
  // Flow 1: OAuth 2.0 Authorization Code + PKCE (S256) with prompt=select_account
  // ---------------------------------------------------------------------------

  async startPkceLogin(options = {}) {
    const alias = validateAlias(options.alias);
    const { clientId, tenantId, scopes, redirectPort } = this.resolveClientConfig(options);
    const codeVerifier = generateCodeVerifier();
    const codeChallenge = generateCodeChallenge(codeVerifier);
    const state = generateState();
    const sessionId = generateSessionId();
    const bindHost = options.host || '127.0.0.1';
    const redirectHost = options.redirectHost || 'localhost';
    const timeoutMs = options.timeoutMs || 5 * 60 * 1000;

    let resolveCallback;
    let rejectCallback;
    const callbackPromise = new Promise((resolve, reject) => {
      resolveCallback = resolve;
      rejectCallback = reject;
    });
    // Prevent unhandled rejection warnings if caller abandons session or passes manual code.
    callbackPromise.catch(() => {});

    let settled = false;
    const server = http.createServer((req, res) => {
      try {
        const reqUrl = new URL(req.url || '/', `http://${redirectHost}`);
        if (reqUrl.pathname !== '/callback') {
          res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
          res.end('Not Found');
          return;
        }

        const error = reqUrl.searchParams.get('error');
        const errorDescription = reqUrl.searchParams.get('error_description');
        const code = reqUrl.searchParams.get('code');
        const returnedState = reqUrl.searchParams.get('state');

        if (error) {
          const msg = `${error}${errorDescription ? `: ${errorDescription}` : ''}`;
          res.writeHead(400, { 'Content-Type': 'text/html; charset=utf-8' });
          res.end(renderCallbackErrorHtml(msg));
          if (!settled) {
            settled = true;
            rejectCallback(new Error(`OAuth authorization failed: ${msg}`));
          }
          server.close();
          return;
        }

        if (!code) {
          const msg = 'Missing authorization code in callback query.';
          res.writeHead(400, { 'Content-Type': 'text/html; charset=utf-8' });
          res.end(renderCallbackErrorHtml(msg));
          if (!settled) {
            settled = true;
            rejectCallback(new Error(msg));
          }
          server.close();
          return;
        }

        if (returnedState !== state) {
          const msg = 'OAuth state mismatch (possible CSRF attempt).';
          res.writeHead(400, { 'Content-Type': 'text/html; charset=utf-8' });
          res.end(renderCallbackErrorHtml(msg));
          if (!settled) {
            settled = true;
            rejectCallback(new Error(msg));
          }
          server.close();
          return;
        }

        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end(CALLBACK_SUCCESS_HTML);
        if (!settled) {
          settled = true;
          resolveCallback({ code, state: returnedState });
        }
        server.close();
      } catch (err) {
        res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('Internal callback error');
        if (!settled) {
          settled = true;
          rejectCallback(err);
        }
        server.close();
      }
    });

    await new Promise((resolve, reject) => {
      server.once('error', reject);
      server.listen(redirectPort, bindHost, () => {
        server.off('error', reject);
        resolve();
      });
    });

    const address = server.address();
    const actualPort = typeof address === 'object' && address ? address.port : redirectPort;
    const redirectUri = `http://${redirectHost}:${actualPort}/callback`;

    const authorizationUrl = this.buildAuthorizationUrl({
      clientId,
      tenantId,
      redirectUri,
      scopes,
      codeChallenge,
      state,
      prompt: options.prompt ?? 'select_account',
      loginHint: options.loginHint,
    });

    const expiresAt = Date.now() + timeoutMs;
    const expiryTimer = setTimeout(() => {
      if (!settled) {
        settled = true;
        rejectCallback(new Error('PKCE login session timed out waiting for browser callback.'));
      }
      this._cleanupPkceSession(sessionId);
    }, timeoutMs);
    expiryTimer.unref?.();

    const session = {
      sessionId,
      alias,
      clientId,
      tenantId,
      scopes,
      redirectUri,
      codeVerifier,
      codeChallenge,
      state,
      authorizationUrl,
      expiresAt,
      server,
      expiryTimer,
      callbackPromise,
    };

    this.pkceSessions.set(sessionId, session);

    return {
      sessionId,
      alias,
      tenantId,
      redirectUri,
      authorizationUrl,
      state,
      codeChallengeMethod: 'S256',
      prompt: options.prompt ?? 'select_account',
      expiresAt: new Date(expiresAt).toISOString(),
    };
  }

  _cleanupPkceSession(sessionId) {
    const session = this.pkceSessions.get(sessionId);
    if (!session) return;
    clearTimeout(session.expiryTimer);
    try {
      session.server.close();
    } catch {
      // Already closed.
    }
    this.pkceSessions.delete(sessionId);
  }

  async completePkceLogin({ sessionId, callbackUrl, code, state, waitTimeoutMs = 120_000 } = {}) {
    const session = this.pkceSessions.get(sessionId);
    if (!session) {
      throw new Error(`PKCE session "${sessionId}" not found or expired. Start a new PKCE login.`);
    }

    let authCode = code;
    let returnedState = state;

    try {
      if (callbackUrl) {
        const parsed = new URL(callbackUrl);
        const err = parsed.searchParams.get('error');
        if (err) {
          const desc = parsed.searchParams.get('error_description');
          throw new Error(`OAuth authorization failed: ${err}${desc ? `: ${desc}` : ''}`);
        }
        authCode = parsed.searchParams.get('code');
        returnedState = parsed.searchParams.get('state');
        if (!authCode) {
          throw new Error('The provided callbackUrl does not contain a "code" query parameter.');
        }
        if (returnedState !== session.state) {
          throw new Error('OAuth state mismatch in callbackUrl.');
        }
      } else if (authCode) {
        if (returnedState !== undefined && returnedState !== session.state) {
          throw new Error('OAuth state mismatch.');
        }
      } else {
        const result = await Promise.race([
          session.callbackPromise,
          sleep(waitTimeoutMs).then(() => {
            throw new Error(
              `Timed out after ${Math.round(waitTimeoutMs / 1000)}s waiting for browser callback. Complete sign-in at the authorization URL and call complete again (or pass callbackUrl).`
            );
          }),
        ]);
        authCode = result.code;
      }

      const tokenUrl = `${this.authBaseUrl}/${encodeURIComponent(session.tenantId)}/oauth2/v2.0/token`;
      const { ok, status, json } = await this._postForm(tokenUrl, {
        client_id: session.clientId,
        grant_type: 'authorization_code',
        code: authCode,
        redirect_uri: session.redirectUri,
        code_verifier: session.codeVerifier,
        scope: session.scopes.join(' '),
      });

      if (!ok || !json.access_token) {
        const detail = json.error_description || json.error || `HTTP ${status}`;
        throw new Error(`Failed to exchange PKCE authorization code for token: ${detail}`);
      }

      const account = await this._persistTokenResponse({
        alias: session.alias,
        clientId: session.clientId,
        tenantId: session.tenantId,
        scopes: session.scopes,
        tokenData: json,
      });

      this._cleanupPkceSession(sessionId);
      return account;
    } catch (err) {
      // Keep session alive only if it was a wait timeout so user can retry polling/completing.
      if (!/Timed out after/.test(err.message)) {
        this._cleanupPkceSession(sessionId);
      }
      throw err;
    }
  }

  // ---------------------------------------------------------------------------
  // Flow 2: OAuth 2.0 Device Authorization Grant (RFC 8628)
  // ---------------------------------------------------------------------------

  async startDeviceCodeLogin(options = {}) {
    const alias = validateAlias(options.alias);
    const { clientId, tenantId, scopes } = this.resolveClientConfig(options);

    const deviceCodeUrl = `${this.authBaseUrl}/${encodeURIComponent(tenantId)}/oauth2/v2.0/devicecode`;
    const { ok, status, json } = await this._postForm(deviceCodeUrl, {
      client_id: clientId,
      scope: scopes.join(' '),
    });

    if (!ok || !json.device_code || !json.user_code) {
      const detail = json.error_description || json.error || `HTTP ${status}`;
      throw new Error(`Failed to start Device Code flow: ${detail}`);
    }

    const sessionId = generateSessionId();
    const expiresIn = Number(json.expires_in) || 900;
    const interval = Math.max(1, Number(json.interval) || 5);
    const expiresAt = Date.now() + expiresIn * 1000;

    const session = {
      sessionId,
      alias,
      clientId,
      tenantId,
      scopes,
      deviceCode: json.device_code,
      userCode: json.user_code,
      verificationUri: json.verification_uri || json.verification_url,
      verificationUriComplete: json.verification_uri_complete || null,
      message: json.message || null,
      interval,
      expiresAt,
    };

    this.deviceSessions.set(sessionId, session);

    return {
      sessionId,
      alias,
      tenantId,
      userCode: session.userCode,
      verificationUri: session.verificationUri,
      verificationUriComplete: session.verificationUriComplete,
      message:
        session.message ||
        `Open ${session.verificationUri} and enter code ${session.userCode} to sign in.`,
      expiresIn,
      interval,
      expiresAt: new Date(expiresAt).toISOString(),
    };
  }

  async pollDeviceCodeLogin({
    sessionId,
    wait = true,
    maxWaitMs = 120_000,
    pollIntervalMsOverride,
    onPending,
    signal,
  } = {}) {
    const session = this.deviceSessions.get(sessionId);
    if (!session) {
      throw new Error(`Device code session "${sessionId}" not found or expired.`);
    }

    const tokenUrl = `${this.authBaseUrl}/${encodeURIComponent(session.tenantId)}/oauth2/v2.0/token`;
    const deadline = Math.min(session.expiresAt, Date.now() + maxWaitMs);
    let intervalMs =
      pollIntervalMsOverride !== undefined ? pollIntervalMsOverride : session.interval * 1000;

    while (true) {
      if (Date.now() >= session.expiresAt) {
        this.deviceSessions.delete(sessionId);
        throw new Error('Device code expired before sign-in completed. Start a new login.');
      }

      const { ok, status, json } = await this._postForm(tokenUrl, {
        client_id: session.clientId,
        grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
        device_code: session.deviceCode,
      });

      if (ok && json.access_token) {
        this.deviceSessions.delete(sessionId);
        const account = await this._persistTokenResponse({
          alias: session.alias,
          clientId: session.clientId,
          tenantId: session.tenantId,
          scopes: session.scopes,
          tokenData: json,
        });
        return { status: 'authenticated', account };
      }

      const errCode = json.error;
      if (errCode === 'authorization_pending' || errCode === 'slow_down') {
        if (errCode === 'slow_down') {
          intervalMs += pollIntervalMsOverride !== undefined ? pollIntervalMsOverride : 5000;
          session.interval = Math.ceil(intervalMs / 1000);
        }
        onPending?.({ status: 'pending', error: errCode, nextIntervalMs: intervalMs });

        if (!wait || Date.now() + intervalMs > deadline) {
          return {
            status: 'pending',
            sessionId,
            alias: session.alias,
            userCode: session.userCode,
            verificationUri: session.verificationUri,
            message:
              'User has not finished signing in yet. Complete sign-in in the browser and poll again.',
          };
        }
        await sleep(intervalMs, signal);
        continue;
      }

      this.deviceSessions.delete(sessionId);
      const detail = json.error_description || errCode || `HTTP ${status}`;
      throw new Error(`Device code authentication failed: ${detail}`);
    }
  }

  // ---------------------------------------------------------------------------
  // Automatic Token Refresh (with concurrency deduplication lock)
  // ---------------------------------------------------------------------------

  async refreshAccessToken(alias, { force = false } = {}) {
    const normalized = validateAlias(alias);

    if (this.refreshLocks.has(normalized)) {
      return this.refreshLocks.get(normalized);
    }

    const refreshPromise = (async () => {
      const account = this.store.getAccount(normalized);
      if (!account) {
        throw new Error(`Account "${normalized}" not found.`);
      }

      if (
        !force &&
        account.accessToken &&
        account.expiresAt &&
        account.expiresAt > Date.now() + TOKEN_REFRESH_BUFFER_MS
      ) {
        return account;
      }

      if (!account.refreshToken) {
        throw new Error(
          `Account "${normalized}" has no refresh token. Re-authenticate with PKCE or Device Code login.`
        );
      }

      const { clientId, tenantId, scopes } = this.resolveClientConfig({}, account);
      const tokenUrl = `${this.authBaseUrl}/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;

      const { ok, status, json } = await this._postForm(tokenUrl, {
        client_id: clientId,
        grant_type: 'refresh_token',
        refresh_token: account.refreshToken,
        scope: scopes.join(' '),
      });

      if (!ok || !json.access_token) {
        const detail = json.error_description || json.error || `HTTP ${status}`;
        throw new Error(
          `Failed to refresh token for account "${normalized}": ${detail}. Re-authenticate this account.`
        );
      }

      const expiresInSec = Number(json.expires_in) || 3600;
      return this.store.updateTokens(normalized, {
        accessToken: json.access_token,
        refreshToken: json.refresh_token || account.refreshToken,
        idToken: json.id_token || account.idToken,
        expiresAt: Date.now() + expiresInSec * 1000,
        scopes: json.scope ? parseScopes(json.scope) : account.scopes,
      });
    })();

    this.refreshLocks.set(normalized, refreshPromise);
    try {
      return await refreshPromise;
    } finally {
      this.refreshLocks.delete(normalized);
    }
  }

  async getValidAccessToken(alias, { forceRefresh = false } = {}) {
    const account = this.store.getAccount(alias);
    if (!account) {
      throw new Error(`Account "${alias}" not found.`);
    }

    const needsRefresh =
      forceRefresh ||
      !account.accessToken ||
      !account.expiresAt ||
      account.expiresAt <= Date.now() + TOKEN_REFRESH_BUFFER_MS;

    if (!needsRefresh) {
      return account.accessToken;
    }

    const refreshed = await this.refreshAccessToken(account.alias, { force: forceRefresh });
    return refreshed.accessToken;
  }

  closeAllSessions() {
    for (const sessionId of [...this.pkceSessions.keys()]) {
      this._cleanupPkceSession(sessionId);
    }
    this.deviceSessions.clear();
  }
}
