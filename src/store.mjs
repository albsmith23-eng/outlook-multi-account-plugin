import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import {
  cleanEnv,
  DEFAULT_TENANT_ID,
  getDefaultConfigDir,
  TOKEN_REFRESH_BUFFER_MS,
} from './constants.mjs';
import { atomicWriteFile, ensurePrivateDir, validateAlias } from './utils.mjs';

const ENCRYPTION_VERSION = 1;
const ENCRYPTION_ALGORITHM = 'aes-256-gcm';

function encryptJson(payload, secretKey) {
  const salt = crypto.randomBytes(16);
  const iv = crypto.randomBytes(12);
  const key = crypto.scryptSync(secretKey, salt, 32);
  const cipher = crypto.createCipheriv(ENCRYPTION_ALGORITHM, key, iv);
  const plaintext = Buffer.from(JSON.stringify(payload), 'utf8');
  const encrypted = Buffer.concat([cipher.update(plaintext), cipher.final()]);
  const tag = cipher.getAuthTag();

  return JSON.stringify(
    {
      v: ENCRYPTION_VERSION,
      alg: ENCRYPTION_ALGORITHM,
      salt: salt.toString('base64'),
      iv: iv.toString('base64'),
      tag: tag.toString('base64'),
      data: encrypted.toString('base64'),
    },
    null,
    2
  );
}

function decryptJson(rawContent, secretKey) {
  const envelope = JSON.parse(rawContent);
  if (envelope?.alg !== ENCRYPTION_ALGORITHM || !envelope.salt || !envelope.iv || !envelope.tag || !envelope.data) {
    throw new Error('Encrypted account store has an invalid envelope format.');
  }
  const salt = Buffer.from(envelope.salt, 'base64');
  const iv = Buffer.from(envelope.iv, 'base64');
  const tag = Buffer.from(envelope.tag, 'base64');
  const data = Buffer.from(envelope.data, 'base64');
  const key = crypto.scryptSync(secretKey, salt, 32);

  try {
    const decipher = crypto.createDecipheriv(ENCRYPTION_ALGORITHM, key, iv);
    decipher.setAuthTag(tag);
    const decrypted = Buffer.concat([decipher.update(data), decipher.final()]);
    return JSON.parse(decrypted.toString('utf8'));
  } catch {
    throw new Error(
      'Failed to decrypt account store. Verify that OUTLOOK_ENCRYPTION_KEY matches the key used to encrypt it.'
    );
  }
}

export class AccountStore {
  constructor(options = {}) {
    this.configDir = options.configDir
      ? path.resolve(options.configDir)
      : getDefaultConfigDir(options.env || process.env);
    this.encryptionKey =
      options.encryptionKey !== undefined
        ? cleanEnv(options.encryptionKey)
        : cleanEnv((options.env || process.env).OUTLOOK_ENCRYPTION_KEY);
    this.configPath = path.join(this.configDir, 'config.json');
    this.accountsPath = path.join(
      this.configDir,
      this.encryptionKey ? 'accounts.enc.json' : 'accounts.json'
    );
  }

  _readConfigRaw() {
    if (!fs.existsSync(this.configPath)) {
      return {
        defaultAccount: null,
        clientId: null,
        tenantId: DEFAULT_TENANT_ID,
        scopes: null,
        redirectPort: null,
      };
    }
    const parsed = JSON.parse(fs.readFileSync(this.configPath, 'utf8'));
    return {
      defaultAccount: parsed.defaultAccount ?? null,
      clientId: parsed.clientId ?? null,
      tenantId: parsed.tenantId ?? DEFAULT_TENANT_ID,
      scopes: parsed.scopes ?? null,
      redirectPort: parsed.redirectPort ?? null,
    };
  }

  _writeConfigRaw(config) {
    ensurePrivateDir(this.configDir);
    atomicWriteFile(this.configPath, `${JSON.stringify(config, null, 2)}\n`, 0o600);
  }

  _readAccountsRaw() {
    if (!fs.existsSync(this.accountsPath)) {
      return { version: 1, accounts: {} };
    }
    const raw = fs.readFileSync(this.accountsPath, 'utf8');
    const parsed = this.encryptionKey ? decryptJson(raw, this.encryptionKey) : JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object' || typeof parsed.accounts !== 'object') {
      return { version: 1, accounts: {} };
    }
    return parsed;
  }

  _writeAccountsRaw(data) {
    ensurePrivateDir(this.configDir);
    const serialized = this.encryptionKey
      ? `${encryptJson(data, this.encryptionKey)}\n`
      : `${JSON.stringify(data, null, 2)}\n`;
    atomicWriteFile(this.accountsPath, serialized, 0o600);
  }

  getConfig() {
    return this._readConfigRaw();
  }

  updateConfig(patch) {
    const current = this._readConfigRaw();
    const next = { ...current };
    if (patch.clientId !== undefined) next.clientId = patch.clientId || null;
    if (patch.tenantId !== undefined) next.tenantId = patch.tenantId || DEFAULT_TENANT_ID;
    if (patch.scopes !== undefined) next.scopes = patch.scopes || null;
    if (patch.redirectPort !== undefined) {
      next.redirectPort =
        patch.redirectPort === null || patch.redirectPort === ''
          ? null
          : Number(patch.redirectPort);
    }
    if (patch.defaultAccount !== undefined) {
      next.defaultAccount = patch.defaultAccount ? validateAlias(patch.defaultAccount) : null;
    }
    this._writeConfigRaw(next);
    return next;
  }

  sanitizeAccount(alias, record, defaultAccount) {
    const now = Date.now();
    const expiresAt = record.expiresAt || 0;
    let tokenStatus = 'missing';
    if (record.accessToken) {
      if (expiresAt > now + TOKEN_REFRESH_BUFFER_MS) {
        tokenStatus = 'valid';
      } else if (expiresAt > now) {
        tokenStatus = 'expiring_soon';
      } else if (record.refreshToken) {
        tokenStatus = 'expired_refreshable';
      } else {
        tokenStatus = 'expired';
      }
    } else if (record.refreshToken) {
      tokenStatus = 'refreshable';
    }

    return {
      alias,
      email: record.email || record.userPrincipalName || null,
      displayName: record.displayName || null,
      userId: record.userId || null,
      tenantId: record.tenantId || DEFAULT_TENANT_ID,
      clientId: record.clientId || null,
      scopes: record.scopes || [],
      isDefault: defaultAccount === alias,
      tokenStatus,
      expiresAt: expiresAt ? new Date(expiresAt).toISOString() : null,
      hasRefreshToken: Boolean(record.refreshToken),
      encryptedAtRest: Boolean(this.encryptionKey),
      createdAt: record.createdAt || null,
      updatedAt: record.updatedAt || null,
    };
  }

  listAccounts() {
    const config = this._readConfigRaw();
    const { accounts } = this._readAccountsRaw();
    return Object.keys(accounts)
      .sort()
      .map((alias) => this.sanitizeAccount(alias, accounts[alias], config.defaultAccount));
  }

  getAccount(aliasOrEmail) {
    if (!aliasOrEmail) return null;
    const needle = String(aliasOrEmail).trim().toLowerCase();
    const { accounts } = this._readAccountsRaw();

    if (accounts[needle]) {
      return { alias: needle, ...accounts[needle] };
    }

    for (const [alias, rec] of Object.entries(accounts)) {
      const email = (rec.email || '').toLowerCase();
      const upn = (rec.userPrincipalName || '').toLowerCase();
      if (needle === email || needle === upn) {
        return { alias, ...rec };
      }
    }
    return null;
  }

  saveAccount(alias, record) {
    const normalized = validateAlias(alias);
    const data = this._readAccountsRaw();
    const nowIso = new Date().toISOString();
    const existing = data.accounts[normalized];

    data.accounts[normalized] = {
      ...existing,
      ...record,
      alias: normalized,
      refreshToken: record.refreshToken || existing?.refreshToken || null,
      createdAt: existing?.createdAt || nowIso,
      updatedAt: nowIso,
    };
    this._writeAccountsRaw(data);

    const config = this._readConfigRaw();
    if (!config.defaultAccount || !data.accounts[config.defaultAccount]) {
      config.defaultAccount = normalized;
      this._writeConfigRaw(config);
    }

    return this.sanitizeAccount(normalized, data.accounts[normalized], config.defaultAccount);
  }

  updateTokens(alias, tokenPatch) {
    const normalized = validateAlias(alias);
    const data = this._readAccountsRaw();
    const existing = data.accounts[normalized];
    if (!existing) {
      throw new Error(`Account "${normalized}" does not exist.`);
    }

    data.accounts[normalized] = {
      ...existing,
      accessToken: tokenPatch.accessToken ?? existing.accessToken,
      refreshToken: tokenPatch.refreshToken || existing.refreshToken,
      idToken: tokenPatch.idToken ?? existing.idToken,
      expiresAt: tokenPatch.expiresAt ?? existing.expiresAt,
      scopes: tokenPatch.scopes?.length ? tokenPatch.scopes : existing.scopes,
      updatedAt: new Date().toISOString(),
    };
    this._writeAccountsRaw(data);
    return { alias: normalized, ...data.accounts[normalized] };
  }

  setDefaultAccount(aliasOrEmail) {
    const found = this.getAccount(aliasOrEmail);
    if (!found) {
      throw new Error(`Account "${aliasOrEmail}" not found.`);
    }
    const config = this._readConfigRaw();
    config.defaultAccount = found.alias;
    this._writeConfigRaw(config);
    return this.sanitizeAccount(found.alias, found, config.defaultAccount);
  }

  removeAccount(aliasOrEmail) {
    const found = this.getAccount(aliasOrEmail);
    if (!found) {
      throw new Error(`Account "${aliasOrEmail}" not found.`);
    }
    const data = this._readAccountsRaw();
    delete data.accounts[found.alias];
    this._writeAccountsRaw(data);

    const config = this._readConfigRaw();
    if (config.defaultAccount === found.alias) {
      const remaining = Object.keys(data.accounts).sort();
      config.defaultAccount = remaining.length ? remaining[0] : null;
      this._writeConfigRaw(config);
    }

    return {
      removed: found.alias,
      email: found.email || null,
      defaultAccount: config.defaultAccount,
    };
  }

  /**
   * Resolves an account selector ("all", single alias/email, comma-separated list,
   * array of aliases, or omitted default) into concrete account records.
   */
  resolveTargets(accountSpec, { allowMultiple = true } = {}) {
    const config = this._readConfigRaw();
    const { accounts } = this._readAccountsRaw();
    const allAliases = Object.keys(accounts).sort();

    if (allAliases.length === 0) {
      throw new Error(
        'No Outlook/Microsoft 365 accounts are connected yet. Authenticate an account first using Device Code or PKCE login.'
      );
    }

    if (accountSpec === undefined || accountSpec === null || accountSpec === '') {
      if (config.defaultAccount && accounts[config.defaultAccount]) {
        return [{ alias: config.defaultAccount, ...accounts[config.defaultAccount] }];
      }
      if (allAliases.length === 1) {
        const only = allAliases[0];
        return [{ alias: only, ...accounts[only] }];
      }
      throw new Error(
        `Multiple accounts are configured (${allAliases.join(', ')}) and no default is set. Specify an account alias${
          allowMultiple ? ' or "all"' : ''
        }.`
      );
    }

    if (typeof accountSpec === 'string' && accountSpec.trim().toLowerCase() === 'all') {
      if (!allowMultiple) {
        throw new Error(
          `This write operation requires a single explicit account alias, not "all". Configured accounts: ${allAliases.join(', ')}.`
        );
      }
      return allAliases.map((alias) => ({ alias, ...accounts[alias] }));
    }

    const rawList = Array.isArray(accountSpec)
      ? accountSpec
      : String(accountSpec)
          .split(',')
          .map((s) => s.trim())
          .filter(Boolean);

    if (rawList.length === 0) {
      return this.resolveTargets(undefined, { allowMultiple });
    }

    if (rawList.some((s) => String(s).trim().toLowerCase() === 'all')) {
      return this.resolveTargets('all', { allowMultiple });
    }

    const resolved = [];
    const seen = new Set();
    for (const spec of rawList) {
      const found = this.getAccount(spec);
      if (!found) {
        throw new Error(
          `Unknown account "${spec}". Configured accounts: ${allAliases.join(', ')}.`
        );
      }
      if (!seen.has(found.alias)) {
        seen.add(found.alias);
        resolved.push(found);
      }
    }

    if (!allowMultiple && resolved.length > 1) {
      throw new Error(
        `This write operation requires a single explicit account alias, received: ${resolved.map((a) => a.alias).join(', ')}.`
      );
    }

    return resolved;
  }
}
