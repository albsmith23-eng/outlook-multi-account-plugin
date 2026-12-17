import os from 'node:os';
import path from 'node:path';

export const PLUGIN_NAME = 'outlook-multi-account';
export const PLUGIN_VERSION = '1.0.0';

export const DEFAULT_TENANT_ID = 'common';
export const DEFAULT_AUTH_BASE_URL = 'https://login.microsoftonline.com';
export const DEFAULT_GRAPH_BASE_URL = 'https://graph.microsoft.com/v1.0';

export const DEFAULT_SCOPES = Object.freeze([
  'offline_access',
  'openid',
  'profile',
  'email',
  'User.Read',
  'Mail.Read',
  'Mail.ReadWrite',
  'Mail.Send',
  'Calendars.Read',
  'Calendars.ReadWrite',
  'Contacts.Read',
]);

export const READONLY_SCOPES = Object.freeze([
  'offline_access',
  'openid',
  'profile',
  'email',
  'User.Read',
  'Mail.Read',
  'Calendars.Read',
  'Contacts.Read',
]);

export const TOKEN_REFRESH_BUFFER_MS = 5 * 60 * 1000;
export const DEFAULT_FANOUT_CONCURRENCY = 5;
export const RESERVED_ALIASES = new Set(['all', 'default', 'none']);

export const WELL_KNOWN_FOLDERS = new Set([
  'inbox',
  'drafts',
  'sentitems',
  'deleteditems',
  'archive',
  'junkemail',
  'outbox',
  'clutter',
  'scheduled',
]);

/**
 * Normalizes an environment variable, treating empty strings and unexpanded
 * template placeholders like "${OUTLOOK_CLIENT_ID}" as unset.
 */
export function cleanEnv(value) {
  if (typeof value !== 'string') return undefined;
  const trimmed = value.trim();
  if (!trimmed) return undefined;
  if (/^\$\{[A-Z0-9_]+\}$/.test(trimmed)) return undefined;
  return trimmed;
}

export function getDefaultConfigDir(env = process.env) {
  const explicit = cleanEnv(env.OUTLOOK_CONFIG_DIR);
  if (explicit) return path.resolve(explicit);

  if (process.platform === 'win32') {
    const appData = cleanEnv(env.APPDATA) || path.join(os.homedir(), 'AppData', 'Roaming');
    return path.join(appData, PLUGIN_NAME);
  }

  const xdg = cleanEnv(env.XDG_CONFIG_HOME) || path.join(os.homedir(), '.config');
  return path.join(xdg, PLUGIN_NAME);
}

export function getAuthBaseUrl(env = process.env) {
  return (cleanEnv(env.OUTLOOK_AUTH_BASE_URL) || DEFAULT_AUTH_BASE_URL).replace(/\/+$/, '');
}

export function getGraphBaseUrl(env = process.env) {
  return (cleanEnv(env.OUTLOOK_GRAPH_BASE_URL) || DEFAULT_GRAPH_BASE_URL).replace(/\/+$/, '');
}

export function parseScopes(scopesInput) {
  if (!scopesInput) return [...DEFAULT_SCOPES];
  if (Array.isArray(scopesInput)) {
    const list = scopesInput.map((s) => String(s).trim()).filter(Boolean);
    return list.length ? [...new Set(list)] : [...DEFAULT_SCOPES];
  }
  const list = String(scopesInput)
    .split(/[\s,]+/)
    .map((s) => s.trim())
    .filter(Boolean);
  return list.length ? [...new Set(list)] : [...DEFAULT_SCOPES];
}
