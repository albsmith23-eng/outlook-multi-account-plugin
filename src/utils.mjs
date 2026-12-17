import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { RESERVED_ALIASES } from './constants.mjs';

export function base64UrlEncode(buffer) {
  return Buffer.from(buffer)
    .toString('base64')
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/g, '');
}

export function generateCodeVerifier(byteLength = 64) {
  return base64UrlEncode(crypto.randomBytes(byteLength));
}

export function generateCodeChallenge(codeVerifier) {
  const digest = crypto.createHash('sha256').update(codeVerifier, 'ascii').digest();
  return base64UrlEncode(digest);
}

export function generateState(byteLength = 24) {
  return base64UrlEncode(crypto.randomBytes(byteLength));
}

export function generateSessionId() {
  return crypto.randomUUID();
}

export function validateAlias(alias) {
  if (typeof alias !== 'string' || !alias.trim()) {
    throw new Error('Account alias is required (e.g., "work", "personal", "consulting").');
  }
  const normalized = alias.trim().toLowerCase();
  if (RESERVED_ALIASES.has(normalized)) {
    throw new Error(
      `Account alias "${normalized}" is reserved (e.g., "all" is used for cross-account queries). Choose another name.`
    );
  }
  if (!/^[a-z0-9][a-z0-9._-]{0,63}$/.test(normalized)) {
    throw new Error(
      `Invalid account alias "${alias}". Use 1-64 lowercase letters, digits, dots, underscores, or hyphens starting with a letter or digit.`
    );
  }
  return normalized;
}

export function ensurePrivateDir(dirPath) {
  fs.mkdirSync(dirPath, { recursive: true, mode: 0o700 });
  if (process.platform !== 'win32') {
    try {
      fs.chmodSync(dirPath, 0o700);
    } catch {
      // Ignore chmod errors on filesystems that disallow mode updates.
    }
  }
}

export function atomicWriteFile(filePath, content, mode = 0o600) {
  const dir = path.dirname(filePath);
  ensurePrivateDir(dir);
  const tmpPath = `${filePath}.${process.pid}.${crypto.randomBytes(6).toString('hex')}.tmp`;
  fs.writeFileSync(tmpPath, content, { encoding: 'utf8', mode });
  if (process.platform !== 'win32') {
    try {
      fs.chmodSync(tmpPath, mode);
    } catch {
      // Best-effort chmod.
    }
  }
  fs.renameSync(tmpPath, filePath);
}

export function decodeJwtPayload(jwt) {
  if (typeof jwt !== 'string') return null;
  const parts = jwt.split('.');
  if (parts.length < 2) return null;
  try {
    const padded = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    const json = Buffer.from(padded, 'base64').toString('utf8');
    return JSON.parse(json);
  } catch {
    return null;
  }
}

const NAMED_HTML_ENTITIES = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
  ndash: '–',
  mdash: '—',
  hellip: '…',
  copy: '©',
  reg: '®',
  trade: '™',
};

export function decodeHtmlEntities(text) {
  if (!text) return '';
  return text.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (match, entity) => {
    const lower = entity.toLowerCase();
    if (lower.startsWith('#x')) {
      const cp = Number.parseInt(lower.slice(2), 16);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : match;
    }
    if (lower.startsWith('#')) {
      const cp = Number.parseInt(lower.slice(1), 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : match;
    }
    return NAMED_HTML_ENTITIES[lower] ?? match;
  });
}

export function htmlToText(html) {
  if (typeof html !== 'string' || !html) return '';
  let out = html
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<head\b[^>]*>[\s\S]*?<\/head>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|section|article|header|footer|h[1-6]|tr|blockquote)>/gi, '\n')
    .replace(/<li\b[^>]*>/gi, '\n- ')
    .replace(/<\/li>/gi, '')
    .replace(/<hr\b[^>]*>/gi, '\n---\n')
    .replace(/<[^>]+>/g, '');

  out = decodeHtmlEntities(out);
  out = out
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
  return out;
}

/**
 * Parses an ISO-8601 dateTime string (including Microsoft Graph timestamps
 * with 7 fractional digits and optional trailing timezone) to epoch ms.
 */
export function parseTimestampMs(dateTime, timeZone) {
  if (!dateTime) return 0;
  let str = String(dateTime).trim();
  // Trim 7-digit sub-millisecond precision down to 3 digits for consistent Date.parse
  str = str.replace(/(\.\d{3})\d+/, '$1');
  const hasOffset = /(?:Z|[+-]\d{2}:?\d{2})$/i.test(str);
  if (!hasOffset && (!timeZone || /^utc$/i.test(timeZone) || /^etc\/utc$/i.test(timeZone))) {
    str = `${str}Z`;
  }
  const ms = Date.parse(str);
  return Number.isNaN(ms) ? 0 : ms;
}

export async function mapWithConcurrency(items, concurrency, worker) {
  const limit = Math.max(1, Math.min(concurrency || 5, items.length || 1));
  const results = new Array(items.length);
  let nextIndex = 0;

  async function runWorker() {
    while (nextIndex < items.length) {
      const idx = nextIndex++;
      results[idx] = await worker(items[idx], idx);
    }
  }

  await Promise.all(Array.from({ length: limit }, () => runWorker()));
  return results;
}

export function sleep(ms, signal) {
  if (ms <= 0) return Promise.resolve();
  return new Promise((resolve, reject) => {
    if (signal?.aborted) {
      reject(signal.reason || new Error('Aborted'));
      return;
    }
    const timer = setTimeout(() => {
      cleanup();
      resolve();
    }, ms);
    const onAbort = () => {
      clearTimeout(timer);
      cleanup();
      reject(signal.reason || new Error('Aborted'));
    };
    const cleanup = () => {
      if (signal) signal.removeEventListener('abort', onAbort);
    };
    if (signal) signal.addEventListener('abort', onAbort, { once: true });
  });
}

export function normalizeEmailList(input) {
  if (!input) return [];
  if (Array.isArray(input)) {
    return input
      .flatMap((entry) => {
        if (typeof entry === 'string') return entry.split(/[;,]+/);
        if (entry && typeof entry === 'object' && entry.email) return [entry.email];
        if (entry && typeof entry === 'object' && entry.address) return [entry.address];
        return [];
      })
      .map((s) => s.trim())
      .filter(Boolean);
  }
  return String(input)
    .split(/[;,]+/)
    .map((s) => s.trim())
    .filter(Boolean);
}

export function debugLog(...args) {
  if (process.env.OUTLOOK_DEBUG === '1') {
    process.stderr.write(`[outlook-multi-account] ${args.join(' ')}\n`);
  }
}
