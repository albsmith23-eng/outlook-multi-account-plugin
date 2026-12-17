import { parseScopes, PLUGIN_NAME, PLUGIN_VERSION } from './constants.mjs';
import { createPluginRuntime } from './index.mjs';
import { createMcpServer } from './mcp-server.mjs';

const BOOLEAN_FLAGS = new Set([
  'json',
  'unread',
  'has-attachments',
  'html',
  'readonly',
  'reply-all',
  'draft',
  'permanent',
  'all-day',
  'online',
  'help',
  'h',
  'version',
  'v',
]);

export function parseArgs(argv) {
  const positionals = [];
  const flags = {};

  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    if (token === '--') {
      positionals.push(...argv.slice(i + 1));
      break;
    }
    if (token.startsWith('--')) {
      const body = token.slice(2);
      const eqIdx = body.indexOf('=');
      if (eqIdx !== -1) {
        flags[body.slice(0, eqIdx)] = body.slice(eqIdx + 1);
      } else if (BOOLEAN_FLAGS.has(body)) {
        flags[body] = true;
      } else if (i + 1 < argv.length && !argv[i + 1].startsWith('--')) {
        flags[body] = argv[++i];
      } else {
        flags[body] = true;
      }
    } else if (token.startsWith('-') && token.length === 2) {
      const short = token.slice(1);
      if (BOOLEAN_FLAGS.has(short)) {
        flags[short] = true;
      } else if (i + 1 < argv.length) {
        flags[short] = argv[++i];
      } else {
        flags[short] = true;
      }
    } else {
      positionals.push(token);
    }
  }

  return { positionals, flags };
}

function getHelpText() {
  return `${PLUGIN_NAME} v${PLUGIN_VERSION} — Zero-dependency multi-account Outlook & Microsoft 365 CLI + MCP server

USAGE
  outlook-multi <command> [subcommand] [options]

COMMANDS
  config show
  config set [--client-id UUID] [--tenant common|UUID] [--scopes "..."] [--port N]

  accounts list
  accounts default <alias>
  accounts remove <alias>

  login <alias> [--method device|pkce] [--tenant common] [--client-id UUID] [--port N] [--readonly] [--login-hint EMAIL]

  mail list [--account all|<alias>] [--folder inbox] [--unread] [--from EMAIL] [--has-attachments] [--limit 25]
  mail search <query> [--account all|<alias>] [--folder inbox] [--limit 25]
  mail read <messageId> --account <alias> [--html]
  mail send --account <alias> --to <emails> --subject <text> --body <text> [--cc ...] [--bcc ...] [--html]
  mail draft --account <alias> --subject <text> --body <text> [--to <emails>] [--cc ...] [--html]
  mail reply <messageId> --account <alias> --body <text> [--reply-all] [--draft]
  mail folders [--account all|<alias>]

  calendar list [--account all|<alias>] [--start ISO] [--end ISO] [--days 7] [--tz UTC] [--limit 50]
  calendar search <query> [--account all|<alias>] [--start ISO] [--end ISO] [--tz UTC] [--limit 50]
  calendar calendars [--account all|<alias>]
  calendar create --account <alias> --subject <text> --start ISO --end ISO [--tz UTC] [--location ...] [--body ...] [--attendees ...] [--all-day] [--online]
  calendar respond <eventId> --account <alias> --response accept|tentative|decline [--comment ...]
  calendar delete <eventId> --account <alias>

  contacts list [--account all|<alias>] [--search <query>] [--limit 25]

  mcp                               Start stdio MCP server

GLOBAL FLAGS
  --json                            Output structured JSON
  --config-dir <path>               Override config/token storage directory
  --help, -h                        Show help
  --version, -v                     Show version
`;
}

function formatAccountsTable(accounts, defaultAccount) {
  if (!accounts.length) {
    return 'No Outlook/Microsoft 365 accounts connected.\nRun `outlook-multi login <alias> --method device` or `--method pkce` to add one.';
  }
  const lines = accounts.map((a) => {
    const marker = a.alias === defaultAccount ? '*' : ' ';
    return `${marker} ${a.alias.padEnd(16)} ${(a.email || '(unknown)').padEnd(32)} [${a.tokenStatus}] tenant=${a.tenantId}`;
  });
  return `Connected accounts (${accounts.length}):\n${lines.join('\n')}`;
}

function formatMessagesSummary(result) {
  const lines = [];
  if (!result.items.length) {
    lines.push(`No messages found (queried: ${result.accountsQueried.join(', ')}).`);
  } else {
    for (const m of result.items) {
      const readFlag = m.isRead ? ' ' : '●';
      const attach = m.hasAttachments ? ' [att]' : '';
      const from = m.from?.email || m.from?.name || '(unknown)';
      const date = m.receivedDateTime ? m.receivedDateTime.slice(0, 16).replace('T', ' ') : '';
      lines.push(`${readFlag} [${m._account}] ${date} | ${from} | ${m.subject}${attach}`);
      lines.push(`    id=${m.id}`);
    }
  }
  if (result.errors?.length) {
    lines.push('\nAccount errors:');
    for (const e of result.errors) {
      lines.push(`  ! [${e.account}] ${e.error}`);
    }
  }
  return lines.join('\n');
}

function formatEventsSummary(result) {
  const lines = [];
  if (!result.items.length) {
    lines.push(`No events found (queried: ${result.accountsQueried.join(', ')}).`);
  } else {
    for (const ev of result.items) {
      const start = ev.start?.dateTime ? ev.start.dateTime.slice(0, 16).replace('T', ' ') : '';
      const end = ev.end?.dateTime ? ev.end.dateTime.slice(11, 16) : '';
      const loc = ev.location ? ` @ ${ev.location}` : '';
      lines.push(`- [${ev._account}] ${start}-${end} | ${ev.subject}${loc}`);
      lines.push(`    id=${ev.id}`);
    }
  }
  if (result.errors?.length) {
    lines.push('\nAccount errors:');
    for (const e of result.errors) {
      lines.push(`  ! [${e.account}] ${e.error}`);
    }
  }
  return lines.join('\n');
}

export async function runCli(argv, io = {}) {
  const stdout = io.stdout || process.stdout;
  const stderr = io.stderr || process.stderr;
  const env = io.env || process.env;

  const { positionals, flags } = parseArgs(argv);
  const asJson = Boolean(flags.json);

  const print = (data, humanFormatter) => {
    if (asJson || !humanFormatter) {
      stdout.write(`${JSON.stringify(data, null, 2)}\n`);
    } else {
      stdout.write(`${humanFormatter(data)}\n`);
    }
  };

  if (flags.version || flags.v) {
    stdout.write(`${PLUGIN_NAME} ${PLUGIN_VERSION}\n`);
    return 0;
  }

  if (flags.help || flags.h || positionals.length === 0) {
    stdout.write(getHelpText());
    return 0;
  }

  const runtime =
    io.runtime ||
    createPluginRuntime({
      configDir: flags['config-dir'],
      env,
    });
  const { store, oauth, service } = runtime;
  const [cmd, sub, ...rest] = positionals;

  try {
    if (cmd === 'mcp') {
      const server = createMcpServer({ runtime });
      const { rl } = server.startStdio(io.stdin || process.stdin, stdout);
      await new Promise((resolve) => rl.once('close', resolve));
      return 0;
    }

    if (cmd === 'config') {
      if (sub === 'show' || !sub) {
        const cfg = store.getConfig();
        print({ configDir: store.configDir, ...cfg });
        return 0;
      }
      if (sub === 'set') {
        const patch = {};
        if (flags['client-id'] !== undefined) patch.clientId = flags['client-id'];
        if (flags.tenant !== undefined) patch.tenantId = flags.tenant;
        if (flags.scopes !== undefined) patch.scopes = parseScopes(flags.scopes);
        if (flags.port !== undefined) patch.redirectPort = Number(flags.port);
        const updated = store.updateConfig(patch);
        print({ configDir: store.configDir, ...updated });
        return 0;
      }
      throw new Error(`Unknown config subcommand: ${sub}`);
    }

    if (cmd === 'accounts') {
      if (sub === 'list' || sub === 'status' || !sub) {
        const cfg = store.getConfig();
        const accounts = store.listAccounts();
        print({ count: accounts.length, defaultAccount: cfg.defaultAccount, accounts }, (d) =>
          formatAccountsTable(d.accounts, d.defaultAccount)
        );
        return 0;
      }
      if (sub === 'default') {
        const target = rest[0];
        if (!target) throw new Error('Usage: outlook-multi accounts default <alias>');
        const updated = store.setDefaultAccount(target);
        print(updated, (a) => `Default account set to "${a.alias}" (${a.email || 'unknown'}).`);
        return 0;
      }
      if (sub === 'remove' || sub === 'rm' || sub === 'delete') {
        const target = rest[0];
        if (!target) throw new Error('Usage: outlook-multi accounts remove <alias>');
        const removed = store.removeAccount(target);
        print(removed, (r) => `Removed account "${r.removed}".`);
        return 0;
      }
      throw new Error(`Unknown accounts subcommand: ${sub}`);
    }

    if (cmd === 'login') {
      const alias = sub;
      if (!alias) throw new Error('Usage: outlook-multi login <alias> [--method device|pkce]');
      const method = (flags.method || 'device').toLowerCase();
      const loginOpts = {
        alias,
        clientId: flags['client-id'],
        tenantId: flags.tenant,
        scopes: flags.scopes,
        readonly: Boolean(flags.readonly),
        port: flags.port ? Number(flags.port) : undefined,
        loginHint: flags['login-hint'],
      };

      if (method === 'pkce') {
        const started = await oauth.startPkceLogin(loginOpts);
        stderr.write(
          `\nOpen this URL in your browser to sign in (account picker forced via prompt=select_account):\n${started.authorizationUrl}\n\nWaiting for callback on ${started.redirectUri}...\n`
        );
        const account = await oauth.completePkceLogin({
          sessionId: started.sessionId,
          waitTimeoutMs: (Number(flags.timeout) || 300) * 1000,
        });
        print(account, (a) => `Connected "${a.alias}" (${a.email || a.displayName || 'OK'}).`);
        return 0;
      }

      if (method === 'device') {
        const started = await oauth.startDeviceCodeLogin(loginOpts);
        stderr.write(
          `\n${started.message}\n  URL:  ${started.verificationUri}\n  Code: ${started.userCode}\n\nWaiting for sign-in to complete...\n`
        );
        const result = await oauth.pollDeviceCodeLogin({
          sessionId: started.sessionId,
          wait: true,
          maxWaitMs: (Number(flags.timeout) || started.expiresIn || 300) * 1000,
        });
        print(result.account, (a) => `Connected "${a.alias}" (${a.email || a.displayName || 'OK'}).`);
        return 0;
      }

      throw new Error(`Unsupported login method "${method}". Use "device" or "pkce".`);
    }

    if (cmd === 'mail') {
      if (sub === 'list') {
        const result = await service.listMessages({
          account: flags.account,
          folder: flags.folder || 'inbox',
          unreadOnly: Boolean(flags.unread),
          from: flags.from,
          hasAttachments: flags['has-attachments'] ? true : undefined,
          filter: flags.filter,
          limit: flags.limit ? Number(flags.limit) : 25,
        });
        print(result, formatMessagesSummary);
        return 0;
      }
      if (sub === 'search') {
        const query = rest.join(' ').trim();
        if (!query) throw new Error('Usage: outlook-multi mail search <query> [--account all|<alias>]');
        const result = await service.searchMessages({
          account: flags.account,
          query,
          folder: flags.folder,
          limit: flags.limit ? Number(flags.limit) : 25,
        });
        print(result, formatMessagesSummary);
        return 0;
      }
      if (sub === 'read' || sub === 'get') {
        const messageId = rest[0];
        if (!messageId) throw new Error('Usage: outlook-multi mail read <messageId> --account <alias>');
        const msg = await service.getMessage({
          account: flags.account,
          messageId,
          format: flags.html ? 'html' : 'text',
        });
        print(
          msg,
          (m) =>
            `[${m._account}] ${m.subject}\nFrom: ${m.from?.email || ''}\nDate: ${m.receivedDateTime || ''}\n\n${m.body}`
        );
        return 0;
      }
      if (sub === 'folders') {
        const result = await service.listFolders({
          account: flags.account,
          limit: flags.limit ? Number(flags.limit) : 50,
        });
        print(result, (r) =>
          r.items
            .map((f) => `[${f._account}] ${f.displayName} (unread=${f.unreadItemCount}, total=${f.totalItemCount})`)
            .join('\n')
        );
        return 0;
      }
      if (sub === 'send') {
        const res = await service.sendMail({
          account: flags.account,
          to: flags.to,
          cc: flags.cc,
          bcc: flags.bcc,
          subject: flags.subject,
          body: flags.body,
          bodyType: flags.html ? 'html' : 'text',
        });
        print(res, (r) => `Sent email from [${r._account}] to ${r.to.join(', ')}: "${r.subject}"`);
        return 0;
      }
      if (sub === 'draft') {
        const res = await service.createDraft({
          account: flags.account,
          to: flags.to,
          cc: flags.cc,
          bcc: flags.bcc,
          subject: flags.subject,
          body: flags.body,
          bodyType: flags.html ? 'html' : 'text',
        });
        print(res, (r) => `Created draft in [${r._account}]: "${r.subject}" (id=${r.id})`);
        return 0;
      }
      if (sub === 'reply') {
        const messageId = rest[0];
        if (!messageId) throw new Error('Usage: outlook-multi mail reply <messageId> --account <alias> --body <text>');
        const res = await service.replyMessage({
          account: flags.account,
          messageId,
          comment: flags.body || flags.comment || '',
          replyAll: Boolean(flags['reply-all']),
          asDraft: Boolean(flags.draft),
        });
        print(res);
        return 0;
      }
      throw new Error(`Unknown mail subcommand: ${sub || '(none)'}`);
    }

    if (cmd === 'calendar') {
      if (sub === 'list') {
        const result = await service.listEvents({
          account: flags.account,
          startDateTime: flags.start,
          endDateTime: flags.end,
          days: flags.days ? Number(flags.days) : 7,
          timeZone: flags.tz || 'UTC',
          limit: flags.limit ? Number(flags.limit) : 50,
        });
        print(result, formatEventsSummary);
        return 0;
      }
      if (sub === 'search') {
        const query = rest.join(' ').trim();
        if (!query) throw new Error('Usage: outlook-multi calendar search <query> [--account all|<alias>]');
        const result = await service.searchEvents({
          account: flags.account,
          query,
          startDateTime: flags.start,
          endDateTime: flags.end,
          timeZone: flags.tz || 'UTC',
          limit: flags.limit ? Number(flags.limit) : 50,
        });
        print(result, formatEventsSummary);
        return 0;
      }
      if (sub === 'calendars') {
        const result = await service.listCalendars({ account: flags.account });
        print(result, (r) =>
          r.items.map((c) => `[${c._account}] ${c.name}${c.isDefaultCalendar ? ' (default)' : ''}`).join('\n')
        );
        return 0;
      }
      if (sub === 'create') {
        const ev = await service.createEvent({
          account: flags.account,
          subject: flags.subject,
          start: flags.start,
          end: flags.end,
          timeZone: flags.tz || 'UTC',
          location: flags.location,
          body: flags.body,
          attendees: flags.attendees,
          isAllDay: Boolean(flags['all-day']),
          isOnlineMeeting: Boolean(flags.online),
        });
        print(ev, (e) => `Created event in [${e._account}]: "${e.subject}" (id=${e.id})`);
        return 0;
      }
      if (sub === 'respond') {
        const eventId = rest[0];
        if (!eventId) throw new Error('Usage: outlook-multi calendar respond <eventId> --account <alias> --response accept|tentative|decline');
        const res = await service.respondEvent({
          account: flags.account,
          eventId,
          response: flags.response,
          comment: flags.comment,
        });
        print(res);
        return 0;
      }
      if (sub === 'delete') {
        const eventId = rest[0];
        if (!eventId) throw new Error('Usage: outlook-multi calendar delete <eventId> --account <alias>');
        const res = await service.deleteEvent({ account: flags.account, eventId });
        print(res);
        return 0;
      }
      throw new Error(`Unknown calendar subcommand: ${sub || '(none)'}`);
    }

    if (cmd === 'contacts') {
      if (sub === 'list' || !sub) {
        const result = await service.listContacts({
          account: flags.account,
          search: flags.search,
          limit: flags.limit ? Number(flags.limit) : 25,
        });
        print(result, (r) =>
          r.items
            .map((c) => `[${c._account}] ${c.displayName || '(unnamed)'} <${(c.emails || []).join(', ')}>`)
            .join('\n')
        );
        return 0;
      }
      throw new Error(`Unknown contacts subcommand: ${sub}`);
    }

    throw new Error(`Unknown command "${cmd}". Run with --help to see available commands.`);
  } catch (err) {
    if (asJson) {
      stderr.write(`${JSON.stringify({ error: err?.message || String(err) }, null, 2)}\n`);
    } else {
      stderr.write(`Error: ${err?.message || String(err)}\n`);
    }
    return 1;
  } finally {
    oauth.closeAllSessions();
  }
}
