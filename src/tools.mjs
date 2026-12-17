import { parseScopes } from './constants.mjs';

const ACCOUNT_MULTI_DESC =
  'Account alias, email address, comma-separated list (e.g. "work,personal"), or "all" to query every connected account concurrently. Defaults to the default account when omitted.';
const ACCOUNT_SINGLE_DESC =
  'Single account alias or email address (never "all"). Defaults to the default account if unambiguous.';

export const TOOL_DEFINITIONS = [
  {
    name: 'outlook_configure',
    description:
      'Save default Microsoft Entra ID OAuth settings (clientId, tenantId, scopes, redirectPort) to the local plugin config. Does not print or store client secrets.',
    inputSchema: {
      type: 'object',
      properties: {
        clientId: { type: 'string', description: 'Microsoft Entra ID Public Client Application ID (UUID).' },
        tenantId: {
          type: 'string',
          description: 'Default tenant ID: "common" (personal + work/school), "organizations", "consumers", or a specific tenant UUID/domain.',
        },
        scopes: {
          type: 'array',
          items: { type: 'string' },
          description: 'Default OAuth 2.0 scopes.',
        },
        redirectPort: {
          type: ['integer', 'null'],
          description: 'Optional fixed loopback port for PKCE callbacks (0 or null uses an ephemeral port).',
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_list_accounts',
    description:
      'List all connected Outlook and Microsoft 365 accounts with alias, email, displayName, tenant, token health status, and default marker. Never exposes raw tokens.',
    inputSchema: {
      type: 'object',
      properties: {},
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_set_default_account',
    description: 'Set the default Outlook/Microsoft 365 account alias.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: 'Account alias or email to make default.' },
      },
      required: ['account'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_remove_account',
    description: 'Disconnect a named Outlook/Microsoft 365 account and remove its stored tokens.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: 'Account alias or email to remove.' },
      },
      required: ['account'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_auth_device_start',
    description:
      'Start an OAuth 2.0 Device Code login (RFC 8628) to connect a new or existing named account. Returns verificationUri, userCode, and sessionId; complete with outlook_auth_device_poll.',
    inputSchema: {
      type: 'object',
      properties: {
        alias: {
          type: 'string',
          description: 'Unique account alias (e.g. "work", "personal", "consulting"). Cannot be "all".',
        },
        clientId: { type: 'string', description: 'Optional Entra ID Public Client Application ID override.' },
        tenantId: {
          type: 'string',
          description: 'Optional tenant override ("common", "organizations", "consumers", or tenant ID).',
        },
        scopes: { type: 'array', items: { type: 'string' }, description: 'Optional OAuth scopes override.' },
        readonly: { type: 'boolean', description: 'Use read-only scopes (Mail.Read, Calendars.Read, Contacts.Read).' },
      },
      required: ['alias'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_auth_device_poll',
    description:
      'Poll and complete an active Device Code login session started by outlook_auth_device_start. Exchanges the device code for tokens and saves the account.',
    inputSchema: {
      type: 'object',
      properties: {
        sessionId: { type: 'string', description: 'Session ID returned by outlook_auth_device_start.' },
        wait: {
          type: 'boolean',
          description: 'If true (default), poll until authenticated or maxWaitSeconds elapses; if false, check once.',
        },
        maxWaitSeconds: {
          type: 'integer',
          minimum: 1,
          maximum: 300,
          description: 'Maximum seconds to wait while polling (default 60).',
        },
      },
      required: ['sessionId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_auth_pkce_start',
    description:
      'Start an OAuth 2.0 Authorization Code + PKCE (S256) login with prompt=select_account and a local loopback callback server. Returns authorizationUrl and sessionId; finish with outlook_auth_pkce_complete.',
    inputSchema: {
      type: 'object',
      properties: {
        alias: {
          type: 'string',
          description: 'Unique account alias (e.g. "work", "personal", "client-a"). Cannot be "all".',
        },
        clientId: { type: 'string', description: 'Optional Entra ID Public Client Application ID override.' },
        tenantId: { type: 'string', description: 'Optional tenant override (default "common").' },
        scopes: { type: 'array', items: { type: 'string' }, description: 'Optional OAuth scopes override.' },
        readonly: { type: 'boolean', description: 'Use read-only scopes.' },
        port: { type: 'integer', description: 'Optional loopback callback port (default ephemeral).' },
        loginHint: { type: 'string', description: 'Optional email hint to pre-fill in Microsoft login.' },
      },
      required: ['alias'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_auth_pkce_complete',
    description:
      'Complete an active PKCE login session by waiting for the local loopback callback or accepting a pasted callbackUrl / authorization code.',
    inputSchema: {
      type: 'object',
      properties: {
        sessionId: { type: 'string', description: 'Session ID returned by outlook_auth_pkce_start.' },
        callbackUrl: { type: 'string', description: 'Optional full redirect URL if pasted manually.' },
        code: { type: 'string', description: 'Optional raw authorization code.' },
        state: { type: 'string', description: 'Optional OAuth state when passing raw code.' },
        waitTimeoutSeconds: {
          type: 'integer',
          minimum: 1,
          maximum: 300,
          description: 'Seconds to wait for loopback callback (default 90).',
        },
      },
      required: ['sessionId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_get_profile',
    description: 'Fetch Microsoft Graph /me profile details for one account or "all" connected accounts.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_MULTI_DESC },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_list_folders',
    description: 'List mail folders with unread and total counts for one account, a comma-separated subset, or "all".',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_MULTI_DESC },
        limit: { type: 'integer', minimum: 1, maximum: 200, description: 'Max folders per account (default 50).' },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_list_messages',
    description:
      'List email messages from a folder (inbox, sentitems, drafts, archive, deleteditems, or "all" folders) across one account, comma-separated accounts, or "all" connected accounts, merged newest-first.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_MULTI_DESC },
        folder: { type: 'string', description: 'Folder name or ID (default "inbox", or "all" for all folders).' },
        unreadOnly: { type: 'boolean', description: 'If true, return only unread messages.' },
        from: { type: 'string', description: 'Filter by exact sender email address.' },
        hasAttachments: { type: 'boolean', description: 'If true, return only messages with attachments.' },
        filter: { type: 'string', description: 'Optional raw Microsoft Graph OData $filter expression.' },
        limit: { type: 'integer', minimum: 1, maximum: 200, description: 'Maximum total merged messages (default 25).' },
        perAccountLimit: { type: 'integer', minimum: 1, maximum: 200, description: 'Optional per-account fetch cap.' },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_search_messages',
    description:
      'Search emails across one account, comma-separated accounts, or "all" connected accounts using Microsoft Graph $search (KQL supported, e.g. "from:alice invoice hasAttachments:true"), merged newest-first.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Search terms or KQL query.' },
        account: { type: 'string', description: ACCOUNT_MULTI_DESC },
        folder: { type: 'string', description: 'Optional folder name or ID to scope the search.' },
        limit: { type: 'integer', minimum: 1, maximum: 200, description: 'Maximum total merged messages (default 25).' },
        perAccountLimit: { type: 'integer', minimum: 1, maximum: 200, description: 'Optional per-account fetch cap.' },
      },
      required: ['query'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_get_message',
    description: 'Read the full content and metadata of a specific email message from a single account.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        messageId: { type: 'string', description: 'Microsoft Graph message ID.' },
        format: {
          type: 'string',
          enum: ['text', 'html', 'both'],
          description: 'Body format to return (default "text").',
        },
        maxBodyChars: { type: 'integer', minimum: 100, maximum: 200000, description: 'Truncate text body beyond this length.' },
      },
      required: ['messageId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_list_attachments',
    description: 'List attachment metadata (name, contentType, size, isInline) for a specific email message.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        messageId: { type: 'string', description: 'Microsoft Graph message ID.' },
      },
      required: ['messageId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_send_mail',
    description: 'Send an email from a single explicit Outlook/Microsoft 365 account. Never accepts "all".',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        to: {
          oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }],
          description: 'Recipient email address(es).',
        },
        cc: {
          oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }],
          description: 'Optional CC email address(es).',
        },
        bcc: {
          oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }],
          description: 'Optional BCC email address(es).',
        },
        subject: { type: 'string', description: 'Email subject line.' },
        body: { type: 'string', description: 'Email body content.' },
        bodyType: { type: 'string', enum: ['text', 'html'], description: 'Body content type (default "text").' },
        saveToSentItems: { type: 'boolean', description: 'Save copy in Sent Items (default true).' },
      },
      required: ['to', 'subject', 'body'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_create_draft',
    description: 'Create a draft email in a single Outlook/Microsoft 365 account.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        to: { oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
        cc: { oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
        bcc: { oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }] },
        subject: { type: 'string' },
        body: { type: 'string' },
        bodyType: { type: 'string', enum: ['text', 'html'] },
      },
      required: ['subject', 'body'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_reply_message',
    description: 'Reply or Reply-All to an email message, either sending immediately or creating a reply draft (asDraft: true).',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        messageId: { type: 'string', description: 'ID of the message to reply to.' },
        comment: { type: 'string', description: 'Reply text.' },
        replyAll: { type: 'boolean', description: 'Reply to all recipients (default false).' },
        asDraft: { type: 'boolean', description: 'Create a reply draft instead of sending immediately (default false).' },
      },
      required: ['messageId', 'comment'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_update_message',
    description: 'Update an email message on a single account: mark read/unread, flag, set categories, or move to another folder.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        messageId: { type: 'string', description: 'Microsoft Graph message ID.' },
        isRead: { type: 'boolean', description: 'Mark message read (true) or unread (false).' },
        flagStatus: { type: 'string', enum: ['notFlagged', 'flagged', 'complete'] },
        categories: { type: 'array', items: { type: 'string' } },
        moveToFolder: { type: 'string', description: 'Destination folder name (e.g. "archive", "inbox") or folder ID.' },
      },
      required: ['messageId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_delete_message',
    description: 'Delete an email message (moves to Deleted Items by default, or permanently deletes when permanent: true).',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        messageId: { type: 'string', description: 'Microsoft Graph message ID.' },
        permanent: { type: 'boolean', description: 'If true, permanently delete via HTTP DELETE instead of moving to Deleted Items.' },
      },
      required: ['messageId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_list_calendars',
    description: 'List calendars for one account, comma-separated accounts, or "all" connected accounts.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_MULTI_DESC },
        limit: { type: 'integer', minimum: 1, maximum: 200 },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_list_events',
    description:
      'List calendar events in a time window (using /me/calendarView so recurring events expand) across one account, comma-separated accounts, or "all", merged chronologically.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_MULTI_DESC },
        startDateTime: { type: 'string', description: 'Window start in ISO-8601 format (defaults to now).' },
        endDateTime: { type: 'string', description: 'Window end in ISO-8601 format (defaults to start + days).' },
        days: { type: 'integer', minimum: 1, maximum: 365, description: 'Number of days when endDateTime is omitted (default 7).' },
        timeZone: { type: 'string', description: 'IANA or Windows timezone for returned timestamps (default "UTC").' },
        calendarId: { type: 'string', description: 'Optional calendar ID (single account).' },
        limit: { type: 'integer', minimum: 1, maximum: 300, description: 'Max merged events (default 50).' },
        perAccountLimit: { type: 'integer', minimum: 1, maximum: 300 },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_search_events',
    description:
      'Search calendar events by keyword (matching subject, location, organizer, attendees, body preview) across one account or "all" accounts.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Search keyword or phrase.' },
        account: { type: 'string', description: ACCOUNT_MULTI_DESC },
        startDateTime: { type: 'string', description: 'Search window start ISO-8601 (default 30 days ago).' },
        endDateTime: { type: 'string', description: 'Search window end ISO-8601 (default 90 days ahead).' },
        timeZone: { type: 'string', description: 'Timezone preference (default "UTC").' },
        limit: { type: 'integer', minimum: 1, maximum: 200, description: 'Max merged events (default 50).' },
        perAccountLimit: { type: 'integer', minimum: 1, maximum: 200 },
      },
      required: ['query'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_get_event',
    description: 'Get full details of a specific calendar event on a single account.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        eventId: { type: 'string', description: 'Microsoft Graph event ID.' },
        timeZone: { type: 'string', description: 'Timezone preference (default "UTC").' },
        format: { type: 'string', enum: ['text', 'html'], description: 'Body format (default "text").' },
      },
      required: ['eventId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_create_event',
    description: 'Create a calendar event on a single explicit Outlook/Microsoft 365 account.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        subject: { type: 'string', description: 'Event title.' },
        start: { type: 'string', description: 'Start date-time (e.g. "2026-12-20T10:00:00").' },
        end: { type: 'string', description: 'End date-time (e.g. "2026-12-20T10:30:00").' },
        timeZone: { type: 'string', description: 'Timezone (default "UTC").' },
        location: { type: 'string', description: 'Optional location display name.' },
        body: { type: 'string', description: 'Optional event description.' },
        bodyType: { type: 'string', enum: ['text', 'html'] },
        attendees: {
          oneOf: [
            { type: 'string' },
            {
              type: 'array',
              items: {
                oneOf: [
                  { type: 'string' },
                  {
                    type: 'object',
                    properties: {
                      email: { type: 'string' },
                      name: { type: 'string' },
                      type: { type: 'string', enum: ['required', 'optional', 'resource'] },
                    },
                    required: ['email'],
                  },
                ],
              },
            },
          ],
          description: 'Optional list of attendee emails or objects.',
        },
        isAllDay: { type: 'boolean' },
        isOnlineMeeting: { type: 'boolean', description: 'Create a Microsoft Teams online meeting link.' },
        calendarId: { type: 'string', description: 'Optional calendar ID.' },
      },
      required: ['subject', 'start', 'end'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_update_event',
    description: 'Update or reschedule an existing calendar event on a single account.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        eventId: { type: 'string', description: 'Microsoft Graph event ID.' },
        subject: { type: 'string' },
        start: { type: 'string' },
        end: { type: 'string' },
        timeZone: { type: 'string' },
        location: { type: 'string' },
        body: { type: 'string' },
        bodyType: { type: 'string', enum: ['text', 'html'] },
        attendees: {
          oneOf: [{ type: 'string' }, { type: 'array', items: { type: 'string' } }],
        },
        isAllDay: { type: 'boolean' },
      },
      required: ['eventId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_respond_event',
    description: 'Respond (accept, tentative, or decline) to a calendar invitation on a single account.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        eventId: { type: 'string', description: 'Microsoft Graph event ID.' },
        response: { type: 'string', enum: ['accept', 'tentative', 'decline'] },
        comment: { type: 'string', description: 'Optional message to organizer.' },
        sendResponse: { type: 'boolean', description: 'Notify organizer (default true).' },
      },
      required: ['eventId', 'response'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_delete_event',
    description: 'Delete or cancel a calendar event on a single account.',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_SINGLE_DESC },
        eventId: { type: 'string', description: 'Microsoft Graph event ID.' },
      },
      required: ['eventId'],
      additionalProperties: false,
    },
  },
  {
    name: 'outlook_list_contacts',
    description: 'List or search Outlook contacts across one account, comma-separated accounts, or "all".',
    inputSchema: {
      type: 'object',
      properties: {
        account: { type: 'string', description: ACCOUNT_MULTI_DESC },
        search: { type: 'string', description: 'Optional contact search query.' },
        limit: { type: 'integer', minimum: 1, maximum: 200, description: 'Max merged contacts (default 25).' },
        perAccountLimit: { type: 'integer', minimum: 1, maximum: 200 },
      },
      additionalProperties: false,
    },
  },
];

export function createToolDispatcher({ store, oauth, service }) {
  const handlers = {
    outlook_configure: async (args = {}) => {
      const patch = {};
      if (args.clientId !== undefined) patch.clientId = args.clientId;
      if (args.tenantId !== undefined) patch.tenantId = args.tenantId;
      if (args.scopes !== undefined) patch.scopes = parseScopes(args.scopes);
      if (args.redirectPort !== undefined) patch.redirectPort = args.redirectPort;
      const updated = store.updateConfig(patch);
      return {
        configured: true,
        configDir: store.configDir,
        config: updated,
      };
    },

    outlook_list_accounts: async () => {
      const config = store.getConfig();
      const accounts = store.listAccounts();
      return {
        count: accounts.length,
        defaultAccount: config.defaultAccount,
        defaultTenantId: config.tenantId,
        hasConfiguredClientId: Boolean(config.clientId || process.env.OUTLOOK_CLIENT_ID),
        accounts,
      };
    },

    outlook_set_default_account: async (args) => store.setDefaultAccount(args.account),
    outlook_remove_account: async (args) => store.removeAccount(args.account),

    outlook_auth_device_start: async (args) => oauth.startDeviceCodeLogin(args),
    outlook_auth_device_poll: async (args) =>
      oauth.pollDeviceCodeLogin({
        sessionId: args.sessionId,
        wait: args.wait !== false,
        maxWaitMs: (Number(args.maxWaitSeconds) || 60) * 1000,
      }),

    outlook_auth_pkce_start: async (args) => oauth.startPkceLogin(args),
    outlook_auth_pkce_complete: async (args) =>
      oauth.completePkceLogin({
        sessionId: args.sessionId,
        callbackUrl: args.callbackUrl,
        code: args.code,
        state: args.state,
        waitTimeoutMs: (Number(args.waitTimeoutSeconds) || 90) * 1000,
      }),

    outlook_get_profile: async (args) => service.getProfile(args),
    outlook_list_folders: async (args) => service.listFolders(args),
    outlook_list_messages: async (args) => service.listMessages(args),
    outlook_search_messages: async (args) => service.searchMessages(args),
    outlook_get_message: async (args) => service.getMessage(args),
    outlook_list_attachments: async (args) => service.listAttachments(args),
    outlook_send_mail: async (args) => service.sendMail(args),
    outlook_create_draft: async (args) => service.createDraft(args),
    outlook_reply_message: async (args) => service.replyMessage(args),
    outlook_update_message: async (args) => service.updateMessage(args),
    outlook_delete_message: async (args) => service.deleteMessage(args),

    outlook_list_calendars: async (args) => service.listCalendars(args),
    outlook_list_events: async (args) => service.listEvents(args),
    outlook_search_events: async (args) => service.searchEvents(args),
    outlook_get_event: async (args) => service.getEvent(args),
    outlook_create_event: async (args) => service.createEvent(args),
    outlook_update_event: async (args) => service.updateEvent(args),
    outlook_respond_event: async (args) => service.respondEvent(args),
    outlook_delete_event: async (args) => service.deleteEvent(args),

    outlook_list_contacts: async (args) => service.listContacts(args),
  };

  return async function dispatchTool(name, args = {}) {
    const fn = handlers[name];
    if (!fn) {
      throw new Error(`Unknown tool "${name}".`);
    }
    return fn(args || {});
  };
}
