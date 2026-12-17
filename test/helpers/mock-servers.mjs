import http from 'node:http';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

export function makeTempDir(prefix = 'outlook-plugin-test-') {
  return fs.mkdtempSync(path.join(os.tmpdir(), prefix));
}

export function makeFakeJwt(payload) {
  const header = Buffer.from(JSON.stringify({ alg: 'none', typ: 'JWT' })).toString('base64url');
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  return `${header}.${body}.sig`;
}

function readRequestBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on('data', (c) => chunks.push(c));
    req.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')));
    req.on('error', reject);
  });
}

function sendJson(res, status, obj, extraHeaders = {}) {
  res.writeHead(status, { 'Content-Type': 'application/json', ...extraHeaders });
  res.end(JSON.stringify(obj));
}

/**
 * Starts a local mock Microsoft Identity Platform (OAuth 2.0) + Microsoft Graph v1.0
 * HTTP server for deterministic, offline unit and end-to-end tests.
 */
export async function startMockMicrosoftServer(customOptions = {}) {
  const state = {
    authRequests: [],
    graphRequests: [],
    refreshCallsByToken: new Map(),
    devicePollCounts: new Map(),
    retryCounters: new Map(),
    accountsByToken: new Map(),
    ...customOptions,
  };

  // Seed 3 distinct mock accounts (work, personal, consulting)
  const defaultProfiles = {
    'tok-work': {
      id: 'uid-work',
      displayName: 'Alex Work',
      mail: 'alex@contoso.com',
      userPrincipalName: 'alex@contoso.com',
      messages: [
        {
          id: 'w-msg-1',
          subject: 'Q4 Budget Approval',
          from: { emailAddress: { name: 'CFO', address: 'cfo@contoso.com' } },
          toRecipients: [{ emailAddress: { name: 'Alex', address: 'alex@contoso.com' } }],
          receivedDateTime: '2026-12-17T18:00:00Z',
          isRead: false,
          hasAttachments: true,
          importance: 'high',
          flag: { flagStatus: 'flagged' },
          categories: ['Finance'],
          bodyPreview: 'Please review the attached Q4 budget spreadsheet.',
          body: { contentType: 'html', content: '<p>Please review the <b>Q4 budget</b>.</p><p>Thanks!</p>' },
        },
        {
          id: 'w-msg-2',
          subject: 'Weekly Engineering Sync Notes',
          from: { emailAddress: { name: 'Sam', address: 'sam@contoso.com' } },
          toRecipients: [{ emailAddress: { name: 'Alex', address: 'alex@contoso.com' } }],
          receivedDateTime: '2026-12-16T15:30:00Z',
          isRead: true,
          hasAttachments: false,
          importance: 'normal',
          bodyPreview: 'Notes from Tuesday sync.',
          body: { contentType: 'text', content: 'Notes from Tuesday sync.' },
        },
      ],
      events: [
        {
          id: 'w-ev-1',
          subject: 'Architecture Review',
          start: { dateTime: '2026-12-18T16:00:00.0000000', timeZone: 'UTC' },
          end: { dateTime: '2026-12-18T17:00:00.0000000', timeZone: 'UTC' },
          location: { displayName: 'Teams Room A' },
          organizer: { emailAddress: { name: 'Alex Work', address: 'alex@contoso.com' } },
          attendees: [{ emailAddress: { name: 'Sam', address: 'sam@contoso.com' }, type: 'required', status: { response: 'accepted' } }],
          isOnlineMeeting: true,
          onlineMeeting: { joinUrl: 'https://teams.microsoft.com/l/meetup-join/work-1' },
          bodyPreview: 'Reviewing Q1 roadmap architecture.',
        },
      ],
      folders: [
        { id: 'inbox', displayName: 'Inbox', unreadItemCount: 1, totalItemCount: 2, childFolderCount: 0 },
        { id: 'sentitems', displayName: 'Sent Items', unreadItemCount: 0, totalItemCount: 10, childFolderCount: 0 },
      ],
      calendars: [
        { id: 'cal-work-1', name: 'Calendar', isDefaultCalendar: true, canEdit: true, owner: { address: 'alex@contoso.com' } },
      ],
      contacts: [
        { id: 'c-w-1', displayName: 'Sam Engineer', emailAddresses: [{ address: 'sam@contoso.com' }], companyName: 'Contoso' },
      ],
    },
    'tok-personal': {
      id: 'uid-personal',
      displayName: 'Alex Personal',
      mail: 'alex.personal@outlook.com',
      userPrincipalName: 'alex.personal@outlook.com',
      messages: [
        {
          id: 'p-msg-1',
          subject: 'Flight Confirmation & Budget Receipt',
          from: { emailAddress: { name: 'Airlines', address: 'receipts@airlines.test' } },
          toRecipients: [{ emailAddress: { name: 'Alex', address: 'alex.personal@outlook.com' } }],
          receivedDateTime: '2026-12-17T20:15:00Z',
          isRead: false,
          hasAttachments: true,
          importance: 'normal',
          bodyPreview: 'Your boarding pass and invoice are attached.',
          body: { contentType: 'text', content: 'Your boarding pass and invoice are attached.' },
        },
      ],
      events: [
        {
          id: 'p-ev-1',
          subject: 'Dentist Appointment',
          start: { dateTime: '2026-12-18T10:00:00.0000000', timeZone: 'UTC' },
          end: { dateTime: '2026-12-18T11:00:00.0000000', timeZone: 'UTC' },
          location: { displayName: 'Downtown Dental' },
          organizer: { emailAddress: { name: 'Alex Personal', address: 'alex.personal@outlook.com' } },
          attendees: [],
          isOnlineMeeting: false,
          bodyPreview: 'Routine checkup.',
        },
      ],
      folders: [
        { id: 'inbox', displayName: 'Inbox', unreadItemCount: 1, totalItemCount: 1, childFolderCount: 0 },
      ],
      calendars: [
        { id: 'cal-pers-1', name: 'Personal', isDefaultCalendar: true, canEdit: true, owner: { address: 'alex.personal@outlook.com' } },
      ],
      contacts: [
        { id: 'c-p-1', displayName: 'Dr. Smile', emailAddresses: [{ address: 'frontdesk@dental.test' }], companyName: 'Downtown Dental' },
      ],
    },
    'tok-consulting': {
      id: 'uid-consulting',
      displayName: 'Alex Consulting',
      mail: 'alex@advisory.example',
      userPrincipalName: 'alex@advisory.example',
      messages: [
        {
          id: 'c-msg-1',
          subject: 'Advisory Retainer Budget Invoice',
          from: { emailAddress: { name: 'Client Ops', address: 'ops@client.example' } },
          toRecipients: [{ emailAddress: { name: 'Alex', address: 'alex@advisory.example' } }],
          receivedDateTime: '2026-12-17T19:00:00Z',
          isRead: false,
          hasAttachments: false,
          importance: 'normal',
          bodyPreview: 'December consulting invoice approved.',
          body: { contentType: 'text', content: 'December consulting invoice approved.' },
        },
      ],
      events: [
        {
          id: 'c-ev-1',
          subject: 'Client Roadmap Check-in',
          start: { dateTime: '2026-12-18T13:30:00.0000000', timeZone: 'UTC' },
          end: { dateTime: '2026-12-18T14:00:00.0000000', timeZone: 'UTC' },
          location: { displayName: 'Online' },
          organizer: { emailAddress: { name: 'Alex Consulting', address: 'alex@advisory.example' } },
          attendees: [],
          isOnlineMeeting: true,
          bodyPreview: 'Roadmap alignment with client team.',
        },
      ],
      folders: [
        { id: 'inbox', displayName: 'Inbox', unreadItemCount: 1, totalItemCount: 1, childFolderCount: 0 },
      ],
      calendars: [
        { id: 'cal-cons-1', name: 'Consulting', isDefaultCalendar: true, canEdit: true, owner: { address: 'alex@advisory.example' } },
      ],
      contacts: [
        { id: 'c-c-1', displayName: 'Client Ops', emailAddresses: [{ address: 'ops@client.example' }], companyName: 'Client Co' },
      ],
    },
  };

  for (const [tok, data] of Object.entries(defaultProfiles)) {
    if (!state.accountsByToken.has(tok)) {
      state.accountsByToken.set(tok, data);
    }
  }

  let baseUrl = '';

  const server = http.createServer(async (req, res) => {
    const url = new URL(req.url || '/', baseUrl || 'http://127.0.0.1');
    const bodyText = await readRequestBody(req);

    // -------------------------------------------------------------------------
    // Mock OAuth 2.0 Endpoints: /{tenant}/oauth2/v2.0/devicecode | token
    // -------------------------------------------------------------------------
    const oauthMatch = url.pathname.match(/^\/([^/]+)\/oauth2\/v2\.0\/(devicecode|token)$/);
    if (oauthMatch) {
      const [, tenant, endpoint] = oauthMatch;
      const params = Object.fromEntries(new URLSearchParams(bodyText).entries());
      state.authRequests.push({ tenant, endpoint, params });

      if (endpoint === 'devicecode') {
        const deviceCode = `dev_${crypto.randomBytes(6).toString('hex')}`;
        return sendJson(res, 200, {
          device_code: deviceCode,
          user_code: 'ABCD-1234',
          verification_uri: 'https://microsoft.com/devicelogin',
          verification_uri_complete: 'https://microsoft.com/devicelogin?otc=ABCD-1234',
          expires_in: 900,
          interval: 1,
          message: 'To sign in, open https://microsoft.com/devicelogin and enter code ABCD-1234.',
        });
      }

      if (endpoint === 'token') {
        const grantType = params.grant_type;

        if (grantType === 'authorization_code') {
          if (!params.code_verifier || !params.code) {
            return sendJson(res, 400, {
              error: 'invalid_grant',
              error_description: 'Missing code or code_verifier.',
            });
          }
          const issuedToken = params.code.startsWith('code-personal') ? 'tok-personal' : 'tok-work';
          const prof = state.accountsByToken.get(issuedToken);
          return sendJson(res, 200, {
            token_type: 'Bearer',
            scope: params.scope || 'offline_access User.Read Mail.Read',
            expires_in: 3600,
            access_token: issuedToken,
            refresh_token: `ref-${issuedToken}`,
            id_token: makeFakeJwt({
              name: prof.displayName,
              preferred_username: prof.userPrincipalName,
              email: prof.mail,
              oid: prof.id,
            }),
          });
        }

        if (grantType === 'urn:ietf:params:oauth:grant-type:device_code') {
          const dc = params.device_code;
          const count = (state.devicePollCounts.get(dc) || 0) + 1;
          state.devicePollCounts.set(dc, count);

          if (customOptions.deviceCodeAlwaysExpire) {
            return sendJson(res, 400, {
              error: 'expired_token',
              error_description: 'Device code expired.',
            });
          }
          if (count === 1) {
            return sendJson(res, 400, { error: 'authorization_pending' });
          }
          if (count === 2 && customOptions.deviceCodeSlowDownOnSecondPoll) {
            return sendJson(res, 400, { error: 'slow_down' });
          }
          const prof = state.accountsByToken.get('tok-personal');
          return sendJson(res, 200, {
            token_type: 'Bearer',
            scope: 'offline_access User.Read Mail.Read Calendars.Read',
            expires_in: 3600,
            access_token: 'tok-personal',
            refresh_token: 'ref-tok-personal',
            id_token: makeFakeJwt({
              name: prof.displayName,
              preferred_username: prof.userPrincipalName,
              email: prof.mail,
              oid: prof.id,
            }),
          });
        }

        if (grantType === 'refresh_token') {
          const rt = params.refresh_token;
          state.refreshCallsByToken.set(rt, (state.refreshCallsByToken.get(rt) || 0) + 1);
          if (rt === 'ref-revoked') {
            return sendJson(res, 400, {
              error: 'invalid_grant',
              error_description: 'AADSTS700082: The refresh token has expired due to inactivity.',
            });
          }
          const newAccess = rt === 'ref-tok-work' ? 'tok-work' : 'tok-personal';
          return sendJson(res, 200, {
            token_type: 'Bearer',
            scope: params.scope || 'offline_access User.Read Mail.Read',
            expires_in: 3600,
            access_token: newAccess,
            refresh_token: `${rt}-rotated`,
          });
        }
      }
    }

    // -------------------------------------------------------------------------
    // Mock Microsoft Graph v1.0 Endpoints: /v1.0/me/...
    // -------------------------------------------------------------------------
    if (url.pathname.startsWith('/v1.0/')) {
      const authHeader = req.headers.authorization || '';
      const token = authHeader.replace(/^Bearer\s+/i, '');
      const graphPath = url.pathname.slice('/v1.0'.length);
      state.graphRequests.push({
        method: req.method,
        path: graphPath,
        query: Object.fromEntries(url.searchParams.entries()),
        headers: req.headers,
        body: bodyText ? JSON.parse(bodyText) : null,
        token,
      });

      if (token === 'tok-stale-once') {
        return sendJson(res, 401, {
          error: { code: 'InvalidAuthenticationToken', message: 'Access token has expired.' },
        });
      }

      if (token === 'tok-broken') {
        return sendJson(res, 403, {
          error: { code: 'ErrorAccessDenied', message: 'Tenant blocked access.' },
        });
      }

      // Simulate 429 once on demand
      if (customOptions.fail429OncePath && graphPath === customOptions.fail429OncePath) {
        const key = `${token}:${graphPath}`;
        const seen = state.retryCounters.get(key) || 0;
        if (seen === 0) {
          state.retryCounters.set(key, 1);
          return sendJson(
            res,
            429,
            { error: { code: 'TooManyRequests', message: 'Rate limit exceeded' } },
            { 'Retry-After': '0' }
          );
        }
      }

      const acct = state.accountsByToken.get(token);
      if (!acct) {
        return sendJson(res, 401, {
          error: { code: 'InvalidAuthenticationToken', message: 'Unknown token.' },
        });
      }

      // /me
      if (graphPath === '/me' && req.method === 'GET') {
        return sendJson(res, 200, {
          id: acct.id,
          displayName: acct.displayName,
          mail: acct.mail,
          userPrincipalName: acct.userPrincipalName,
        });
      }

      // /me/mailFolders
      if (graphPath === '/me/mailFolders' && req.method === 'GET') {
        return sendJson(res, 200, { value: acct.folders });
      }

      // /me/messages or /me/mailFolders/{folder}/messages
      if (
        (graphPath === '/me/messages' || /^\/me\/mailFolders\/[^/]+\/messages$/.test(graphPath)) &&
        req.method === 'GET'
      ) {
        const search = url.searchParams.get('$search');
        const filter = url.searchParams.get('$filter') || '';
        const orderby = url.searchParams.get('$orderby');
        const pageParam = url.searchParams.get('page');

        // Enforce real Graph constraint: $search cannot be combined with $orderby!
        if (search && orderby) {
          return sendJson(res, 400, {
            error: { code: 'SearchWithOrderBy', message: '$orderby is not supported with $search.' },
          });
        }
        if (search && req.headers.consistencylevel !== 'eventual') {
          return sendJson(res, 400, {
            error: { code: 'Request_UnsupportedQuery', message: 'ConsistencyLevel: eventual is required.' },
          });
        }

        let msgs = [...acct.messages];
        if (filter.includes('isRead eq false')) {
          msgs = msgs.filter((m) => !m.isRead);
        }
        if (filter.includes('hasAttachments eq true')) {
          msgs = msgs.filter((m) => m.hasAttachments);
        }
        if (search) {
          const term = search.replace(/^"|"$/g, '').toLowerCase();
          msgs = msgs.filter((m) =>
            `${m.subject} ${m.bodyPreview} ${m.from?.emailAddress?.address || ''}`
              .toLowerCase()
              .includes(term)
          );
        }

        // Support simulated pagination when testing @odata.nextLink
        if (customOptions.paginateWorkMessages && token === 'tok-work' && !search) {
          if (!pageParam) {
            return sendJson(res, 200, {
              value: msgs.slice(0, 1),
              '@odata.nextLink': `${baseUrl}/v1.0${graphPath}?page=2`,
            });
          }
          return sendJson(res, 200, { value: msgs.slice(1) });
        }

        return sendJson(res, 200, { value: msgs });
      }

      // Create draft: POST /me/messages
      if (graphPath === '/me/messages' && req.method === 'POST') {
        const body = JSON.parse(bodyText);
        return sendJson(res, 201, {
          id: 'draft-created-1',
          subject: body.subject,
          toRecipients: body.toRecipients || [],
          receivedDateTime: '2026-12-17T21:00:00Z',
          isRead: true,
          hasAttachments: false,
          bodyPreview: body.body?.content || '',
        });
      }

      // Send mail: POST /me/sendMail
      if (graphPath === '/me/sendMail' && req.method === 'POST') {
        res.writeHead(202);
        res.end();
        return;
      }

      // Message detail, patch, delete, move, reply, attachments
      const msgMatch = graphPath.match(/^\/me\/messages\/([^/]+)(\/.*)?$/);
      if (msgMatch) {
        const [, msgId, subAction] = msgMatch;
        const found = acct.messages.find((m) => m.id === msgId) || acct.messages[0];

        if (!subAction && req.method === 'GET') {
          return sendJson(res, 200, found);
        }
        if (!subAction && req.method === 'PATCH') {
          const patch = JSON.parse(bodyText);
          return sendJson(res, 200, { ...found, ...patch });
        }
        if (!subAction && req.method === 'DELETE') {
          res.writeHead(204);
          res.end();
          return;
        }
        if (subAction === '/move' && req.method === 'POST') {
          const { destinationId } = JSON.parse(bodyText);
          return sendJson(res, 200, { ...found, parentFolderId: destinationId });
        }
        if ((subAction === '/reply' || subAction === '/replyAll') && req.method === 'POST') {
          res.writeHead(202);
          res.end();
          return;
        }
        if ((subAction === '/createReply' || subAction === '/createReplyAll') && req.method === 'POST') {
          return sendJson(res, 201, { ...found, id: `reply-draft-${msgId}`, subject: `Re: ${found.subject}` });
        }
        if (subAction === '/attachments' && req.method === 'GET') {
          return sendJson(res, 200, {
            value: [
              { id: 'att-1', name: 'budget-q4.xlsx', contentType: 'application/vnd.ms-excel', size: 42000, isInline: false },
            ],
          });
        }
      }

      // /me/calendars
      if (graphPath === '/me/calendars' && req.method === 'GET') {
        return sendJson(res, 200, { value: acct.calendars });
      }

      // /me/calendarView
      if (
        (graphPath === '/me/calendarView' || /^\/me\/calendars\/[^/]+\/calendarView$/.test(graphPath)) &&
        req.method === 'GET'
      ) {
        return sendJson(res, 200, { value: acct.events });
      }

      // POST /me/events
      if (graphPath === '/me/events' && req.method === 'POST') {
        const body = JSON.parse(bodyText);
        return sendJson(res, 201, {
          id: 'ev-created-1',
          subject: body.subject,
          start: body.start,
          end: body.end,
          location: body.location,
          attendees: body.attendees || [],
          isOnlineMeeting: Boolean(body.isOnlineMeeting),
          onlineMeeting: body.isOnlineMeeting ? { joinUrl: 'https://teams.microsoft.com/new' } : null,
        });
      }

      // /me/events/{id}
      const evMatch = graphPath.match(/^\/me\/events\/([^/]+)(\/.*)?$/);
      if (evMatch) {
        const [, evId, subAction] = evMatch;
        const found = acct.events.find((e) => e.id === evId) || acct.events[0];
        if (!subAction && req.method === 'GET') return sendJson(res, 200, found);
        if (!subAction && req.method === 'PATCH') {
          return sendJson(res, 200, { ...found, ...JSON.parse(bodyText) });
        }
        if (!subAction && req.method === 'DELETE') {
          res.writeHead(204);
          res.end();
          return;
        }
        if (
          (subAction === '/accept' || subAction === '/tentativelyAccept' || subAction === '/decline') &&
          req.method === 'POST'
        ) {
          res.writeHead(202);
          res.end();
          return;
        }
      }

      // /me/contacts
      if (graphPath === '/me/contacts' && req.method === 'GET') {
        const search = url.searchParams.get('$search');
        let contacts = [...acct.contacts];
        if (search) {
          const term = search.replace(/^"|"$/g, '').toLowerCase();
          contacts = contacts.filter((c) =>
            `${c.displayName} ${c.companyName || ''}`.toLowerCase().includes(term)
          );
        }
        return sendJson(res, 200, { value: contacts });
      }
    }

    sendJson(res, 404, { error: { code: 'NotFound', message: `Unhandled mock route: ${req.method} ${url.pathname}` } });
  });

  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address();
  baseUrl = `http://127.0.0.1:${port}`;

  return {
    baseUrl,
    authBaseUrl: baseUrl,
    graphBaseUrl: `${baseUrl}/v1.0`,
    state,
    close: () => new Promise((resolve) => server.close(resolve)),
  };
}
