import { getGraphBaseUrl } from './constants.mjs';
import {
  debugLog,
  htmlToText,
  normalizeEmailList,
  parseTimestampMs,
  sleep,
} from './utils.mjs';

const MESSAGE_LIST_SELECT = [
  'id',
  'subject',
  'from',
  'toRecipients',
  'ccRecipients',
  'receivedDateTime',
  'sentDateTime',
  'isRead',
  'hasAttachments',
  'importance',
  'flag',
  'categories',
  'bodyPreview',
  'conversationId',
  'parentFolderId',
  'webLink',
].join(',');

const MESSAGE_DETAIL_SELECT = `${MESSAGE_LIST_SELECT},bccRecipients,replyTo,body,internetMessageId`;

const EVENT_SELECT = [
  'id',
  'subject',
  'start',
  'end',
  'isAllDay',
  'location',
  'organizer',
  'attendees',
  'isCancelled',
  'responseStatus',
  'showAs',
  'isOnlineMeeting',
  'onlineMeeting',
  'onlineMeetingUrl',
  'bodyPreview',
  'webLink',
  'type',
  'seriesMasterId',
].join(',');

const EVENT_DETAIL_SELECT = `${EVENT_SELECT},body,recurrence,categories,importance`;

const CONTACT_SELECT = [
  'id',
  'displayName',
  'givenName',
  'surname',
  'emailAddresses',
  'businessPhones',
  'mobilePhone',
  'companyName',
  'jobTitle',
  'department',
].join(',');

function formatRecipient(r) {
  if (!r?.emailAddress) return null;
  return {
    name: r.emailAddress.name || null,
    email: r.emailAddress.address || null,
  };
}

function toGraphRecipients(emails) {
  return normalizeEmailList(emails).map((address) => ({
    emailAddress: { address },
  }));
}

function toGraphAttendees(attendees) {
  if (!attendees) return [];
  if (typeof attendees === 'string') {
    return normalizeEmailList(attendees).map((address) => ({
      emailAddress: { address },
      type: 'required',
    }));
  }
  if (!Array.isArray(attendees)) return [];
  return attendees
    .map((entry) => {
      if (typeof entry === 'string') {
        const address = entry.trim();
        return address ? { emailAddress: { address }, type: 'required' } : null;
      }
      if (entry && typeof entry === 'object') {
        const address = (entry.email || entry.address || '').trim();
        if (!address) return null;
        return {
          emailAddress: {
            address,
            ...(entry.name ? { name: entry.name } : {}),
          },
          type: entry.type || (entry.optional ? 'optional' : 'required'),
        };
      }
      return null;
    })
    .filter(Boolean);
}

export function normalizeMessageSummary(msg) {
  return {
    id: msg.id,
    subject: msg.subject || '(no subject)',
    from: formatRecipient(msg.from),
    to: (msg.toRecipients || []).map(formatRecipient).filter(Boolean),
    cc: (msg.ccRecipients || []).map(formatRecipient).filter(Boolean),
    receivedDateTime: msg.receivedDateTime || msg.sentDateTime || null,
    isRead: Boolean(msg.isRead),
    hasAttachments: Boolean(msg.hasAttachments),
    importance: msg.importance || 'normal',
    flagStatus: msg.flag?.flagStatus || 'notFlagged',
    categories: msg.categories || [],
    bodyPreview: msg.bodyPreview || '',
    conversationId: msg.conversationId || null,
    parentFolderId: msg.parentFolderId || null,
    webLink: msg.webLink || null,
  };
}

export function normalizeEventSummary(ev) {
  return {
    id: ev.id,
    subject: ev.subject || '(no title)',
    start: ev.start || null,
    end: ev.end || null,
    isAllDay: Boolean(ev.isAllDay),
    location: ev.location?.displayName || null,
    organizer: formatRecipient(ev.organizer),
    attendees: (ev.attendees || []).map((a) => ({
      name: a.emailAddress?.name || null,
      email: a.emailAddress?.address || null,
      type: a.type || 'required',
      status: a.status?.response || 'none',
    })),
    isCancelled: Boolean(ev.isCancelled),
    responseStatus: ev.responseStatus?.response || null,
    showAs: ev.showAs || null,
    isOnlineMeeting: Boolean(ev.isOnlineMeeting),
    onlineMeetingUrl: ev.onlineMeeting?.joinUrl || ev.onlineMeetingUrl || null,
    bodyPreview: ev.bodyPreview || '',
    type: ev.type || null,
    webLink: ev.webLink || null,
  };
}

function escapeODataString(value) {
  return String(value).replace(/'/g, "''");
}

function formatSearchParam(query) {
  const escaped = String(query).replace(/\\/g, '\\\\').replace(/"/g, '\\"');
  return `"${escaped}"`;
}

export class GraphApiError extends Error {
  constructor(message, { status, code, account, details } = {}) {
    super(message);
    this.name = 'GraphApiError';
    this.status = status;
    this.code = code;
    this.account = account;
    this.details = details;
  }
}

export class GraphClient {
  constructor(options = {}) {
    this.oauth = options.oauth;
    this.env = options.env || process.env;
    this.graphBaseUrl = (options.graphBaseUrl || getGraphBaseUrl(this.env)).replace(/\/+$/, '');
    this.fetchImpl = options.fetchImpl || globalThis.fetch;
    this.maxRetries = options.maxRetries ?? 3;
    this.baseRetryDelayMs = options.baseRetryDelayMs ?? 500;
  }

  async request(alias, pathOrUrl, options = {}) {
    const {
      method = 'GET',
      query,
      headers = {},
      body,
      retryOn401 = true,
    } = options;

    let url;
    if (/^https?:\/\//i.test(pathOrUrl)) {
      url = new URL(pathOrUrl);
    } else {
      const normalizedPath = pathOrUrl.startsWith('/') ? pathOrUrl : `/${pathOrUrl}`;
      url = new URL(`${this.graphBaseUrl}${normalizedPath}`);
    }

    if (query) {
      for (const [k, v] of Object.entries(query)) {
        if (v !== undefined && v !== null && v !== '') {
          url.searchParams.set(k, String(v));
        }
      }
    }

    let forceRefresh = false;
    let refreshedOnce = false;

    for (let attempt = 0; attempt <= this.maxRetries; attempt++) {
      const accessToken = await this.oauth.getValidAccessToken(alias, { forceRefresh });
      forceRefresh = false;

      const reqHeaders = {
        Authorization: `Bearer ${accessToken}`,
        Accept: 'application/json',
        ...headers,
      };

      let payload;
      if (body !== undefined) {
        reqHeaders['Content-Type'] = 'application/json';
        payload = JSON.stringify(body);
      }

      const res = await this.fetchImpl(url.toString(), {
        method,
        headers: reqHeaders,
        body: payload,
      });

      if (res.status === 401 && retryOn401 && !refreshedOnce) {
        debugLog(`Graph 401 for "${alias}", forcing token refresh and retrying once.`);
        refreshedOnce = true;
        forceRefresh = true;
        continue;
      }

      if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < this.maxRetries) {
        const retryAfterHeader = res.headers?.get?.('retry-after');
        let delayMs = this.baseRetryDelayMs * 2 ** attempt;
        if (retryAfterHeader) {
          const parsedSec = Number(retryAfterHeader);
          if (Number.isFinite(parsedSec) && parsedSec >= 0) {
            delayMs = parsedSec * 1000;
          }
        }
        debugLog(`Graph HTTP ${res.status} for "${alias}", retrying in ${delayMs}ms`);
        await sleep(delayMs);
        continue;
      }

      if (res.status === 202 || res.status === 204) {
        return null;
      }

      const text = await res.text();
      let data = null;
      if (text) {
        try {
          data = JSON.parse(text);
        } catch {
          data = { raw: text };
        }
      }

      if (!res.ok) {
        const errCode = data?.error?.code || `HTTP_${res.status}`;
        const errMsg =
          data?.error?.message ||
          (typeof data?.raw === 'string' && data.raw) ||
          `Microsoft Graph request failed with HTTP ${res.status}`;
        throw new GraphApiError(`Graph API error [${errCode}] (${res.status}): ${errMsg}`, {
          status: res.status,
          code: errCode,
          account: alias,
          details: data?.error || data,
        });
      }

      return data;
    }

    throw new GraphApiError('Microsoft Graph request exhausted retries.', { account: alias });
  }

  async paginate(alias, initialPath, options = {}) {
    const limit = Math.max(1, Math.min(Number(options.limit) || 25, 500));
    const pageSize = Math.min(limit, Number(options.pageSize) || 50);
    const items = [];

    let nextUrl = initialPath;
    let firstPage = true;

    while (nextUrl && items.length < limit) {
      const page = await this.request(alias, nextUrl, {
        headers: options.headers,
        query: firstPage ? { ...options.query, $top: pageSize } : undefined,
      });
      firstPage = false;
      const values = Array.isArray(page?.value) ? page.value : [];
      items.push(...values);
      nextUrl = page?.['@odata.nextLink'] || null;
    }

    return items.slice(0, limit);
  }

  // ---------------------------------------------------------------------------
  // Profile
  // ---------------------------------------------------------------------------

  async getProfile(alias) {
    return this.request(alias, '/me', {
      query: {
        $select: 'id,displayName,mail,userPrincipalName,jobTitle,officeLocation,preferredLanguage',
      },
    });
  }

  // ---------------------------------------------------------------------------
  // Mail
  // ---------------------------------------------------------------------------

  async listFolders(alias, { limit = 50 } = {}) {
    const raw = await this.paginate(alias, '/me/mailFolders', {
      limit,
      query: {
        $select: 'id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount',
      },
    });
    return raw.map((f) => ({
      id: f.id,
      displayName: f.displayName,
      unreadItemCount: f.unreadItemCount ?? 0,
      totalItemCount: f.totalItemCount ?? 0,
      childFolderCount: f.childFolderCount ?? 0,
      parentFolderId: f.parentFolderId || null,
    }));
  }

  async listMessages(alias, options = {}) {
    const {
      folder = 'inbox',
      limit = 20,
      unreadOnly = false,
      from,
      hasAttachments,
      filter,
    } = options;

    const basePath =
      folder && String(folder).toLowerCase() !== 'all'
        ? `/me/mailFolders/${encodeURIComponent(folder)}/messages`
        : '/me/messages';

    const filters = [];
    if (unreadOnly) filters.push('isRead eq false');
    if (hasAttachments === true) filters.push('hasAttachments eq true');
    if (from) {
      filters.push(`from/emailAddress/address eq '${escapeODataString(from)}'`);
    }
    if (filter) filters.push(`(${filter})`);

    const query = {
      $select: MESSAGE_LIST_SELECT,
      $orderby: 'receivedDateTime desc',
    };
    if (filters.length) {
      query.$filter = filters.join(' and ');
    }

    const raw = await this.paginate(alias, basePath, { limit, query });
    return raw.map(normalizeMessageSummary);
  }

  async searchMessages(alias, options = {}) {
    const { query: searchQuery, folder, limit = 20 } = options;
    if (!searchQuery || !String(searchQuery).trim()) {
      throw new Error('searchMessages requires a non-empty query.');
    }

    const basePath =
      folder && String(folder).toLowerCase() !== 'all'
        ? `/me/mailFolders/${encodeURIComponent(folder)}/messages`
        : '/me/messages';

    // Microsoft Graph forbids combining $search with $orderby; sort locally instead.
    const raw = await this.paginate(alias, basePath, {
      limit,
      headers: { ConsistencyLevel: 'eventual' },
      query: {
        $search: formatSearchParam(searchQuery),
        $select: MESSAGE_LIST_SELECT,
      },
    });

    return raw
      .map(normalizeMessageSummary)
      .sort((a, b) => parseTimestampMs(b.receivedDateTime) - parseTimestampMs(a.receivedDateTime));
  }

  async getMessage(alias, messageId, { format = 'text', maxBodyChars = 50000 } = {}) {
    if (!messageId) throw new Error('messageId is required.');
    const msg = await this.request(alias, `/me/messages/${encodeURIComponent(messageId)}`, {
      query: { $select: MESSAGE_DETAIL_SELECT },
    });

    const summary = normalizeMessageSummary(msg);
    const rawContent = msg.body?.content || '';
    const contentType = (msg.body?.contentType || 'text').toLowerCase();
    let bodyText = contentType === 'html' ? htmlToText(rawContent) : rawContent;
    if (maxBodyChars && bodyText.length > maxBodyChars) {
      bodyText = `${bodyText.slice(0, maxBodyChars)}\n...[truncated]`;
    }

    const result = {
      ...summary,
      bcc: (msg.bccRecipients || []).map(formatRecipient).filter(Boolean),
      replyTo: (msg.replyTo || []).map(formatRecipient).filter(Boolean),
      internetMessageId: msg.internetMessageId || null,
      bodyContentType: contentType,
      body: format === 'html' ? rawContent : bodyText,
    };

    if (format === 'both') {
      result.bodyText = bodyText;
      result.bodyHtml = rawContent;
    }

    return result;
  }

  async listAttachments(alias, messageId) {
    if (!messageId) throw new Error('messageId is required.');
    const raw = await this.paginate(
      alias,
      `/me/messages/${encodeURIComponent(messageId)}/attachments`,
      {
        limit: 100,
        query: { $select: 'id,name,contentType,size,isInline,lastModifiedDateTime' },
      }
    );
    return raw.map((a) => ({
      id: a.id,
      name: a.name,
      contentType: a.contentType || null,
      size: a.size ?? 0,
      isInline: Boolean(a.isInline),
      lastModifiedDateTime: a.lastModifiedDateTime || null,
    }));
  }

  async sendMail(alias, options = {}) {
    const to = toGraphRecipients(options.to);
    if (!to.length) {
      throw new Error('At least one recipient in "to" is required to send mail.');
    }
    if (!options.subject && !options.body) {
      throw new Error('Either "subject" or "body" must be provided.');
    }

    const bodyType = (options.bodyType || 'text').toLowerCase() === 'html' ? 'HTML' : 'Text';
    const message = {
      subject: options.subject || '',
      body: {
        contentType: bodyType,
        content: options.body || '',
      },
      toRecipients: to,
    };

    const cc = toGraphRecipients(options.cc);
    const bcc = toGraphRecipients(options.bcc);
    if (cc.length) message.ccRecipients = cc;
    if (bcc.length) message.bccRecipients = bcc;

    await this.request(alias, '/me/sendMail', {
      method: 'POST',
      body: {
        message,
        saveToSentItems: options.saveToSentItems !== false,
      },
    });

    return {
      sent: true,
      to: to.map((r) => r.emailAddress.address),
      cc: cc.map((r) => r.emailAddress.address),
      bcc: bcc.map((r) => r.emailAddress.address),
      subject: message.subject,
    };
  }

  async createDraft(alias, options = {}) {
    const bodyType = (options.bodyType || 'text').toLowerCase() === 'html' ? 'HTML' : 'Text';
    const payload = {
      subject: options.subject || '',
      body: {
        contentType: bodyType,
        content: options.body || '',
      },
    };
    const to = toGraphRecipients(options.to);
    const cc = toGraphRecipients(options.cc);
    const bcc = toGraphRecipients(options.bcc);
    if (to.length) payload.toRecipients = to;
    if (cc.length) payload.ccRecipients = cc;
    if (bcc.length) payload.bccRecipients = bcc;

    const created = await this.request(alias, '/me/messages', {
      method: 'POST',
      body: payload,
    });
    return normalizeMessageSummary(created);
  }

  async replyMessage(alias, messageId, options = {}) {
    if (!messageId) throw new Error('messageId is required.');
    const replyAll = Boolean(options.replyAll);
    const asDraft = Boolean(options.asDraft);
    const action = asDraft
      ? replyAll
        ? 'createReplyAll'
        : 'createReply'
      : replyAll
        ? 'replyAll'
        : 'reply';

    const payload = {
      comment: options.comment || options.body || '',
    };

    const res = await this.request(
      alias,
      `/me/messages/${encodeURIComponent(messageId)}/${action}`,
      {
        method: 'POST',
        body: payload,
      }
    );

    if (asDraft && res) {
      return { drafted: true, replyAll, draft: normalizeMessageSummary(res) };
    }
    return { sent: true, replyAll, inReplyTo: messageId };
  }

  async updateMessage(alias, messageId, options = {}) {
    if (!messageId) throw new Error('messageId is required.');
    const patch = {};
    if (options.isRead !== undefined) patch.isRead = Boolean(options.isRead);
    if (options.flagStatus) patch.flag = { flagStatus: options.flagStatus };
    if (Array.isArray(options.categories)) patch.categories = options.categories;

    let updated = null;
    if (Object.keys(patch).length > 0) {
      updated = await this.request(alias, `/me/messages/${encodeURIComponent(messageId)}`, {
        method: 'PATCH',
        body: patch,
      });
    }

    if (options.moveToFolder) {
      updated = await this.request(alias, `/me/messages/${encodeURIComponent(messageId)}/move`, {
        method: 'POST',
        body: { destinationId: options.moveToFolder },
      });
    }

    if (!updated) {
      throw new Error(
        'Provide at least one update field: isRead, flagStatus, categories, or moveToFolder.'
      );
    }

    return normalizeMessageSummary(updated);
  }

  async deleteMessage(alias, messageId, { permanent = false } = {}) {
    if (!messageId) throw new Error('messageId is required.');
    if (permanent) {
      await this.request(alias, `/me/messages/${encodeURIComponent(messageId)}`, {
        method: 'DELETE',
      });
      return { deleted: true, permanent: true, messageId };
    }

    const moved = await this.request(alias, `/me/messages/${encodeURIComponent(messageId)}/move`, {
      method: 'POST',
      body: { destinationId: 'deleteditems' },
    });
    return {
      deleted: true,
      permanent: false,
      movedTo: 'deleteditems',
      messageId: moved?.id || messageId,
    };
  }

  // ---------------------------------------------------------------------------
  // Calendar
  // ---------------------------------------------------------------------------

  async listCalendars(alias, { limit = 50 } = {}) {
    const raw = await this.paginate(alias, '/me/calendars', {
      limit,
      query: {
        $select: 'id,name,color,isDefaultCalendar,canEdit,canShare,owner',
      },
    });
    return raw.map((c) => ({
      id: c.id,
      name: c.name,
      color: c.color || null,
      isDefaultCalendar: Boolean(c.isDefaultCalendar),
      canEdit: Boolean(c.canEdit),
      owner: c.owner?.address || null,
    }));
  }

  async listEvents(alias, options = {}) {
    const now = new Date();
    const startDateTime = options.startDateTime || now.toISOString();
    const endDateTime =
      options.endDateTime ||
      new Date(
        parseTimestampMs(startDateTime) + (Number(options.days) || 7) * 24 * 60 * 60 * 1000
      ).toISOString();
    const timeZone = options.timeZone || 'UTC';
    const limit = Number(options.limit) || 50;

    const basePath = options.calendarId
      ? `/me/calendars/${encodeURIComponent(options.calendarId)}/calendarView`
      : '/me/calendarView';

    const raw = await this.paginate(alias, basePath, {
      limit,
      headers: {
        Prefer: `outlook.timezone="${timeZone}"`,
      },
      query: {
        startDateTime,
        endDateTime,
        $select: EVENT_SELECT,
        $orderby: 'start/dateTime asc',
      },
    });

    return raw.map(normalizeEventSummary);
  }

  async searchEvents(alias, options = {}) {
    const { query: keyword } = options;
    if (!keyword || !String(keyword).trim()) {
      throw new Error('searchEvents requires a non-empty query.');
    }

    const now = Date.now();
    const startDateTime =
      options.startDateTime || new Date(now - 30 * 24 * 60 * 60 * 1000).toISOString();
    const endDateTime =
      options.endDateTime || new Date(now + 90 * 24 * 60 * 60 * 1000).toISOString();

    // Fetch via calendarView so recurring event instances are searchable too.
    const events = await this.listEvents(alias, {
      startDateTime,
      endDateTime,
      timeZone: options.timeZone || 'UTC',
      calendarId: options.calendarId,
      limit: Math.max(100, Number(options.limit) || 50),
    });

    const needle = String(keyword).trim().toLowerCase();
    const matched = events.filter((ev) => {
      const haystack = [
        ev.subject,
        ev.location,
        ev.bodyPreview,
        ev.organizer?.name,
        ev.organizer?.email,
        ...(ev.attendees || []).flatMap((a) => [a.name, a.email]),
      ]
        .filter(Boolean)
        .join(' ')
        .toLowerCase();
      return haystack.includes(needle);
    });

    return matched.slice(0, Number(options.limit) || 50);
  }

  async getEvent(alias, eventId, { timeZone = 'UTC', format = 'text' } = {}) {
    if (!eventId) throw new Error('eventId is required.');
    const ev = await this.request(alias, `/me/events/${encodeURIComponent(eventId)}`, {
      headers: { Prefer: `outlook.timezone="${timeZone}"` },
      query: { $select: EVENT_DETAIL_SELECT },
    });

    const summary = normalizeEventSummary(ev);
    const rawBody = ev.body?.content || '';
    const contentType = (ev.body?.contentType || 'text').toLowerCase();
    return {
      ...summary,
      bodyContentType: contentType,
      body: format === 'html' ? rawBody : contentType === 'html' ? htmlToText(rawBody) : rawBody,
      recurrence: ev.recurrence || null,
      categories: ev.categories || [],
      importance: ev.importance || 'normal',
    };
  }

  async createEvent(alias, options = {}) {
    if (!options.subject) throw new Error('Event "subject" is required.');
    if (!options.start || !options.end) {
      throw new Error('Event "start" and "end" ISO date-times are required.');
    }

    const timeZone = options.timeZone || 'UTC';
    const bodyType = (options.bodyType || 'text').toLowerCase() === 'html' ? 'HTML' : 'Text';

    const payload = {
      subject: options.subject,
      start: { dateTime: options.start, timeZone },
      end: { dateTime: options.end, timeZone },
      isAllDay: Boolean(options.isAllDay),
    };

    if (options.body) {
      payload.body = { contentType: bodyType, content: options.body };
    }
    if (options.location) {
      payload.location = { displayName: options.location };
    }
    const attendees = toGraphAttendees(options.attendees);
    if (attendees.length) {
      payload.attendees = attendees;
    }
    if (options.isOnlineMeeting) {
      payload.isOnlineMeeting = true;
      payload.onlineMeetingProvider = options.onlineMeetingProvider || 'teamsForBusiness';
    }

    const basePath = options.calendarId
      ? `/me/calendars/${encodeURIComponent(options.calendarId)}/events`
      : '/me/events';

    const created = await this.request(alias, basePath, {
      method: 'POST',
      body: payload,
    });
    return normalizeEventSummary(created);
  }

  async updateEvent(alias, eventId, options = {}) {
    if (!eventId) throw new Error('eventId is required.');
    const timeZone = options.timeZone || 'UTC';
    const patch = {};

    if (options.subject !== undefined) patch.subject = options.subject;
    if (options.start !== undefined) patch.start = { dateTime: options.start, timeZone };
    if (options.end !== undefined) patch.end = { dateTime: options.end, timeZone };
    if (options.isAllDay !== undefined) patch.isAllDay = Boolean(options.isAllDay);
    if (options.location !== undefined) patch.location = { displayName: options.location };
    if (options.body !== undefined) {
      const bodyType = (options.bodyType || 'text').toLowerCase() === 'html' ? 'HTML' : 'Text';
      patch.body = { contentType: bodyType, content: options.body };
    }
    if (options.attendees !== undefined) {
      patch.attendees = toGraphAttendees(options.attendees);
    }

    if (Object.keys(patch).length === 0) {
      throw new Error('Provide at least one event field to update.');
    }

    const updated = await this.request(alias, `/me/events/${encodeURIComponent(eventId)}`, {
      method: 'PATCH',
      body: patch,
    });
    return normalizeEventSummary(updated);
  }

  async respondEvent(alias, eventId, options = {}) {
    if (!eventId) throw new Error('eventId is required.');
    const responseMap = {
      accept: 'accept',
      accepted: 'accept',
      tentative: 'tentativelyAccept',
      tentativelyaccept: 'tentativelyAccept',
      decline: 'decline',
      declined: 'decline',
    };
    const action = responseMap[String(options.response || '').toLowerCase()];
    if (!action) {
      throw new Error('response must be one of: "accept", "tentative", or "decline".');
    }

    await this.request(alias, `/me/events/${encodeURIComponent(eventId)}/${action}`, {
      method: 'POST',
      body: {
        comment: options.comment || '',
        sendResponse: options.sendResponse !== false,
      },
    });
    return { responded: true, eventId, action };
  }

  async deleteEvent(alias, eventId) {
    if (!eventId) throw new Error('eventId is required.');
    await this.request(alias, `/me/events/${encodeURIComponent(eventId)}`, {
      method: 'DELETE',
    });
    return { deleted: true, eventId };
  }

  // ---------------------------------------------------------------------------
  // Contacts
  // ---------------------------------------------------------------------------

  async listContacts(alias, options = {}) {
    const limit = Number(options.limit) || 25;
    const headers = {};
    const query = { $select: CONTACT_SELECT };

    if (options.search && String(options.search).trim()) {
      headers.ConsistencyLevel = 'eventual';
      query.$search = formatSearchParam(options.search);
    } else {
      query.$orderby = 'displayName asc';
    }

    const raw = await this.paginate(alias, '/me/contacts', { limit, headers, query });
    return raw.map((c) => ({
      id: c.id,
      displayName: c.displayName || null,
      givenName: c.givenName || null,
      surname: c.surname || null,
      emails: (c.emailAddresses || []).map((e) => e.address).filter(Boolean),
      phones: [...(c.businessPhones || []), ...(c.mobilePhone ? [c.mobilePhone] : [])],
      companyName: c.companyName || null,
      jobTitle: c.jobTitle || null,
      department: c.department || null,
    }));
  }
}
