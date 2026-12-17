import { DEFAULT_FANOUT_CONCURRENCY } from './constants.mjs';
import { mapWithConcurrency, parseTimestampMs } from './utils.mjs';

function tagItem(item, account) {
  return {
    ...item,
    _account: account.alias,
    _accountEmail: account.email || account.userPrincipalName || null,
  };
}

/**
 * Multi-account coordinator that fans out read/search queries across one,
 * several, or "all" connected Outlook/Microsoft 365 accounts concurrently,
 * tags every item with _account/_accountEmail, merges & sorts deterministically,
 * and preserves partial results when individual accounts fail.
 */
export class MultiAccountService {
  constructor({ store, oauth, graph, concurrency = DEFAULT_FANOUT_CONCURRENCY }) {
    this.store = store;
    this.oauth = oauth;
    this.graph = graph;
    this.concurrency = concurrency;
  }

  _requireSingleAccount(accountSpec) {
    const [target] = this.store.resolveTargets(accountSpec, { allowMultiple: false });
    return target;
  }

  async _fanOut(accountSpec, worker, { sortFn, limit } = {}) {
    const targets = this.store.resolveTargets(accountSpec, { allowMultiple: true });
    const items = [];
    const errors = [];
    const perAccountCounts = {};

    const outcomes = await mapWithConcurrency(targets, this.concurrency, async (account) => {
      try {
        const result = await worker(account);
        return { ok: true, account, result };
      } catch (err) {
        return { ok: false, account, error: err };
      }
    });

    for (const outcome of outcomes) {
      const { account } = outcome;
      if (outcome.ok) {
        const list = Array.isArray(outcome.result) ? outcome.result : [outcome.result];
        perAccountCounts[account.alias] = list.length;
        for (const entry of list) {
          items.push(tagItem(entry, account));
        }
      } else {
        perAccountCounts[account.alias] = 0;
        errors.push({
          account: account.alias,
          email: account.email || account.userPrincipalName || null,
          code: outcome.error?.code || null,
          status: outcome.error?.status || null,
          error: outcome.error?.message || String(outcome.error),
        });
      }
    }

    if (sortFn) {
      items.sort(sortFn);
    }

    const totalBeforeLimit = items.length;
    const sliced = limit && limit > 0 ? items.slice(0, limit) : items;

    return {
      accountsQueried: targets.map((a) => a.alias),
      totalReturned: sliced.length,
      totalMatched: totalBeforeLimit,
      perAccountCounts,
      items: sliced,
      errors,
    };
  }

  // ---------------------------------------------------------------------------
  // Cross-account read & search operations (support account: "all" | "a,b" | "a")
  // ---------------------------------------------------------------------------

  async getProfile({ account } = {}) {
    return this._fanOut(account, (acc) => this.graph.getProfile(acc.alias));
  }

  async listFolders({ account, limit = 50 } = {}) {
    return this._fanOut(
      account,
      (acc) => this.graph.listFolders(acc.alias, { limit }),
      {
        sortFn: (a, b) =>
          a._account.localeCompare(b._account) ||
          (a.displayName || '').localeCompare(b.displayName || ''),
      }
    );
  }

  async listMessages({
    account,
    folder = 'inbox',
    limit = 25,
    perAccountLimit,
    unreadOnly = false,
    from,
    hasAttachments,
    filter,
  } = {}) {
    const fetchPerAccount = perAccountLimit || limit;
    return this._fanOut(
      account,
      (acc) =>
        this.graph.listMessages(acc.alias, {
          folder,
          limit: fetchPerAccount,
          unreadOnly,
          from,
          hasAttachments,
          filter,
        }),
      {
        sortFn: (a, b) =>
          parseTimestampMs(b.receivedDateTime) - parseTimestampMs(a.receivedDateTime),
        limit,
      }
    );
  }

  async searchMessages({ account, query, folder, limit = 25, perAccountLimit } = {}) {
    const fetchPerAccount = perAccountLimit || limit;
    return this._fanOut(
      account,
      (acc) =>
        this.graph.searchMessages(acc.alias, {
          query,
          folder,
          limit: fetchPerAccount,
        }),
      {
        sortFn: (a, b) =>
          parseTimestampMs(b.receivedDateTime) - parseTimestampMs(a.receivedDateTime),
        limit,
      }
    );
  }

  async listCalendars({ account, limit = 50 } = {}) {
    return this._fanOut(
      account,
      (acc) => this.graph.listCalendars(acc.alias, { limit }),
      {
        sortFn: (a, b) =>
          a._account.localeCompare(b._account) || (a.name || '').localeCompare(b.name || ''),
      }
    );
  }

  async listEvents({
    account,
    startDateTime,
    endDateTime,
    days = 7,
    timeZone = 'UTC',
    calendarId,
    limit = 50,
    perAccountLimit,
  } = {}) {
    const fetchPerAccount = perAccountLimit || limit;
    return this._fanOut(
      account,
      (acc) =>
        this.graph.listEvents(acc.alias, {
          startDateTime,
          endDateTime,
          days,
          timeZone,
          calendarId,
          limit: fetchPerAccount,
        }),
      {
        sortFn: (a, b) =>
          parseTimestampMs(a.start?.dateTime, a.start?.timeZone) -
          parseTimestampMs(b.start?.dateTime, b.start?.timeZone),
        limit,
      }
    );
  }

  async searchEvents({
    account,
    query,
    startDateTime,
    endDateTime,
    timeZone = 'UTC',
    calendarId,
    limit = 50,
    perAccountLimit,
  } = {}) {
    const fetchPerAccount = perAccountLimit || limit;
    return this._fanOut(
      account,
      (acc) =>
        this.graph.searchEvents(acc.alias, {
          query,
          startDateTime,
          endDateTime,
          timeZone,
          calendarId,
          limit: fetchPerAccount,
        }),
      {
        sortFn: (a, b) =>
          parseTimestampMs(a.start?.dateTime, a.start?.timeZone) -
          parseTimestampMs(b.start?.dateTime, b.start?.timeZone),
        limit,
      }
    );
  }

  async listContacts({ account, search, limit = 25, perAccountLimit } = {}) {
    const fetchPerAccount = perAccountLimit || limit;
    return this._fanOut(
      account,
      (acc) => this.graph.listContacts(acc.alias, { search, limit: fetchPerAccount }),
      {
        sortFn: (a, b) => (a.displayName || '').localeCompare(b.displayName || ''),
        limit,
      }
    );
  }

  // ---------------------------------------------------------------------------
  // Single-account item reads & write operations (never "all")
  // ---------------------------------------------------------------------------

  async getMessage({ account, messageId, format = 'text', maxBodyChars = 50000 }) {
    const target = this._requireSingleAccount(account);
    const msg = await this.graph.getMessage(target.alias, messageId, { format, maxBodyChars });
    return tagItem(msg, target);
  }

  async listAttachments({ account, messageId }) {
    const target = this._requireSingleAccount(account);
    const attachments = await this.graph.listAttachments(target.alias, messageId);
    return {
      _account: target.alias,
      _accountEmail: target.email || target.userPrincipalName || null,
      messageId,
      attachments,
    };
  }

  async sendMail({ account, ...options }) {
    const target = this._requireSingleAccount(account);
    const result = await this.graph.sendMail(target.alias, options);
    return tagItem(result, target);
  }

  async createDraft({ account, ...options }) {
    const target = this._requireSingleAccount(account);
    const draft = await this.graph.createDraft(target.alias, options);
    return tagItem(draft, target);
  }

  async replyMessage({ account, messageId, ...options }) {
    const target = this._requireSingleAccount(account);
    const result = await this.graph.replyMessage(target.alias, messageId, options);
    return tagItem(result, target);
  }

  async updateMessage({ account, messageId, ...options }) {
    const target = this._requireSingleAccount(account);
    const result = await this.graph.updateMessage(target.alias, messageId, options);
    return tagItem(result, target);
  }

  async deleteMessage({ account, messageId, permanent = false }) {
    const target = this._requireSingleAccount(account);
    const result = await this.graph.deleteMessage(target.alias, messageId, { permanent });
    return tagItem(result, target);
  }

  async getEvent({ account, eventId, timeZone = 'UTC', format = 'text' }) {
    const target = this._requireSingleAccount(account);
    const ev = await this.graph.getEvent(target.alias, eventId, { timeZone, format });
    return tagItem(ev, target);
  }

  async createEvent({ account, ...options }) {
    const target = this._requireSingleAccount(account);
    const ev = await this.graph.createEvent(target.alias, options);
    return tagItem(ev, target);
  }

  async updateEvent({ account, eventId, ...options }) {
    const target = this._requireSingleAccount(account);
    const ev = await this.graph.updateEvent(target.alias, eventId, options);
    return tagItem(ev, target);
  }

  async respondEvent({ account, eventId, ...options }) {
    const target = this._requireSingleAccount(account);
    const res = await this.graph.respondEvent(target.alias, eventId, options);
    return tagItem(res, target);
  }

  async deleteEvent({ account, eventId }) {
    const target = this._requireSingleAccount(account);
    const res = await this.graph.deleteEvent(target.alias, eventId);
    return tagItem(res, target);
  }
}
