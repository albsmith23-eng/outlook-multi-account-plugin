import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { createPluginRuntime } from '../src/index.mjs';
import { makeTempDir, startMockMicrosoftServer } from './helpers/mock-servers.mjs';

function seedThreeAccounts(store) {
  const future = Date.now() + 3600_000;
  store.saveAccount('work', {
    clientId: 'cid-1',
    tenantId: 'common',
    email: 'alex@contoso.com',
    displayName: 'Alex Work',
    accessToken: 'tok-work',
    refreshToken: 'ref-tok-work',
    expiresAt: future,
  });
  store.saveAccount('personal', {
    clientId: 'cid-1',
    tenantId: 'consumers',
    email: 'alex.personal@outlook.com',
    displayName: 'Alex Personal',
    accessToken: 'tok-personal',
    refreshToken: 'ref-tok-personal',
    expiresAt: future,
  });
  store.saveAccount('consulting', {
    clientId: 'cid-1',
    tenantId: 'tenant-consulting',
    email: 'alex@advisory.example',
    displayName: 'Alex Consulting',
    accessToken: 'tok-consulting',
    refreshToken: 'ref-tok-consulting',
    expiresAt: future,
  });
}

test('Cross-account "all" mail list, KQL search, calendarView, and contacts merge and sort deterministically', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer();
  try {
    const { store, service } = createPluginRuntime({
      configDir: dir,
      authBaseUrl: mock.authBaseUrl,
      graphBaseUrl: mock.graphBaseUrl,
      baseRetryDelayMs: 5,
    });
    seedThreeAccounts(store);

    // 1. Unified unread inbox across "all" accounts (sorted newest-first!)
    const unread = await service.listMessages({ account: 'all', unreadOnly: true, limit: 10 });
    assert.deepEqual(unread.accountsQueried, ['consulting', 'personal', 'work']);
    assert.equal(unread.errors.length, 0);
    assert.equal(unread.items.length, 3);
    assert.deepEqual(
      unread.items.map((m) => [m._account, m.id]),
      [
        ['personal', 'p-msg-1'], // 20:15Z
        ['consulting', 'c-msg-1'], // 19:00Z
        ['work', 'w-msg-1'], // 18:00Z
      ]
    );
    assert.equal(unread.items[0]._accountEmail, 'alex.personal@outlook.com');

    // 2. Cross-account $search (verifies ConsistencyLevel: eventual and no $orderby with $search)
    const search = await service.searchMessages({ account: 'all', query: 'budget', limit: 10 });
    assert.equal(search.errors.length, 0);
    assert.equal(search.items.length, 3);
    assert.deepEqual(
      search.items.map((m) => m.id),
      ['p-msg-1', 'c-msg-1', 'w-msg-1']
    );

    // 3. Cross-account calendarView sorted chronologically ascending
    const events = await service.listEvents({
      account: 'all',
      startDateTime: '2026-12-18T00:00:00Z',
      endDateTime: '2026-12-19T00:00:00Z',
      timeZone: 'UTC',
    });
    assert.equal(events.errors.length, 0);
    assert.deepEqual(
      events.items.map((e) => [e._account, e.subject]),
      [
        ['personal', 'Dentist Appointment'], // 10:00
        ['consulting', 'Client Roadmap Check-in'], // 13:30
        ['work', 'Architecture Review'], // 16:00
      ]
    );

    // 4. Cross-account calendar search
    const calSearch = await service.searchEvents({ account: 'all', query: 'roadmap' });
    assert.equal(calSearch.items.length, 2);
    assert.deepEqual(
      calSearch.items.map((e) => e._account),
      ['consulting', 'work']
    );

    // 5. Cross-account contacts
    const contacts = await service.listContacts({ account: 'all' });
    assert.equal(contacts.items.length, 3);

    // 6. Global limit across merged results
    const limited = await service.listMessages({ account: 'all', limit: 2 });
    assert.equal(limited.totalReturned, 2);
    assert.equal(limited.totalMatched, 4);
  } finally {
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('Cross-account "all" query isolates partial failures and still returns healthy accounts', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer();
  try {
    const { store, service } = createPluginRuntime({
      configDir: dir,
      authBaseUrl: mock.authBaseUrl,
      graphBaseUrl: mock.graphBaseUrl,
    });
    seedThreeAccounts(store);
    // Corrupt consulting account with a token that triggers 403
    store.updateTokens('consulting', { accessToken: 'tok-broken' });

    const result = await service.listMessages({ account: 'all', unreadOnly: true });
    assert.equal(result.items.length, 2);
    assert.deepEqual(
      result.items.map((m) => m._account),
      ['personal', 'work']
    );
    assert.equal(result.errors.length, 1);
    assert.equal(result.errors[0].account, 'consulting');
    assert.equal(result.errors[0].status, 403);
    assert.equal(result.errors[0].code, 'ErrorAccessDenied');
  } finally {
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('GraphClient handles 429 Retry-After, 401 forced refresh-and-retry, @odata.nextLink pagination, and writes', async () => {
  const dir = makeTempDir();
  const mock = await startMockMicrosoftServer({
    fail429OncePath: '/me/mailFolders/inbox/messages',
    paginateWorkMessages: true,
  });
  try {
    const { store, service } = createPluginRuntime({
      configDir: dir,
      authBaseUrl: mock.authBaseUrl,
      graphBaseUrl: mock.graphBaseUrl,
      baseRetryDelayMs: 5,
    });
    store.saveAccount('work', {
      clientId: 'cid-1',
      tenantId: 'common',
      email: 'alex@contoso.com',
      // Triggers 401 first, forcing OAuth refresh to tok-work, then hits 429 once, then paginates 2 pages!
      accessToken: 'tok-stale-once',
      refreshToken: 'ref-tok-work',
      expiresAt: Date.now() + 3600_000,
    });

    const list = await service.listMessages({ account: 'work', limit: 10 });
    assert.equal(list.items.length, 2);
    assert.equal(mock.state.refreshCallsByToken.get('ref-tok-work'), 1);

    // Read full message with HTML-to-text conversion
    const full = await service.getMessage({ account: 'work', messageId: 'w-msg-1', format: 'text' });
    assert.equal(full._account, 'work');
    assert.match(full.body, /Please review the Q4 budget\./);
    assert.equal(full.body.includes('<b>'), false);

    // Attachments, send, draft, reply, update, delete
    const atts = await service.listAttachments({ account: 'work', messageId: 'w-msg-1' });
    assert.equal(atts.attachments[0].name, 'budget-q4.xlsx');

    const sent = await service.sendMail({
      account: 'work',
      to: 'sam@contoso.com',
      subject: 'Hello',
      body: 'World',
    });
    assert.equal(sent.sent, true);

    const draft = await service.createDraft({ account: 'work', subject: 'Draft 1', body: 'WIP' });
    assert.equal(draft.id, 'draft-created-1');

    const replyDraft = await service.replyMessage({
      account: 'work',
      messageId: 'w-msg-1',
      comment: 'Looks good',
      asDraft: true,
    });
    assert.equal(replyDraft.drafted, true);

    const updated = await service.updateMessage({
      account: 'work',
      messageId: 'w-msg-1',
      isRead: true,
      moveToFolder: 'archive',
    });
    assert.equal(updated.parentFolderId, 'archive');

    const softDel = await service.deleteMessage({ account: 'work', messageId: 'w-msg-1' });
    assert.equal(softDel.movedTo, 'deleteditems');

    // Calendar create, update, respond, delete
    const createdEv = await service.createEvent({
      account: 'work',
      subject: 'Sync',
      start: '2026-12-20T10:00:00',
      end: '2026-12-20T10:30:00',
      isOnlineMeeting: true,
    });
    assert.equal(createdEv.id, 'ev-created-1');
    assert.ok(createdEv.onlineMeetingUrl);

    const rsvp = await service.respondEvent({
      account: 'work',
      eventId: 'w-ev-1',
      response: 'accept',
      comment: 'See you there',
    });
    assert.equal(rsvp.action, 'accept');

    const delEv = await service.deleteEvent({ account: 'work', eventId: 'w-ev-1' });
    assert.equal(delEv.deleted, true);
  } finally {
    await mock.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
