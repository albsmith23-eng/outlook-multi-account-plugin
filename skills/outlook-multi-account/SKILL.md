---
name: outlook-multi-account
description: >-
  Manage and query unlimited Outlook.com and Microsoft 365 accounts via
  Microsoft Graph v1.0 using OAuth 2.0 Device Code or PKCE (with
  prompt=select_account). Use when the user wants to connect multiple Outlook or
  Microsoft 365 mailboxes/calendars, check unread email, search messages or
  events across one or all accounts, read/draft/reply/send emails, manage mail
  folders, or inspect/create/update/respond to calendar events and contacts.
---

# Outlook & Microsoft 365 Multi-Account Workflow

Use the `outlook-multi-account` MCP tools (or the bundled `outlook-multi` CLI as a fallback) to operate across any number of named Outlook.com (personal MSA) and Microsoft 365 (work/school Entra ID) accounts.

## 1. Check Connected Accounts First

Before querying mail, calendar, or contacts, inspect configured accounts with `outlook_list_accounts`.

- If **no accounts** are connected, guide the user through onboarding (Section 2).
- If **multiple accounts** are connected and the user did not name one:
  - For read/search queries, pass `account: "all"` to fan out concurrently across every account.
  - For write actions (sending mail, creating/deleting events), ask the user which account alias to use unless unambiguous from context (e.g., replying to a message whose `_account` is already known).

## 2. Connecting One or Unlimited Named Accounts

Every account gets a memorable alias such as `work`, `personal`, `consulting`, or `client-a` (any alias except `"all"`).

### Prerequisites

Ensure an Azure / Microsoft Entra ID Public Client Application ID (`clientId`) is configured via `OUTLOOK_CLIENT_ID` or saved with `outlook_configure`.
- Supported account types in Entra ID: **Accounts in any organizational directory and personal Microsoft accounts** (`tenantId: "common"`), or tenant-specific IDs per account.
- Public client / mobile & desktop flows enabled (`allowPublicClient = true`), with redirect URI `http://localhost` for PKCE.

### Option A: OAuth 2.0 PKCE with `prompt=select_account` (Recommended for Local Desktop)

1. Call `outlook_auth_pkce_start` with `{ alias: "<name>", tenantId: "common" }`.
   - The server starts a local loopback callback listener and returns an `authorizationUrl` that explicitly includes `prompt=select_account` and `code_challenge_method=S256`.
2. Present the `authorizationUrl` to the user so they can pick the exact Microsoft account to connect.
3. Call `outlook_auth_pkce_complete` with `{ sessionId: "<id>" }` (or pass `callbackUrl` if the user pasted the redirect URL manually).

### Option B: OAuth 2.0 Device Code Flow (Recommended for Remote / Headless / SSH)

1. Call `outlook_auth_device_start` with `{ alias: "<name>", tenantId: "common" }`.
2. Show the user the exact `verificationUri` (typically `https://microsoft.com/devicelogin`) and `userCode`. When adding a 2nd+ account, remind them they can pick another account or open a private/incognito window.
3. Once the user confirms they completed sign-in, call `outlook_auth_device_poll` with `{ sessionId: "<id>" }` to finish token exchange and fetch `/me`.

Repeat either flow with a new `alias` for as many accounts as desired—there is no hard limit on account count.

## 3. Cross-Account `"all"` Queries

All read/search tools accept:
- `account: "all"` — queries every connected account concurrently, merges results, tags each item with `_account` and `_accountEmail`, and returns any per-account failures in `errors[]` without failing healthy accounts.
- `account: "work,personal"` — queries a specific comma-separated subset of accounts.
- `account: "work"` — queries a single account by alias or email address.

### Common Read Workflows

- **Unified Inbox / Unread Triage**:
  `outlook_list_messages({ account: "all", folder: "inbox", unreadOnly: true, limit: 25 })`
- **Cross-Account Full-Text / KQL Search**:
  `outlook_search_messages({ account: "all", query: "from:finance invoice hasAttachments:true", limit: 25 })`
  (Uses Microsoft Graph `$search` with `ConsistencyLevel: eventual`; results are merged and sorted newest-first.)
- **Read Full Message**:
  `outlook_get_message({ account: "<_account>", messageId: "<id>", format: "text" })`
- **Unified Schedule / Agenda**:
  `outlook_list_events({ account: "all", startDateTime: "2026-12-17T00:00:00Z", endDateTime: "2026-12-24T23:59:59Z", timeZone: "America/Los_Angeles" })`
  (Uses `/me/calendarView`, so recurring series expand accurately, sorted chronologically across all accounts.)
- **Cross-Account Calendar Search**:
  `outlook_search_events({ account: "all", query: "roadmap", startDateTime: "...", endDateTime: "..." })`
- **Cross-Account Contacts**:
  `outlook_list_contacts({ account: "all", search: "Alice" })`

## 4. Mail & Calendar Write Workflows

Always confirm account alias, recipients, subject/title, and schedule before external writes unless the user explicitly instructed immediate execution.

- **Draft first**: `outlook_create_draft` or `outlook_reply_message({ account, messageId, comment, asDraft: true })`.
- **Send mail**: `outlook_send_mail({ account, to, cc, bcc, subject, body, bodyType })`.
- **Organize mail**: `outlook_update_message({ account, messageId, isRead, flagStatus, categories, moveToFolder })`.
- **Book / update / RSVP meetings**: `outlook_create_event`, `outlook_update_event`, `outlook_respond_event`, `outlook_delete_event`.

## 5. Standalone CLI Reference

The bundled CLI shares the exact same account store (`~/.config/outlook-multi-account` or `OUTLOOK_CONFIG_DIR`):

```bash
node bin/outlook-multi.mjs accounts list
node bin/outlook-multi.mjs login work --method pkce
node bin/outlook-multi.mjs login personal --method device
node bin/outlook-multi.mjs mail list --account all --unread --limit 20
node bin/outlook-multi.mjs mail search "quarterly report" --account all
node bin/outlook-multi.mjs calendar list --account all --days 7 --tz America/Los_Angeles
```
