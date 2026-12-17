# Outlook & Microsoft 365 Multi-Account Antigravity Plugin

A **zero-dependency** Antigravity plugin (stdio MCP server + standalone CLI) for managing **unlimited** personal Outlook.com (Hotmail / Live / MSA) and work/school Microsoft 365 (Entra ID) accounts through **Microsoft Graph v1.0**.

## Highlights

- **Zero runtime dependencies**: Pure Node.js (>= 18) ESM using built-in modules (`node:crypto`, `node:http`, `node:fs`, `node:readline`, native `fetch`). Works immediately after cloning—no `npm install` required.
- **Unlimited named accounts**: Connect as many mailboxes/calendars as you want (`work`, `personal`, `consulting`, `board`, `client-a`, …) across different tenants or consumer Microsoft accounts.
- **Dual OAuth 2.0 Public Client Flows**:
  - **Authorization Code + PKCE (`S256`) with `prompt=select_account`**: Always prompts Microsoft's account picker when adding a 2nd, 3rd, or Nth account, with a temporary local loopback callback listener and CSRF `state` verification.
  - **Device Code Flow (RFC 8628)**: Works seamlessly in headless, SSH, remote VM, or container environments.
- **Concurrency-safe token refresh**: Deduplicates parallel refresh-token requests per account and retries `401` and `429`/`503`/`504` (`Retry-After`) automatically.
- **Cross-account `"all"` fan-out queries**: Query `"all"` (or a comma-separated subset like `"work,personal"`) concurrently for mail listing, KQL full-text mail search (`$search` with `ConsistencyLevel: eventual`), calendar views (`/me/calendarView` expanding recurring series), calendar search, folders, calendars, and contacts. Every result is tagged with `_account` and `_accountEmail`, merged & sorted deterministically, and resilient to partial account failures (`errors[]`).
- **Secure local storage**: Atomic file writes (`0600` file / `0700` dir) with optional AES-256-GCM encryption at rest via `OUTLOOK_ENCRYPTION_KEY`.
- **Full Antigravity plugin bundle**: Ships `plugin.json`, `mcp_config.json`, `rules/AGENTS.md`, `skills/outlook-multi-account/SKILL.md`, stdio MCP server, standalone CLI, and automated tests (`node --test`).

---

## Plugin Structure

```text
outlook-multi-account-plugin/
├── plugin.json                              # Antigravity plugin manifest
├── mcp_config.json                          # Stdio MCP server config
├── rules/
│   └── AGENTS.md                            # Runtime rules when plugin is enabled
├── skills/
│   └── outlook-multi-account/
│       └── SKILL.md                         # Agent workflow runbook
├── bin/
│   └── outlook-multi.mjs                    # Standalone CLI entrypoint
├── src/
│   ├── constants.mjs                        # Endpoints, scopes, env helpers
│   ├── utils.mjs                            # PKCE S256, atomic fs, HTML→text, concurrency
│   ├── store.mjs                            # Unlimited account store + optional AES-256-GCM
│   ├── oauth.mjs                            # OAuth 2.0 PKCE + Device Code + refresh lock
│   ├── graph.mjs                            # Microsoft Graph v1.0 client
│   ├── fanout.mjs                           # Cross-account "all" fan-out & merge engine
│   ├── tools.mjs                            # 28 MCP tool schemas & dispatcher
│   ├── mcp-server.mjs                       # Zero-dependency stdio JSON-RPC 2.0 MCP server
│   ├── cli.mjs                              # CLI parser & formatters
│   └── index.mjs                            # Programmatic runtime factory
└── test/                                    # Zero-dependency automated test suite
```

---

## 1. Microsoft Entra ID App Registration (One-Time Setup)

1. Open the [Microsoft Entra admin center](https://entra.microsoft.com/) (or Azure Portal → **Microsoft Entra ID**) → **App registrations** → **New registration**.
2. Name it (e.g., `Outlook Multi-Account Antigravity Plugin`).
3. Under **Supported account types**, choose:
   **Accounts in any organizational directory (Any Microsoft Entra ID tenant - Multitenant) and personal Microsoft accounts (e.g. Skype, Xbox)** (`tenantId: "common"`).
4. Under **Redirect URI**, select **Public client/native (mobile & desktop)** and add:
   `http://localhost`
   *(Microsoft Entra ID permits any ephemeral port on `http://localhost:<port>/callback` for public clients per RFC 8252.)*
5. Go to **Authentication** → enable **Allow public client flows** (`Yes`) so Device Code flow works.
6. Go to **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions**:
   - `offline_access`, `openid`, `profile`, `email`, `User.Read`
   - `Mail.Read`, `Mail.ReadWrite`, `Mail.Send`
   - `Calendars.Read`, `Calendars.ReadWrite`
   - `Contacts.Read`
7. Copy the **Application (client) ID** (UUID). No client secret is needed.

---

## 2. Install as an Antigravity Plugin

Clone directly into your Antigravity plugins directory (global `~/.gemini/config/plugins/` or workspace `.agents/plugins/`):

```bash
git clone https://github.com/albsmith23-eng/outlook-multi-account-plugin.git \
  ~/.gemini/config/plugins/outlook-multi-account
```

Optionally export `OUTLOOK_CLIENT_ID` in your shell or configure it once using the CLI (or the `outlook_configure` MCP tool):

```bash
node ~/.gemini/config/plugins/outlook-multi-account/bin/outlook-multi.mjs \
  config set --client-id <YOUR_ENTRA_CLIENT_ID> --tenant common
```

---

## 3. Connect Unlimited Accounts

### PKCE with Account Picker (`prompt=select_account`) — Desktop

```bash
node bin/outlook-multi.mjs login work --method pkce
node bin/outlook-multi.mjs login personal --method pkce
node bin/outlook-multi.mjs login consulting --method pkce --tenant <TENANT_ID>
```

### Device Code Flow — Headless / Remote / SSH

```bash
node bin/outlook-multi.mjs login work --method device
node bin/outlook-multi.mjs login personal --method device --readonly
```

You can also run both flows interactively through the MCP server (`outlook_auth_pkce_start` + `outlook_auth_pkce_complete`, or `outlook_auth_device_start` + `outlook_auth_device_poll`).

---

## 4. CLI Quick Examples

```bash
# List all connected accounts and token status
node bin/outlook-multi.mjs accounts list

# Unified unread inbox across ALL connected accounts
node bin/outlook-multi.mjs mail list --account all --unread --limit 25

# Cross-account KQL full-text search
node bin/outlook-multi.mjs mail search "from:finance invoice hasAttachments:true" --account all

# Unified 7-day calendar across ALL connected accounts
node bin/outlook-multi.mjs calendar list --account all --days 7 --tz America/Los_Angeles

# Query a specific subset of accounts as JSON
node bin/outlook-multi.mjs calendar search "roadmap" --account work,consulting --json

# Send or draft from an explicit account
node bin/outlook-multi.mjs mail draft --account work --to alice@example.com --subject "Status" --body "Draft update..."
```

---

## 5. MCP Tools (28 Tools) & Resources

| Category | Tools |
| :--- | :--- |
| **Accounts & Auth** | `outlook_configure`, `outlook_list_accounts`, `outlook_set_default_account`, `outlook_remove_account`, `outlook_auth_device_start`, `outlook_auth_device_poll`, `outlook_auth_pkce_start`, `outlook_auth_pkce_complete`, `outlook_get_profile` |
| **Mail** | `outlook_list_folders`, `outlook_list_messages`, `outlook_search_messages`, `outlook_get_message`, `outlook_list_attachments`, `outlook_send_mail`, `outlook_create_draft`, `outlook_reply_message`, `outlook_update_message`, `outlook_delete_message` |
| **Calendar** | `outlook_list_calendars`, `outlook_list_events`, `outlook_search_events`, `outlook_get_event`, `outlook_create_event`, `outlook_update_event`, `outlook_respond_event`, `outlook_delete_event` |
| **Contacts** | `outlook_list_contacts` |
| **Resources** | `outlook://accounts` |

---

## 6. Environment Variables

| Variable | Description | Default |
| :--- | :--- | :--- |
| `OUTLOOK_CLIENT_ID` | Default Microsoft Entra ID Public Client Application ID | From `config.json` |
| `OUTLOOK_TENANT_ID` | Default tenant (`common`, `organizations`, `consumers`, or UUID) | `common` |
| `OUTLOOK_CONFIG_DIR` | Directory for `config.json` and token store | `~/.config/outlook-multi-account` |
| `OUTLOOK_ENCRYPTION_KEY` | Optional passphrase enabling AES-256-GCM encryption at rest (`accounts.enc.json`) | Unset (plaintext `0600`) |
| `OUTLOOK_SCOPES` | Space- or comma-separated OAuth scopes override | Mail + Calendar + Contacts |
| `OUTLOOK_REDIRECT_PORT` | Fixed loopback callback port for PKCE | Ephemeral (`0`) |
| `OUTLOOK_DEBUG` | Set to `1` to emit debug diagnostics to `stderr` | Unset |

---

## 7. Running Tests

```bash
npm test
```

Runs the full zero-dependency automated test suite (`node --test`) covering account storage & AES-256-GCM encryption, OAuth 2.0 PKCE (`prompt=select_account`) & Device Code flows, refresh deduplication, Microsoft Graph v1.0 retries/pagination, cross-account `"all"` fan-out & partial-failure resilience, stdio MCP JSON-RPC 2.0 end-to-end tests, CLI end-to-end tests, and Antigravity plugin manifest validation.

## License

MIT
