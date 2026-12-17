# Repository Agent Guidelines (`outlook-multi-account-plugin`)

This repository is a **zero-dependency** Antigravity plugin providing a stdio MCP server and standalone CLI for multi-account Outlook and Microsoft 365 access via Microsoft Graph v1.0.

## Engineering Constraints

- **Strictly zero runtime dependencies**: `package.json` `"dependencies"` must remain `{}`. Use only Node.js (>= 18) built-in modules (`node:crypto`, `node:fs`, `node:http`, `node:os`, `node:path`, `node:readline`, `node:url`, `node:test`, `node:assert/strict`) and native `fetch`.
- **No stdout pollution in MCP mode**: `src/mcp-server.mjs` communicates over stdio using newline-delimited JSON-RPC 2.0. Never write logs or banners to `stdout`; direct diagnostics to `stderr` only when `OUTLOOK_DEBUG=1`.
- **OAuth correctness**:
  - PKCE flows must use `S256` (`code_challenge_method=S256`) with random `state` validation and include `prompt=select_account` so multi-account logins always prompt for account selection.
  - Device Code flows must follow RFC 8628 (`authorization_pending`, `slow_down`, `expired_token`, `access_denied`).
  - Token refreshes must be deduplicated per account to avoid refresh-token rotation races during parallel `"all"` queries.
- **Security**: Persist credential files atomically with `0600` permissions inside a `0700` directory; never include access or refresh tokens in tool responses, CLI listings, or error messages.
- **Plugin conventions**: Maintain valid `plugin.json`, `mcp_config.json`, `rules/AGENTS.md`, and `skills/outlook-multi-account/SKILL.md` matching the Antigravity customization specification.

## Verification

Run the full automated test suite after every change:

```bash
npm test
```

See [rules/AGENTS.md](./rules/AGENTS.md) for the runtime rules loaded when this plugin is active in Antigravity.
