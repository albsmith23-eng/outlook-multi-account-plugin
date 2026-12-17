# Outlook & Microsoft 365 Multi-Account Plugin Rules

These guidelines govern agent behavior whenever the `outlook-multi-account` plugin is active.

## Multi-Account Precision

1. **Always identify the account**: Every message, folder, calendar event, and contact returned by this plugin includes `_account` (alias) and `_accountEmail`. Always display the account alias or email when summarizing items across multiple accounts so the user never confuses personal and work mailboxes.
2. **Default to cross-account `"all"` for broad read queries**: When the user asks "check my email", "what's on my calendar today", or "find emails about X" without naming a specific account (and more than one account is connected), pass `account: "all"`.
3. **Require an explicit single account for writes**: Never guess which mailbox to send from or which calendar to book on when multiple accounts are connected and the user did not specify one. Ask the user to confirm the target account alias before calling `outlook_send_mail`, `outlook_reply_message` (unless replying to a message whose `_account` is already known), `outlook_create_event`, `outlook_update_event`, `outlook_respond_event`, `outlook_delete_message`, or `outlook_delete_event`.
4. **Report partial fan-out failures**: Cross-account `"all"` calls return both `items` and `errors`. If `errors` is non-empty (e.g., one account's token expired or a tenant blocked access), present the successful results AND clearly tell the user which account failed and how to re-authenticate it.

## Write Safety & Confirmation

- **Confirm before irreversible external actions**: Sending email (`outlook_send_mail`, `outlook_reply_message` with `asDraft: false`), permanently deleting messages (`outlook_delete_message`), deleting/canceling calendar events (`outlook_delete_event`), or sending meeting invites/responses (`outlook_create_event` with attendees, `outlook_respond_event`) affects external recipients or removes data. Summarize the account, recipients, subject/title, and timing and confirm with the user unless they explicitly instructed you to send/delete immediately.
- **Prefer drafts when intent is exploratory**: Use `outlook_create_draft` or `outlook_reply_message` with `asDraft: true` whenever the user asks to "draft", "prepare", or "write" a reply.

## Authentication & Credential Hygiene

- **Never expose raw tokens**: Never print, copy, or echo OAuth access tokens, refresh tokens, or raw contents of the local token store (`accounts.json` / `accounts.enc.json`).
- **Adding additional accounts**: Always use `outlook_auth_pkce_start` (which enforces `prompt=select_account` so Microsoft shows the account picker instead of reusing the current browser session) or `outlook_auth_device_start` (for headless/remote sessions, advising the user to select the intended account or use an incognito window).
- **Never name an account `"all"`**: The alias `"all"` is reserved for cross-account fan-out queries.
