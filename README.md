# lex-microsoft-outlook

LegionIO email extension for Microsoft Outlook — on-demand mailbox read plus
status-checked (202-inclusive) send via the Microsoft Graph API.

`Legion::Extensions::Microsoft::Outlook` is a nested extension (gem
`lex-microsoft-outlook`). All credentials come from
[`lex-identity-entra`](https://github.com/LegionIO/lex-identity-entra); this gem
never handles secrets or token acquisition itself.

## Authentication

Auth is resolved at call-time from `outlook.auth.qualifier` (default
`:delegated`) and the matching Entra token is loaded via
`Legion::Extensions::Identity::Entra::Helpers::TokenManager` — the qualifier is
never hardcoded, so switching the setting switches token type and mailbox
addressing.

| Qualifier | Token | Mailbox addressing |
|-----------|-------|--------------------|
| `:delegated` (default) | signed-in user | always `me` (the token *is* the user) |
| `:application` | app-only | requires an explicit UPN; `me`/blank/nil hard-raise |

Delegated auth needs the opt-in `:mail` scope category
(`Mail.Read` + `Mail.Send`) enabled in
`identity.entra.delegated.scopes.enabled_categories`. Enabling it forces a
one-time re-consent (a scope-fingerprint change) — expected, not an error.

## Runners

| Runner | MCP | Notes |
|--------|-----|-------|
| `auth.status` | `outlook.auth.status` | `{ authenticated, qualifier }` from TokenManager |
| `messages.list_messages` | `outlook.list_messages` | folder listing, paginated |
| `messages.get_message` | `outlook.get_message` | single message, optional `$select` |
| `messages.search_messages` | `outlook.search_messages` | injection-safe `$search` / whitelisted `$filter` |
| `folders.list_folders` | `outlook.list_folders` | mail folders, paginated |
| `folders.list_folder_messages` | `outlook.list_folder_messages` | by well-known name or id |
| `send.send_mail` | `outlook.send_mail` | 202-inclusive success, `mcp_tier: :elevated` |

When the configured qualifier has no usable token, runner calls raise
`NotAuthenticated` (HTTP **503**, not 404) from the shared connection choke
point.

## Phase-2 ingest (off by default)

`Actor::MailboxPoller` pulls HTML-stripped, capped message **summaries** into
agentic-memory traces. It ships **disabled** (`outlook.ingest.enabled` and
`outlook.ingest.store_traces` both default `false`) and is operationally gated
by HITL-D (issue #12) — do not enable it until the ingest retention/exclusion
and encryption-at-rest posture is finalized. Ingested content is tagged
`untrusted`/`quarantine` so downstream agent prompting treats it as data, not
instructions. The high-water mark is cache-backed and survives daemon restarts.

## Log redaction

No runner or actor ever logs `body`, `bodyPreview`, `subject`, message
`content`, or recipient addresses — only ids, counts, folder names, status
codes, and `mailbox:<owner>`.
