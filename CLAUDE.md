# lex-microsoft-outlook

Microsoft Outlook mail integration via the Graph API. Nested extension
`Legion::Extensions::Microsoft::Outlook` (gem `lex-microsoft-outlook`, require
path `legion/extensions/microsoft/outlook`). Provides on-demand read runners,
injection-safe search, a status-checked (202-inclusive) send, an auth/readiness
runner, and an off-by-default mailbox ingest poller.

## Architecture

```
Legion::Extensions::Microsoft::Outlook
├── Runners/    Auth (status), Messages (list/get/search), Folders
│               (list_folders/list_folder_messages), Send (send_mail)
├── Actors/     MailboxPoller (Every, OFF by default — HITL-D gated)
├── Faraday/    RetryAfter, ThrottleCircuit middleware
└── Helpers/    Client (connection + qualifier choke point), GraphClient
                (202-inclusive handle_graph_response), HighWaterMark
                (cache-backed), PermissionGuard (403 backoff)
```

## Key Design Decisions

- **Credentials come from lex-identity-entra only.** Tokens load via
  `Legion::Extensions::Identity::Entra::Helpers::TokenManager.load_token(qualifier)`.
  This gem never acquires or stores secrets.
- **Qualifier resolved at call-time**, never hardcoded — `outlook.auth.qualifier`
  (default `:delegated`). `:application` selects the app-only token/path.
- **`mailbox_path` is the single choke point.** `:delegated` → always `me`.
  `:application` → hard-raise on `nil`/blank/`me`, else `users/{upn}`. Every
  read/send runner inherits the guard; no per-runner branching.
- **202-inclusive success set.** `handle_graph_response` treats 200/201/202/204
  as success and 4xx/5xx as errors. Guards both false-failure (raising on a real
  202 send) and false-success (returning a raw body off a bare connection).
- **503-not-404 readiness gate.** `graph_connection` raises `NotAuthenticated`
  (HTTP 503) when the resolved qualifier has no token — produced in the client
  layer, not synthesized by the framework router.
- **Ingest is off by default.** `MailboxPoller` needs `outlook.ingest.enabled`
  AND `outlook.ingest.store_traces` (both default false) and is gated by HITL-D.
  `generate_task?` is false (avoids the 1.9.41 Sequel quoting bug). HWM is
  cache-backed so it survives restarts. Ingested content is tagged
  `untrusted`/`quarantine`.

## Rules

- **Log redaction is mandatory.** Never interpolate `body`, `bodyPreview`,
  `subject`, `content`, or recipient into any `log.*` call. Only ids, counts,
  folder names, status codes, and `mailbox:<owner>`. Enforced by a spec.
- Runner public methods return a Hash (`{ result: … }`).
- Graph JSON is parsed with stdlib `JSON` (string keys), not `Legion::JSON`.

## Test

```bash
rspec   # self-stubs the Legion framework; legion-extensions is core, not a gem
```
