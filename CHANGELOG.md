# Changelog

All notable changes to this project are documented here. Format follows
[Keep a Changelog](https://keepachangelog.com/en/1.0.0/).

## [Unreleased]

## [0.2.0] - 2026-07-02

### Changed
- **BREAKING** — restructured to a nested extension `Legion::Extensions::Microsoft::Outlook`
  (gem `lex-microsoft-outlook`, require path `legion/extensions/microsoft/outlook`), matching
  how LegionIO derives module/require paths from the gem name. Replaces the previous flat
  `Legion::Extensions::Outlook` / `lex-outlook` skeleton.
- Fixed the Entra token lookup to the real `Legion::Extensions::Identity::Entra::Helpers::TokenManager`
  namespace (was a non-existent `IdentityEntra`).
- Faraday middleware moved from `middleware/` to `faraday/` and runners adopt the shared
  `definition` DSL, mirroring `lex-microsoft_teams`.

### Added
- `messages.get_message` + `folders.list_folders` / `folders.list_folder_messages` read
  runners, routed through `graph_get`/`graph_paginate` (#3).
- `messages.search_messages` with injection-safe `$search` encoding and a whitelisted
  `$filter` (fields: `subject`/`from`/`receivedDateTime`; fixed operator set) (#4).
- `send.send_mail` — 202-inclusive success via `graph_post`, proof against both false-success
  and false-failure (#5).
- `auth.status` runner + a 503-not-404 readiness gate produced in the client/runner layer:
  an unauthenticated call raises `NotAuthenticated` (HTTP 503) from the single connection
  choke point (#6).
- `:application` qualifier support — `mailbox_path` hard-raises on `nil`/blank/`me` under
  app-only auth and returns `users/{upn}`, with the guard living only in the shared choke
  point so every read/send runner inherits it (#7).
- Off-by-default `mailbox_poller` ingest actor with a cache-backed `HighWaterMark`
  (survives restart), per-endpoint `PermissionGuard` 403 backoff, HTML-stripped/capped
  summaries, and untrusted/quarantine provenance tagging (#8, gated by HITL-D).
- Standard extension scaffolding: gemspec metadata, `.rubocop.yml`, CHANGELOG, CLAUDE.md,
  LICENSE, Dockerfile, and `.github/` CI + Dependabot + CODEOWNERS.
