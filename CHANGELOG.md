# Changelog

## Unreleased

### Added
- Optional `auth login --write --files-write` permission and guarded existing-file
  replacement tools, with exact eTag/SHA-256 checks and safe metadata responses.
  Replacements require OS dialog approval, and the local source must be a
  non-symlink file inside a directory listed in the new `safety.upload_dirs`
  (empty by default, which blocks uploads).
- Teams MCP can list and view inline chat screenshots through Graph hosted content,
  with image discovery in message results and no additional permissions.
- `auth login --browser` uses interactive browser authorization with PKCE and a
  localhost redirect for tenants whose Conditional Access policies block device
  code flow. Device code remains the default for backward compatibility.
- `domain_allowlist` accepts exact email addresses in addition to domains, so a
  single external recipient can be authorized without allowing the full domain.

### Fixed
- Outlook draft formatting: the markdown/plain-text renderer now emits inline
  block margins AND an explicit font (Aptos → Calibri → sans-serif, 11pt) on
  paragraphs, lists, headings, and list items, and wraps the body in a
  font-scoped div. This keeps spacing (blank lines, bullets, numbered lists,
  headings, signatures) from collapsing under the quoted original's document
  level `margin-top:0; margin-bottom:0`, and keeps the reply text in the same
  font as the surrounding message instead of Outlook's Times New Roman fallback.
  The quoted original is preserved verbatim. Fix is central to the body-to-HTML
  conversion — not dependent on agent prompts.
- Reply/reply-all threading is now determined by the `conversationId` linkage
  (how Exchange actually threads) rather than by `In-Reply-To`/`References` SMTP
  headers, which Graph does not populate on drafts (nor exposes on sent messages).
  Genuinely threaded replies are now reported as `preserved` /
  `is_threaded_reply=true` instead of `unknown`.

## 0.5.0 - 2026-07-13

Security-hardening release from a full observability + code audit of 0.4.1.

### Changed (breaking)
- Token caches are no longer read from environment variables by default. Set
  `MS365_TOOLKIT_ALLOW_ENV_TOKEN_CACHE=1` to opt in (isolated CI only). Anything
  that can set env on the process could otherwise plant an attacker's mailbox
  token; an env-sourced read cache is also never persisted back into the Keychain.

### Security
- Profile data (email index, thread labels, downloads, safety state) is now
  created with 0700 directories / 0600 files, with a one-time startup migration
  that tightens pre-existing installs. Previously these were world-readable.
- `pypdf` bumped to 6.13+ (was pinned `<6`, excluding ~38 DoS advisories reachable
  via attacker-supplied PDF attachments); lockfile refreshed.
- Reference (cloud-link) attachments are now bound to the send content hash and
  shown in the confirmation dialog; the send GET expands attachments so they
  cannot ship invisibly or be swapped after approval.
- Reply-all no longer exempts the whole recipient set from the domain allowlist —
  only the original sender/replyTo. Attacker-supplied Cc recipients are checked.
- Event recurrence/importance/categories are bound to the update hash and
  recurrence is shown in the dialog (blocks silent one-off → recurring changes).
- The draft is re-fetched and re-hashed immediately before `/send`, aborting on
  any change during the approval window.
- Graph well-known no-space folder names (`deleteditems`, `sentitems`, …) are
  blocked as move destinations.
- Untrusted-content markers can no longer be forged/closed by smuggled sentinels,
  and now wrap Teams/calendar/attachment/transcript content, not just email.
- DOCX/XLSX/PPTX extraction is guarded against decompression bombs.
- The label web UI validates the `Host` header (DNS-rebinding defense).
- `download_share_link` / `resolve_share_link` restrict to supported
  OneDrive/SharePoint hosts; binary Graph reads are capped at 100 MB.

### Fixed
- Rate-limiter `busy_timeout` is set on every connection (concurrent writers now
  wait instead of failing closed).
- Safety config reloads on content-hash change, not mtime equality.
- Over-long/malformed recipient domains yield an audited `allowlist_denied`
  instead of an unhandled error.
- Confirmation dialogs preserve newlines (were collapsed to one line).
- `revoke-write` explains the Entra refresh-token crossover limitation.

### Telemetry
- `search_used_subject_fallback` / `search_rejected_candidates` annotations
  distinguish expected `$search` candidate-probe rejections from real errors.

## 0.4.1 - 2026-07-02

### Fixed
- Draft bodies from agents now render correctly. `create_email_draft` previously
  inserted the raw body into an HTML content-type with no conversion, so
  plain-text bodies collapsed into a single paragraph (reply drafts already
  converted, so the same body formatted differently as a new email vs a reply).
  Both paths now share one renderer that treats a non-HTML body as Markdown and
  produces HTML: paragraphs and line breaks are preserved, and **bold**,
  *italic*, `code`, headings, ordered/unordered lists, and `[links](url)` render.
  Bodies that already contain HTML pass through untouched, and underscores in
  identifiers/emails are left alone (not turned into italics).

## 0.4.0 - 2026-07-02

### Added
- `morning_brief` MCP tool: triaged inbox (action_required / priority / vip /
  flagged / fyi buckets, each item with a message_ref) plus scored upcoming
  events — a one-call alternative to listing and reading raw inbox.
- `day_overview` MCP tool: events ranked by importance, free-time blocks, and
  overlapping conflict pairs for the next N hours.
- Telemetry annotation framework (`add_usage_annotation`) plus new event fields
  `result_token_estimate` and `annotations` (initial signals: max_chars_clamped,
  max_body_chars_clamped, response_truncated, cache_hit). Extension point for
  future telemetry with no schema change.
- `ms365 usage prune` command already shipped in 0.3.0; CLI events are now
  attributed to `cli` instead of `unknown`.

### Fixed
- `day_overview` now detects all overlapping event pairs (was adjacent-only) and
  computes free blocks from a running busy high-water mark (was reporting free
  time still occupied by an earlier long meeting). Cancelled events are excluded.
- `find_free_slots` clamps `availabilityViewInterval` to Graph's 5-1440 range.
- `download_share_link` description states the dest_path contract (the real cause
  of its elevated error rate).
- `upsert_label_record` writes atomically (crash no longer truncates the store).
- SafetyGate config reload triggers on any mtime change (was mtime<=stored, which
  ignored timestamp-preserving restores) and verifies via config_hash.
- RateLimiter acquires the write lock (BEGIN IMMEDIATE) before reading counts,
  preventing concurrent servers from both incrementing past the limit.
- `_reply_recipients` no longer crashes on a null Graph `from` field.
- Public-suffix validation rejects second-level suffixes (co.jp, com.mx, org.uk,
  …), not just the three hardcoded entries.

### Developer
- `make test-safety` runs the safety test suite (was pointing at an empty dir).

## 0.3.0 - 2026-07-02

### Security
- **Fail closed when the OS confirmation dialog cannot be shown.** The MCP
  runtime and CLI previously rewrote a `dialog_preflight_failed` denial into an
  approval, auto-approving every guarded email/calendar write whenever the
  server ran headless (SSH, launchd, non-macOS). Guarded writes are now denied,
  matching the documented fail-closed policy.

### Fixed
- **Teams file / meeting-notes tools were failing on unconsented scopes.**
  `scopes_for` dropped capability `extra_scopes` in the shared-mailbox (`users`)
  endpoint mode, and a missing-consent failure surfaced as an unactionable
  "interactive authentication required". Capability scopes are now included in
  both endpoint modes, and the error names the exact `ms365 auth login … --flag`
  remediation.
- **`message_ref` handles are namespaced per server process.** Sequential refs
  (`e1`, `e2`, …) reset on restart, so a stale ref could silently resolve to a
  different email; refs now carry a per-process token and fail closed on a miss.
  Eviction cap raised 200 → 2000.
- Hardened `EmailMessage`/`CalendarEvent` parsing against explicit JSON `null`
  Graph fields (`from`, `flag`, `body`, `organizer`, `location`, `start`, …)
  that previously raised `AttributeError`.
- `morning_brief` now surfaces `PRIORITY` emails in a dedicated bucket instead of
  burying them in FYI, and excludes cancelled events from upcoming events.

### Efficiency
- **Conversation-thread reads request Graph `uniqueBody`**, returning only the
  content unique to each message instead of the full body with its quoted reply
  chain. On typical multi-reply threads this cuts the serialized response by
  ~85–99% (read_conversation_thread was the single largest token consumer,
  averaging ~233k chars/call). Falls back to `body` when uniqueBody is empty.
- Hard server-side ceilings (`max_chars` ≤ 200k, `max_body_chars` ≤ 100k) on
  caller-supplied budgets, preventing multi-megabyte tool responses. The
  collection size check is now O(n) instead of O(n²).
- Reply-draft creation echoes a bounded body confirmation (2k default) instead
  of the full quoted thread the agent already has.

### Reliability
- Graph requests now retry transient 500/502/504 responses and socket timeouts
  for idempotent GETs (writes are never retried, to avoid duplicate sends). A
  bare read timeout is mapped to a clear error instead of an opaque "Internal
  MCP server error".

### Telemetry
- Tests no longer write into the live usage log (`MS365_TOOLKIT_HOME` override +
  isolated test fixture). Added `ms365 usage prune [--apply]` to remove
  historical test-shaped events with a backup.

### Prior unreleased work rolled into this version
- Improved MCP telemetry and high-cost email flows: `createReplyAll` Graph
  endpoints now sanitize correctly, conversation/reply draft responses support
  bounded body output, stale `message_ref` and share-link path errors are more
  actionable, and quoted colon-subject email searches avoid a common bad first
  Graph query.
- Reduced MCP telemetry hotspots by bounding `read_email` and
  `inspect_email_assets` body payloads, preflighting oversized share-link drive
  items before download, validating Teams file locators before optional auth, and
  lowering default org-tree fanout.
- Further tightened telemetry hotspots by returning structured no-match org-tree
  results, avoiding quoted-first email searches for colon-style subject phrases,
  requesting only serialized Teams search fields, and adding an overall
  `read_conversation_thread` response budget.

## 0.2.2 - 2026-05-27

- Improved usage health diagnostics with stable invalid-input error codes,
  Graph status hotspots, and recommendations for common MCP usage failures.
- Reduced email search fallback churn, sped up global Teams message search by
  avoiding top-results ranking, and made focused inbox reads fall back on Graph
  `InefficientFilter` responses.
- Clarified reply-draft thread preservation: `quote_mode=replace` now requires
  explicit `preserve_thread=false`, draft responses include thread-linkage
  status and message-header metadata, and `discard_draft` / `discard-draft`
  safely deletes verified drafts.

## 0.2.1 - 2026-05-19

- Hardened MCP cursors, share-link downloads, attachment text extraction, domain
  allowlist validation, calendar path encoding, delegated-calendar audit context,
  and folder allowlist enforcement for guarded move/archive actions.
- Fixed Microsoft Graph calendar timezone parsing so event reads and
  free/busy searches handle Windows timezone IDs without crashing or losing
  calendar accuracy for common Graph zones.

## 0.2.0 - 2026-05-18

- Added guarded EA calendar write tools for creating, updating, cancelling, and
  responding to calendar events across own and delegated/shared calendars.

## 0.1.22 - 2026-05-18

- Reply and reply-all draft creation now preserves Outlook's generated quoted
  message chain by default, with an explicit `quote_mode=replace` option for
  no-quote drafts.
- Reply and reply-all sends now allow original external thread participants
  while continuing to block newly added external recipients unless allowlisted.

## 0.1.21 - 2026-05-14

- Added version/client/surface/name filters for usage analytics, and made
  `usage health` focus on current-version events by default with `--scope all`
  for aggregate historical reports.
- Reply and reply-all draft creation now verifies the returned draft is linked
  to the source conversation and exposes threaded-reply metadata in draft
  output.
- Raised the urllib3 dependency floor to avoid known CVEs in older 2.x builds.

## 0.1.20 - 2026-05-11

- Added MCP `get_capability_status`, usage-health recommendations, and a
  read-only MCP process inspection script for local observability.
- Fixed conversation-thread reads to avoid Graph `InefficientFilter` failures
  by sorting messages client-side, and hardened email search fallback for
  advanced query syntax.
- Added short-lived process-local caching for repeated Teams chat and global
  Teams search reads.
- Added guarded flag/unflag, move, and archive email actions for CLI and MCP
  with SafetyGate, folder allowlist, rate-limit, audit, and structured-result
  coverage.
- Added MCP `inspect_email_assets` and process-local read/token reuse to reduce
  repeated email body, share-link, and authentication round trips.
- Reduced email MCP token use by returning short `message_ref` handles from
  compact email list/search tools and accepting those refs in email read,
  attachment, share-link, and reply tools.
- URL-encoded raw email message and attachment IDs before Graph calls to avoid
  malformed-ID retries.

## 0.1.19 - 2026-04-30

- Refreshed agent-facing README and build plan guidance to match the `0.1.19`
  shipped state, current `@latest` MCP launcher commands, and guarded email
  actions as the next roadmap priority.
- Added guarded reply-all draft support for CLI and MCP via
  `create-reply-all-draft` / `create_reply_all_draft`.
- Added timestamp-preserving meeting transcript segments to
  `read_meeting_transcript`; CLI transcript reads now print timestamped speaker
  blocks while preserving existing flattened `text_content`.
- Added opt-in directory org-tree reads via `auth login --directory`,
  `org-tree`, and MCP `get_org_tree`.
- Improved usage analytics with client/session/request IDs, sanitized input
  shape metrics, and client/session summary commands.
- Fixed generated MCP update commands and local setup registration so stale
  sessions refresh `ms365-toolkit-mcp@latest` and keep stale-version warnings
  enabled.

## 0.1.18 - 2026-04-25

- Added diagnostics-focused usage analytics with sanitized Graph endpoint metrics, safe error classification, fail-open logging, and `ms365-toolkit usage health`.
- Improved high-cost paths from usage telemetry: meeting transcript defaults now return smaller result sets, explicit transcript reads fetch by ID directly, MCP Teams search offsets use Microsoft Search pagination directly, and email SharePoint/OneDrive batch downloads dedupe resolved files before downloading.
- Added `download_email_share_links` for CLI and MCP to download all SharePoint/OneDrive files linked from an email body and write supported text extraction sidecars.

## 0.1.17 - 2026-04-23

- Fixed stale-version startup checks so an unwritable local status cache cannot prevent the MCP server from starting.

## 0.1.16 - 2026-04-23

- Added email-body SharePoint/OneDrive link discovery and download support, including `list_email_share_links`, `download_share_link`, `auth login --share-links`, and DOCX text extraction sidecars.
- Added opt-in live MCP stale-version checks at startup and cached `version_warning` fields in tool responses when a running MCP is stale.
- Hardened profile path validation, delegated-user Graph URL construction, guarded-write safety checks, local label UI CSRF protection, dialog invocation, and rate-limit SQL queries.
- Added strict mypy, Bandit, and dependency-audit cleanup for the current codebase.
- Updated dependency constraints to avoid vulnerable `requests` and `pygments` versions.

## 0.1.15 - 2026-04-21

- Added MCP cursor continuation for `search_teams_messages` using Microsoft Search `from` / `size` pagination while keeping local derived Teams searches bounded.
- Added an opt-in real-world MCP smoke script that launches the local stdio server, checks real read-only Graph tools, and prints redacted pass/fail/skip output.
- Added unit coverage for smoke redaction, compact-response validation, continuation calls, optional skips, and exit-code behavior.
- Added MIT licensing, security reporting guidance, contribution guidance, and public package metadata.
- Documented local-first security/privacy expectations and public beta setup guidance.

## 0.1.14 - 2026-04-19

- Added opaque MCP `cursor` / `next_cursor` continuation for Graph-backed email, calendar, Teams chat, Teams team/channel, and channel reply list/search tools.
- Added paged client methods that preserve existing CLI list-returning behavior while exposing Graph `@odata.nextLink` to the MCP layer.
- Kept local derived searches and Microsoft Search API pagination out of this release because they require different cursor semantics.

## 0.1.13 - 2026-04-18

- Added `offset` continuation support to compact MCP list/search tools so callers can page through results after `max_chars` truncation.
- Added `next_offset` and warnings to truncated compact MCP responses.
- Kept full read/detail tools unchanged.

## 0.1.12 - 2026-04-18

- Added compact MCP response budgets for Teams and calendar list/search tools to reduce token pressure.
- Added `ms365-toolkit usage slow` to identify slow tools and large MCP responses from local usage analytics.
- Kept full read/detail tools unchanged so agents can fetch complete records after summary discovery.

## 0.1.11 - 2026-04-18

- Added local-only usage analytics for CLI and MCP calls, including durations, success/failure counts, result-size metrics, truncation counts, and observed toolkit versions.
- Added `ms365-toolkit version`, `ms365-toolkit version --check`, and `ms365-toolkit doctor` for explicit stale-version detection and update guidance.
- Added MCP `get_toolkit_status` for Codex/Claude sessions to inspect installed and latest toolkit versions.
- Added opt-in cache-only MCP startup stale warnings via `MS365_TOOLKIT_WARN_STALE=1`.
- Documented `ms365-toolkit-mcp@latest` as the recommended MCP registration path and kept pinned registration as a reproducible fallback.
- Clarified that existing pinned Codex/Claude registrations should be rerun with `@latest` and active sessions restarted.
