# ms365-toolkit - Build Plan

This is the current agent-facing roadmap for `ms365-toolkit`. It reflects the
state as of `0.5.0`, and replaces
older phase notes.

## Current Status

Shipped capabilities:

- Device-code auth with read, write, Teams channel-message, Teams file, meeting transcript, meeting notes, directory, and SharePoint/OneDrive share-link scopes.
- Core Graph clients for email, calendar, directory org trees, Teams chats/channels, Teams files, meeting transcripts, Copilot meeting notes, and email-body share links.
- CLI tools for auth, email/calendar/directory/Teams reads, attachments, share-link downloads, local mailbox indexing, triage, morning brief, labeling, guarded email draft/reply/reply-all/send, flag/unflag, move/archive, usage analytics, version checks, and doctor output.
- Local stdio MCP server with installable `ms365-toolkit-mcp` wrapper package.
- MCP tools for compact email/calendar/Teams discovery, directory org-tree lookup, full read/get tools, email asset inspection, Teams files, email attachments, email share links, meeting transcripts, meeting notes, guarded email drafts/replies/reply-all drafts/sends, guarded flag/unflag and move/archive actions, `max_chars` budgets, `offset` continuation, Graph `cursor` continuation, and Microsoft Search continuation.
- Guarded email write flow for creating drafts, creating reply drafts, creating reply-all drafts, sending drafts with hash verification, flagging/unflagging messages, and moving/archiving messages.
- Guarded calendar write flow for creating, updating, cancelling, and responding to events, with confirmation dialogs and content-hash checks.
- Safety primitives for domain allowlists, folder allowlists, rate limits, audit logging, canonical hashes, dialog checks, and SafetyGate orchestration.
- Local-only usage analytics for CLI and MCP calls, including client/session/request IDs, sanitized input shape metrics, duration, result size, truncation, error, version, and sanitized Graph endpoint metrics.
- Version-status checks and `@latest` MCP launcher guidance for stale-version detection.
- CI and trusted-publishing release workflows for root and MCP wrapper packages.
- Opt-in real-world MCP smoke script with redacted pass/fail/skip output for core and tiered optional Graph checks.
- Strict mypy, unit-test, dead-code, wheel-build, and read-only MCP smoke baselines are clean when run locally; Bandit and dependency-audit remain expected local checks before release-sensitive work.

Known limitations:

- Cursor support is limited to Graph-backed list/search tools that return `@odata.nextLink` plus Microsoft Search API `search_teams_messages`.
- Local derived searches remain bounded first-page convenience filters.
- MCP is intentionally primitive/user-directed; CLI intelligence workflows are not the next MCP priority.
- Email write support still lacks forward draft.
- Dialog-gated writes (send email, calendar mutations, file replacement) are macOS-only and fail closed elsewhere.
- Config/profile CLI workflow is incomplete.
- The adapter package is present but does not yet provide usable downstream provider implementations.
- CI currently runs version sync, ruff, unit tests, and wheel builds; strict mypy, Bandit, dependency audit, and live smoke checks remain local validation steps.

## Operating Principles

- Prefer primitive, composable tools over opinionated AI workflows in MCP.
- Keep config loading offline-safe: no Graph API calls during parse or validation.
- Never hardcode secrets, tokens, client secrets, or mailbox-derived private data.
- Read/list/search tools should return compact summaries first; full payload hydration belongs in read/get tools.
- Response-size controls must be explicit and agent-friendly: use `max_chars`, `truncated`, and continuation metadata instead of returning bulk JSON.
- Write operations must require a write token, a configured SafetyGate, allowlist checks, rate-limit checks, hash binding, and audit logging.
- Rate limits are charged once per externally invoked user-visible write action, not once per internal sub-step.
- Audit logs and usage analytics must avoid email bodies, transcript text, tokens, cleartext recipients, and other sensitive content.
- Release changes that affect MCP behavior must update `README.md`, `CHANGELOG.md`, package versions, and MCP install/update guidance.
- Public-facing changes should keep `ruff`, strict mypy, Bandit, dependency audit, unit tests, and read-only MCP smoke validation green.

## Backlog

1. Additional guarded email actions

   Add primitive forward draft support. It must use existing SafetyGate patterns, write-token checks, allowlists/rate limits, audit logging, and MCP/CLI surfaces. Acceptance: unit tests cover success, blocked safety paths, rate limits, and MCP serialization.

2. Config and profile CLI commands

   Add `config init`, `config validate`, `config show`, `profile list`, `profile switch`, and `serve` so setup and troubleshooting are self-service from the CLI. Acceptance: commands are offline-safe and never print secrets or tokens.

3. Adapter integration

   Implement read-only email and calendar provider adapters under `src/ms365_toolkit/adapter/`, then validate them in the downstream integration repo. Acceptance: downstream integration can consume email/calendar reads without importing Graph-specific clients directly.

4. Adversarial safety suite

   Add explicit prompt-injection and safety-bypass tests for malicious email/calendar content, domain spoofing, folder escape, hash mismatch, rate-limit concurrency, config TOCTOU, and platform/dialog bypass attempts.

5. CI security gates

   Add strict mypy, Bandit, and dependency audit to GitHub Actions once runtime is acceptable for public PRs.

6. CI maintenance

   Resolve GitHub Actions Node 20 deprecation warnings before GitHub-hosted runners force Node 24 defaults.

7. Private remote MCP evaluation

   Treat remote MCP as a later deployment/productization track. Acceptance for any prototype: per-user delegated Microsoft auth, tenant isolation, audit posture, and local stdio fallback are defined before public exposure.

## Next Recommended Work

Next technical priority: guarded forward draft support.

Why:

- The toolkit direction is primitive/user-directed MCP tools, not opinionated MCP intelligence.
- Email read/search/thread tools are already strong enough for an agent to identify the exact message or thread.
- Forward draft unlocks the remaining daily mailbox workflow while fitting the existing guarded write architecture.

Recommended shape:

- Reuse the existing draft/reply safety patterns while checking forwarded recipients before creating or updating the draft.
- Reuse existing safety, rate-limit, audit, and MCP serialization patterns.
- Keep outputs compact and actionable: draft ID, recipients, subject, content hash, and audit/hash metadata when applicable.

## Validation Checklist

Before committing implementation work:

- Run `git diff --check`.
- Run `uv run ruff check src tests scripts`.
- Run `uv run mypy src/ms365_toolkit/`.
- Run `uv run pytest -q tests/unit`.
- Run `uvx bandit -q -r src scripts`.
- Run `uv run --with pip-audit pip-audit --local`.
- Run `uv run python scripts/check_release_version.py` when package versions change.
- Build both wheels when package or MCP wrapper metadata changes:
  - `uv build --wheel`
  - `uv build --wheel --directory packages/ms365-toolkit-mcp`
- For MCP behavior changes, run `uv run --extra mcp python scripts/smoke_mcp.py --profile default`.
- Update `README.md`, `CHANGELOG.md`, and version pins for published user-facing changes.
