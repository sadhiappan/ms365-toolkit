# Contributing

## Development Setup

Install dependencies:

```bash
uv sync --extra mcp --extra dev
```

Run tests and lint:

```bash
uv run ruff check src tests scripts
uv run mypy src/ms365_toolkit/
uv run pytest -q tests/unit
```

Run local security checks before public-facing changes:

```bash
uvx bandit -q -r src scripts
uv run --with pip-audit pip-audit --local
```

For MCP behavior changes, also run the opt-in real-world smoke test with a local authenticated profile:

```bash
uv run --extra mcp python scripts/smoke_mcp.py --profile default
```

## PR Titles

PR titles follow [Conventional Commits](https://www.conventionalcommits.org/): `type(scope): description`, lowercase, no trailing period. The scope is optional.

- Types: `feat`, `fix`, `perf`, `refactor`, `docs`, `test`, `build`, `ci`, `chore`.
- Scopes: `auth`, `client`, `intelligence`, `safety`, `config`, `mcp`, `cli`, `adapter`, `docs`, `deps`.

```
fix(safety): deny file replacement when the upload directory is a symlink
feat(mcp): list inline Teams chat screenshots
```

Pull requests are squash-merged, so the title becomes the commit on `main`.

## Pull Request Expectations

- Keep changes focused and aligned with existing patterns.
- Add or update tests for behavior changes.
- Update `README.md` and `CHANGELOG.md` for user-facing changes.
- Never commit secrets, profile directories, token caches, mailbox indexes, downloaded files, or private Microsoft 365 content.

## Security and Privacy

Avoid pasting real mailbox data, Teams messages, transcript text, access tokens, tenant-private IDs, or customer content into issues, tests, commits, or PR descriptions.
