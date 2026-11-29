from __future__ import annotations

from pathlib import Path


def test_setup_mcp_registers_client_identity_env() -> None:
    script = Path("scripts/setup_mcp.sh").read_text(encoding="utf-8")

    assert '--env "MS365_TOOLKIT_CLIENT=codex"' in script
    assert '--env "MS365_TOOLKIT_WARN_STALE=1"' in script
    assert '-e "MS365_TOOLKIT_CLIENT=claude"' in script
    assert '-e "MS365_TOOLKIT_WARN_STALE=1"' in script
