from __future__ import annotations

from datetime import UTC, datetime, timedelta
from types import SimpleNamespace
from typing import Any

from ms365_toolkit.auth.tokens import TokenBundle
from ms365_toolkit.mcp import runtime as runtime_module
from ms365_toolkit.mcp.runtime import ReadRuntime


def test_runtime_reuses_token_bundle_until_near_expiry(monkeypatch) -> None:
    calls: list[dict[str, Any]] = []

    class FakeTokenManager:
        def __init__(self, **kwargs: Any) -> None:
            pass

        def get_access_token(
            self,
            *,
            write: bool = False,
            extra_scopes: frozenset[str] | None = None,
        ) -> TokenBundle:
            calls.append({"write": write, "extra_scopes": extra_scopes})
            return TokenBundle(
                access_token=f"token-{len(calls)}",
                scopes=frozenset(),
                expires_at=datetime.now(UTC) + timedelta(hours=1),
            )

    monkeypatch.setattr(runtime_module, "CredentialStore", lambda profile: object())
    monkeypatch.setattr(runtime_module, "TokenManager", FakeTokenManager)

    runtime = ReadRuntime(profile="default", config=object())  # type: ignore[arg-type]

    assert runtime.graph_client().token == "token-1"
    assert runtime.graph_client().token == "token-1"
    assert calls == [{"write": False, "extra_scopes": None}]


def test_runtime_token_cache_separates_write_and_extra_scopes(monkeypatch) -> None:
    calls: list[dict[str, Any]] = []

    class FakeTokenManager:
        def __init__(self, **kwargs: Any) -> None:
            pass

        def get_access_token(
            self,
            *,
            write: bool = False,
            extra_scopes: frozenset[str] | None = None,
        ) -> TokenBundle:
            calls.append({"write": write, "extra_scopes": extra_scopes})
            return TokenBundle(
                access_token=f"token-{len(calls)}",
                scopes=frozenset(),
                expires_at=datetime.now(UTC) + timedelta(hours=1),
            )

    monkeypatch.setattr(runtime_module, "CredentialStore", lambda profile: object())
    monkeypatch.setattr(runtime_module, "TokenManager", FakeTokenManager)

    runtime = ReadRuntime(profile="default", config=object())  # type: ignore[arg-type]

    assert runtime.graph_client().token == "token-1"
    assert runtime.graph_client(write=True).token == "token-2"
    assert runtime.graph_client(extra_scopes=frozenset({"Files.Read"})).token == "token-3"
    assert runtime.graph_client(extra_scopes=frozenset({"files.read"})).token == "token-3"
    assert calls == [
        {"write": False, "extra_scopes": None},
        {"write": True, "extra_scopes": None},
        {"write": False, "extra_scopes": frozenset({"Files.Read"})},
    ]


def test_runtime_refreshes_near_expiry_token(monkeypatch) -> None:
    calls = 0

    class FakeTokenManager:
        def __init__(self, **kwargs: Any) -> None:
            pass

        def get_access_token(
            self,
            *,
            write: bool = False,
            extra_scopes: frozenset[str] | None = None,
        ) -> TokenBundle:
            nonlocal calls
            calls += 1
            return TokenBundle(
                access_token=f"token-{calls}",
                scopes=frozenset(),
                expires_at=datetime.now(UTC) + timedelta(minutes=4 if calls == 1 else 60),
            )

    monkeypatch.setattr(runtime_module, "CredentialStore", lambda profile: object())
    monkeypatch.setattr(runtime_module, "TokenManager", FakeTokenManager)

    runtime = ReadRuntime(profile="default", config=object())  # type: ignore[arg-type]

    assert runtime.graph_client().token == "token-1"
    assert runtime.graph_client().token == "token-2"
    assert calls == 2


def test_runtime_value_cache_reuses_recent_value() -> None:
    runtime = ReadRuntime(profile="default", config=object())  # type: ignore[arg-type]

    runtime.remember_value("teams-search:query", {"items": [1]})

    assert runtime.cached_value("teams-search:query") == {"items": [1]}
    assert runtime.cached_value("missing") is None


def test_runtime_capability_statuses_report_available_scopes(monkeypatch) -> None:
    class FakeTokenManager:
        def __init__(self, **kwargs: Any) -> None:
            pass

        def get_access_token(
            self,
            *,
            write: bool = False,
            extra_scopes: frozenset[str] | None = None,
        ) -> TokenBundle:
            return TokenBundle(
                access_token="token",
                scopes=frozenset(extra_scopes or ()),
                expires_at=datetime(2026, 4, 18, tzinfo=UTC),
            )

    monkeypatch.setattr(runtime_module, "CredentialStore", lambda profile: object())
    monkeypatch.setattr(runtime_module, "TokenManager", FakeTokenManager)
    config = SimpleNamespace(user=SimpleNamespace(endpoint="me"))
    runtime = ReadRuntime(profile="default", config=config)  # type: ignore[arg-type]

    statuses = runtime.capability_statuses()

    assert statuses["meeting_notes"]["status"] == "available"
    assert statuses["teams_files"]["status"] == "available"


def test_runtime_safety_gate_wires_folder_checker(monkeypatch, tmp_path) -> None:
    captured: dict[str, Any] = {}

    class FakeFolderAllowlistChecker:
        def __init__(self, **kwargs: Any) -> None:
            captured.update(kwargs)

    monkeypatch.setattr(runtime_module, "get_profile_dir", lambda profile: tmp_path / profile)
    monkeypatch.setattr(runtime_module, "FolderAllowlistChecker", FakeFolderAllowlistChecker)
    config = SimpleNamespace(
        safety=SimpleNamespace(
            folder_allowlist=("Archive",),
            rate_limits=SimpleNamespace(),
        ),
        config_hash="hash",
        config_mtime=0,
        config_path=tmp_path / "default" / "config.toml",
    )
    runtime = ReadRuntime(profile="default", config=config)  # type: ignore[arg-type]

    gate = runtime.safety_gate()

    assert gate.folder_checker is not None
    assert captured["profile"] == "default"
    assert captured["allowed_folders"] == ("Archive",)
    assert callable(captured["folder_provider"])
