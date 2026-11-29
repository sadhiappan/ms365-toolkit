from __future__ import annotations

from types import SimpleNamespace
from typing import Any

from ms365_toolkit import __version__
from ms365_toolkit.cli import main


def test_cli_usage_summary_logs_usage_event(monkeypatch, capsys) -> None:
    events: list[Any] = []

    class FakeLogger:
        def log(self, event: Any) -> None:
            events.append(event)

    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr("ms365_toolkit.cli.usage.read_usage_events", lambda profile, days: [])
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FakeLogger(),
    )

    exit_code = main(["usage", "summary"])

    assert exit_code == 0
    assert "Events: 0" in capsys.readouterr().out
    assert len(events) == 1
    assert events[0].surface == "cli"
    assert events[0].name == "usage:summary"
    assert events[0].success is True
    assert events[0].input_metrics == {"days": 7, "write_intent": False}


def test_cli_usage_slow_prints_slowest_events(monkeypatch, capsys) -> None:
    events: list[Any] = []

    class FakeLogger:
        def log(self, event: Any) -> None:
            events.append(event)

    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.usage.read_usage_events",
        lambda profile, days: [
            {
                "timestamp": "2026-04-18T00:00:00Z",
                "surface": "mcp",
                "name": "list_events",
                "duration_ms": 42,
                "result_size_chars": 1200,
                "result_item_count": 3,
                "truncated": True,
                "success": True,
            }
        ],
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FakeLogger(),
    )

    exit_code = main(["usage", "slow", "--top", "1"])

    output = capsys.readouterr().out
    assert exit_code == 0
    assert "mcp:list_events duration=42ms chars=1200 items=3 truncated=True success=True" in output
    assert len(events) == 1
    assert events[0].name == "usage:slow"


def test_cli_usage_clients_prints_client_summary(monkeypatch, capsys) -> None:
    events: list[Any] = []

    class FakeLogger:
        def log(self, event: Any) -> None:
            events.append(event)

    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.usage.read_usage_events",
        lambda profile, days: [
            {
                "timestamp": "2026-04-18T00:00:00Z",
                "surface": "mcp",
                "name": "list_events",
                "client_name": "claude",
                "session_id": "session-1",
                "duration_ms": 42,
                "success": True,
            }
        ],
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FakeLogger(),
    )

    exit_code = main(["usage", "clients"])

    output = capsys.readouterr().out
    assert exit_code == 0
    assert "claude count=1 failures=0 sessions=1 avg=42ms p95=42ms" in output
    assert events[0].name == "usage:clients"


def test_cli_usage_summary_filters_current_version_and_client(monkeypatch, capsys) -> None:
    events: list[Any] = []

    class FakeLogger:
        def log(self, event: Any) -> None:
            events.append(event)

    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.usage.read_usage_events",
        lambda profile, days: [
            {
                "timestamp": "2026-04-18T00:00:00Z",
                "version": __version__,
                "client_name": "codex",
                "surface": "mcp",
                "name": "list_events",
                "duration_ms": 10,
                "success": True,
            },
            {
                "timestamp": "2026-04-18T00:00:01Z",
                "version": "0.1.19",
                "client_name": "codex",
                "surface": "mcp",
                "name": "list_events",
                "duration_ms": 20,
                "success": True,
            },
            {
                "timestamp": "2026-04-18T00:00:02Z",
                "version": __version__,
                "client_name": "claude",
                "surface": "mcp",
                "name": "list_events",
                "duration_ms": 30,
                "success": True,
            },
        ],
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FakeLogger(),
    )

    exit_code = main(["usage", "summary", "--version", "current", "--client", "codex"])

    output = capsys.readouterr().out
    assert exit_code == 0
    assert f"Scope: version={__version__} client=codex" in output
    assert "Events: 1" in output
    assert f"Versions: {__version__}=1" in output
    assert events[0].name == "usage:summary"


def test_cli_usage_sessions_prints_session_summary(monkeypatch, capsys) -> None:
    events: list[Any] = []

    class FakeLogger:
        def log(self, event: Any) -> None:
            events.append(event)

    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.usage.read_usage_events",
        lambda profile, days: [
            {
                "timestamp": "2026-04-18T00:00:00Z",
                "surface": "mcp",
                "name": "list_events",
                "client_name": "codex",
                "session_id": "session-1",
                "duration_ms": 42,
                "success": True,
            }
        ],
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FakeLogger(),
    )

    exit_code = main(["usage", "sessions", "--top", "1"])

    output = capsys.readouterr().out
    assert exit_code == 0
    assert "codex session=session-1 count=1 failures=0" in output
    assert events[0].name == "usage:sessions"


def test_cli_usage_health_prints_actionable_report(monkeypatch, capsys) -> None:
    events: list[Any] = []

    class FakeLogger:
        def log(self, event: Any) -> None:
            events.append(event)

    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.usage.read_usage_events",
        lambda profile, days: [
            {
                "timestamp": "2026-04-18T00:00:00Z",
                "surface": "mcp",
                "name": "read_meeting_notes",
                "duration_ms": 500,
                "success": False,
                "error_type": "InsufficientScopesError",
                "error_code": "insufficient_scopes:OnlineMeetingAiInsight.Read.All",
                "result_size_chars": 0,
                "graph_endpoint_counts": {"GET /onlineMeetings": 1},
                "graph_endpoint_duration_ms": {"GET /onlineMeetings": 300},
                "graph_status_counts": {"403:Forbidden": 1},
            }
        ],
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FakeLogger(),
    )

    exit_code = main(["usage", "health", "--top", "1"])

    output = capsys.readouterr().out
    assert exit_code == 0
    assert "Failure hotspots:" in output
    assert "mcp:read_meeting_notes InsufficientScopesError" in output
    assert "Graph hotspots:" in output
    assert "GET /onlineMeetings count=1 duration=300ms" in output
    assert "Graph status hotspots:" in output
    assert "mcp:read_meeting_notes status=403:Forbidden count=1" in output
    assert len(events) == 1
    assert events[0].name == "usage:health"


def test_cli_usage_health_defaults_to_current_version(monkeypatch, capsys) -> None:
    events: list[Any] = []

    class FakeLogger:
        def log(self, event: Any) -> None:
            events.append(event)

    usage_events = [
        {
            "timestamp": "2026-04-18T00:00:00Z",
            "version": "0.1.19",
            "surface": "mcp",
            "name": "search_emails",
            "duration_ms": 500,
            "success": False,
            "error_type": "GraphAPIError",
            "error_code": "400:BadRequest",
            "result_size_chars": 0,
        },
        {
            "timestamp": "2026-04-18T00:00:01Z",
            "version": __version__,
            "surface": "mcp",
            "name": "read_meeting_notes",
            "duration_ms": 300,
            "success": False,
            "error_type": "AuthenticationError",
            "error_code": "interactive_required",
            "result_size_chars": 0,
        },
    ]
    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.usage.read_usage_events",
        lambda profile, days: usage_events,
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FakeLogger(),
    )

    assert main(["usage", "health", "--top", "5"]) == 0
    output = capsys.readouterr().out
    assert f"Scope: current version {__version__}" in output
    assert "mcp:read_meeting_notes AuthenticationError code=interactive_required" in output
    assert "Harden email search query fallback" not in output

    assert main(["usage", "health", "--scope", "all", "--top", "5"]) == 0
    output = capsys.readouterr().out
    assert "Scope: all matching events" in output
    assert "Harden email search query fallback" in output
    assert events[0].name == "usage:health"


def test_cli_usage_health_falls_back_when_current_version_has_no_events(
    monkeypatch,
    capsys,
) -> None:
    class FakeLogger:
        def log(self, event: Any) -> None:
            pass

    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.usage.read_usage_events",
        lambda profile, days: [
            {
                "timestamp": "2026-04-18T00:00:00Z",
                "version": "0.1.19",
                "surface": "mcp",
                "name": "search_emails",
                "duration_ms": 500,
                "success": True,
                "result_size_chars": 0,
            }
        ],
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FakeLogger(),
    )

    assert main(["usage", "health"]) == 0

    output = capsys.readouterr().out
    assert "Scope: all matching events" in output
    assert f"No current-version events for {__version__}; showing all matching events." in output
    assert "Events: 1" in output


def test_cli_usage_logging_failure_is_non_fatal(monkeypatch, capsys) -> None:
    class FailingLogger:
        def log(self, event: Any) -> None:
            raise PermissionError("readonly")

    monkeypatch.setattr(
        "ms365_toolkit.cli.load_config",
        lambda profile: SimpleNamespace(profile=profile),
    )
    monkeypatch.setattr("ms365_toolkit.cli.usage.read_usage_events", lambda profile, days: [])
    monkeypatch.setattr(
        "ms365_toolkit.cli.UsageLogger.for_profile",
        lambda profile: FailingLogger(),
    )

    exit_code = main(["usage", "summary"])

    captured = capsys.readouterr()
    assert exit_code == 0
    assert "Events: 0" in captured.out
    assert "Warning: usage logging failed" in captured.err
