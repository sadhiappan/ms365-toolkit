from __future__ import annotations

import json
import stat
from datetime import UTC, datetime, timedelta

from ms365_toolkit.usage import (
    UsageEvent,
    UsageLogger,
    build_input_metrics,
    filter_usage_events,
    is_test_shaped_event,
    prune_test_events,
    read_usage_events,
    record_graph_request,
    sanitize_graph_endpoint,
    start_usage_recording,
    stop_usage_recording,
    summarize_clients,
    summarize_errors,
    summarize_health,
    summarize_sessions,
    summarize_slow,
    summarize_tools,
    summarize_usage,
    usage_client_name,
    usage_error_code,
)


def test_usage_client_name_falls_back_to_cli_surface(monkeypatch) -> None:
    monkeypatch.delenv("MS365_TOOLKIT_CLIENT", raising=False)
    assert usage_client_name(surface="cli") == "cli"
    assert usage_client_name(surface="mcp") == "unknown"


def test_build_usage_event_records_token_estimate_and_annotations() -> None:
    from ms365_toolkit.usage import (
        add_usage_annotation,
        build_usage_event,
        current_usage_annotations,
        start_usage_annotations,
        usage_start,
    )

    start_usage_annotations()
    add_usage_annotation("body_source", "unique_body")
    add_usage_annotation("response_truncated", True)

    event = build_usage_event(
        profile="default",
        surface="mcp",
        name="read_conversation_thread",
        start=usage_start(),
        success=True,
        result={"messages": ["x" * 400]},
        annotations=current_usage_annotations(),
    )

    assert event.result_size_chars is not None
    assert event.result_token_estimate == event.result_size_chars // 4
    assert event.annotations == {"body_source": "unique_body", "response_truncated": True}
    from ms365_toolkit.usage import clear_usage_annotations

    clear_usage_annotations()


def test_add_usage_annotation_is_noop_outside_scope() -> None:
    from ms365_toolkit.usage import (
        add_usage_annotation,
        clear_usage_annotations,
        current_usage_annotations,
    )

    clear_usage_annotations()
    # Must not raise or record when no scope is active.
    add_usage_annotation("k", "v")
    assert current_usage_annotations() is None


def test_prune_test_events_removes_only_test_shaped(tmp_path, monkeypatch) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.usage.get_profile_dir",
        lambda profile: tmp_path / profile,
    )
    path = tmp_path / "default" / "usage" / "events.jsonl"
    path.parent.mkdir(parents=True)
    rows = [
        # test-shaped: mcp, no graph activity, unattributed, non-local tool
        {"surface": "mcp", "name": "search_emails", "client_name": "unknown",
         "timestamp": "2026-05-01T00:00:00Z"},
        # real codex traffic with graph activity -> keep
        {"surface": "mcp", "name": "search_emails", "client_name": "codex",
         "graph_request_count": 1, "timestamp": "2026-05-01T00:01:00Z"},
        # real early failure attributed to codex (no graph) -> keep
        {"surface": "mcp", "name": "read_email", "client_name": "codex",
         "timestamp": "2026-05-01T00:02:00Z"},
        # local-only tool without graph -> keep
        {"surface": "mcp", "name": "get_toolkit_status", "client_name": "unknown",
         "timestamp": "2026-05-01T00:03:00Z"},
        # CLI event -> keep
        {"surface": "cli", "name": "inbox", "timestamp": "2026-05-01T00:04:00Z"},
    ]
    path.write_text("\n".join(json.dumps(r) for r in rows) + "\n", encoding="utf-8")

    dry = prune_test_events("default", apply=False)
    assert dry["removed"] == 1
    assert dry["applied"] is False
    assert path.read_text(encoding="utf-8").count("\n") == 5  # unchanged

    applied = prune_test_events("default", apply=True)
    assert applied["removed"] == 1
    assert applied["kept"] == 4
    assert applied["applied"] is True
    assert applied["backup_path"] is not None
    remaining = [json.loads(line) for line in path.read_text().splitlines()]
    assert all(not is_test_shaped_event(row) for row in remaining)
    assert len(remaining) == 4


def test_usage_logger_writes_jsonl_with_private_permissions(tmp_path, monkeypatch) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.usage.get_profile_dir",
        lambda profile: tmp_path / profile,
    )
    logger = UsageLogger.for_profile("default")

    logger.log(
        UsageEvent(
            profile="default",
            surface="mcp",
            name="search_emails",
            version="0.1.10",
            duration_ms=12,
            success=True,
            timestamp=datetime(2026, 4, 18, tzinfo=UTC),
            result_size_chars=240,
            result_item_count=2,
            truncated=False,
        )
    )

    path = tmp_path / "default" / "usage" / "events.jsonl"
    payload = json.loads(path.read_text(encoding="utf-8"))
    assert payload["name"] == "search_emails"
    assert payload["client_name"] == "unknown"
    assert isinstance(payload["session_id"], str)
    assert isinstance(payload["request_id"], str)
    assert payload["result_item_count"] == 2
    assert stat.S_IMODE(path.stat().st_mode) == 0o600
    serialized = path.read_text(encoding="utf-8")
    assert "subject" not in serialized
    assert "recipient" not in serialized
    assert "message_id" not in serialized


def test_usage_client_name_uses_sanitized_environment(monkeypatch) -> None:
    monkeypatch.setenv("MS365_TOOLKIT_CLIENT", "Claude Desktop!")

    assert usage_client_name() == "claude-desktop"


def test_filter_usage_events_matches_version_client_surface_and_name() -> None:
    events = [
        {
            "version": "0.1.20",
            "client_name": "codex",
            "surface": "mcp",
            "name": "search_emails",
        },
        {
            "version": "0.1.19",
            "client_name": "claude",
            "surface": "mcp",
            "name": "search_emails",
        },
        {
            "version": "0.1.20",
            "client_name": "codex",
            "surface": "cli",
            "name": "usage:health",
        },
    ]

    assert filter_usage_events(events, version="current", current_version="0.1.20") == [
        events[0],
        events[2],
    ]
    assert filter_usage_events(events, client="codex", surface="mcp") == [events[0]]
    assert filter_usage_events(events, name="mcp:search_emails") == [events[0], events[1]]
    assert filter_usage_events(events, name="usage:health") == [events[2]]


def test_build_input_metrics_redacts_raw_values() -> None:
    metrics = build_input_metrics(
        {
            "query": "private search",
            "message_id": "msg-secret",
            "top": 5,
            "max_chars": 20_000,
            "max_body_chars": 4_000,
            "cursor": "opaque",
            "offset": 10,
            "include_inline": True,
            "dest_path": "../private",
            "body": "<p>secret</p>",
        }
    )

    assert metrics == {
        "top": 5,
        "max_chars": 20_000,
        "max_body_chars": 4_000,
        "has_cursor": True,
        "has_offset": True,
        "include_inline": True,
        "has_dest_path": True,
        "has_query": True,
        "has_message_id": True,
        "has_body": True,
    }
    assert "private search" not in json.dumps(metrics)
    assert "msg-secret" not in json.dumps(metrics)
    assert "../private" not in json.dumps(metrics)


def test_usage_error_code_classifies_value_errors_without_raw_values() -> None:
    cases = [
        (
            ValueError("dest_path must stay under profile downloads"),
            "invalid_input:dest_path_outside_profile_downloads",
        ),
        (
            ValueError(
                "dest_path must be a relative path under the active profile downloads "
                "directory: /tmp/profile/downloads/share-links"
            ),
            "invalid_input:dest_path_outside_profile_downloads",
        ),
        (
            ValueError("message_ref is unknown or expired; rerun search"),
            "invalid_input:unknown_message_ref",
        ),
        (ValueError("cursor signature is invalid"), "invalid_input:cursor"),
        (ValueError("query must be a non-empty string"), "invalid_input:missing_query"),
    ]

    for exc, expected in cases:
        assert usage_error_code(exc) == expected


def test_usage_logger_rotates(tmp_path) -> None:
    logger = UsageLogger(tmp_path / "events.jsonl", max_bytes=120, backup_count=2)

    for index in range(3):
        logger.log(
            UsageEvent(
                profile="default",
                surface="cli",
                name=f"command-{index}",
                version="0.1.10",
                duration_ms=1,
                success=True,
                timestamp=datetime(2026, 4, 18, tzinfo=UTC),
            )
        )

    assert (tmp_path / "events.jsonl").exists()
    assert (tmp_path / "events.jsonl.1").exists()


def test_usage_summaries_ignore_malformed_lines_and_filter_by_days(tmp_path, monkeypatch) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.usage.get_profile_dir",
        lambda profile: tmp_path / profile,
    )
    path = tmp_path / "default" / "usage" / "events.jsonl"
    path.parent.mkdir(parents=True)
    now = datetime(2026, 4, 18, tzinfo=UTC)
    path.write_text(
        "\n".join(
            [
                "{bad json",
                json.dumps(
                    {
                        "timestamp": (now - timedelta(days=1)).isoformat(),
                        "profile": "default",
                        "surface": "mcp",
                        "name": "search_emails",
                        "version": "0.1.10",
                        "duration_ms": 10,
                        "success": True,
                        "result_size_chars": 100,
                        "result_item_count": 2,
                        "truncated": True,
                    }
                ),
                json.dumps(
                    {
                        "timestamp": (now - timedelta(days=2)).isoformat(),
                        "profile": "default",
                        "surface": "cli",
                        "name": "send-email-draft",
                        "version": "0.1.9",
                        "duration_ms": 30,
                        "success": False,
                        "result_size_chars": 20,
                        "result_item_count": 1,
                        "error_type": "SafetyDeniedError",
                        "error_code": "allowlist_denied",
                    }
                ),
                json.dumps(
                    {
                        "timestamp": (now - timedelta(days=20)).isoformat(),
                        "profile": "default",
                        "surface": "cli",
                        "name": "old",
                        "duration_ms": 999,
                        "success": True,
                    }
                ),
            ]
        ),
        encoding="utf-8",
    )

    events = read_usage_events("default", days=7, now=now)
    summary = summarize_usage(events)
    tools = summarize_tools(events)
    errors = summarize_errors(events)
    slow = summarize_slow(events, limit=1)
    clients = summarize_clients(events)
    sessions = summarize_sessions(events, limit=5)

    assert len(events) == 2
    assert summary["failures"] == 1
    assert summary["truncated_count"] == 1
    assert summary["total_mcp_result_chars"] == 100
    assert summary["versions"] == {"0.1.10": 1, "0.1.9": 1}
    assert slow == [
        {
            "timestamp": (now - timedelta(days=2)).isoformat(),
            "name": "cli:send-email-draft",
            "duration_ms": 30,
            "result_size_chars": 20,
            "result_item_count": 1,
            "truncated": False,
            "success": False,
        }
    ]
    assert [item["name"] for item in tools] == ["cli:send-email-draft", "mcp:search_emails"]
    assert errors == [
        {
            "error_type": "SafetyDeniedError",
            "error_code": "allowlist_denied",
            "count": 1,
            "latest_timestamp": (now - timedelta(days=2)).isoformat(),
            "names": ["cli:send-email-draft"],
        }
    ]
    assert clients == [
        {
            "client_name": "unknown",
            "count": 2,
            "failures": 1,
            "sessions": 0,
            "avg_duration_ms": 20,
            "p95_duration_ms": 30,
        }
    ]
    assert sessions[0]["client_name"] == "unknown"
    assert sessions[0]["session_id"] == "unknown"
    assert sessions[0]["count"] == 2


def test_usage_recording_captures_sanitized_graph_metrics() -> None:
    token = start_usage_recording()

    record_graph_request(
        method="GET",
        url=(
            "https://graph.microsoft.com/v1.0/me/messages/"
            "AAMkAGNkZGIwOGUzLTRlNDctNGFlYi04MzYwLTg0ZjY4MTNmYmE4Nw=="
            "?$select=subject"
        ),
        status="2xx",
        duration_ms=42,
        retry_count=1,
    )

    metrics = stop_usage_recording(token)

    assert metrics["graph_request_count"] == 1
    assert metrics["graph_duration_ms"] == 42
    assert metrics["graph_retry_count"] == 1
    assert metrics["graph_status_counts"] == {"2xx": 1}
    assert metrics["graph_endpoint_counts"] == {"GET /me/messages/{id}": 1}
    assert metrics["graph_endpoint_duration_ms"] == {"GET /me/messages/{id}": 42}


def test_sanitize_graph_endpoint_removes_urls_queries_and_identifiers() -> None:
    endpoint = sanitize_graph_endpoint(
        "GET",
        "https://graph.microsoft.com/v1.0/users/leader%40example.com/messages/msg-123"
        "/attachments/att-456?$select=name",
    )

    assert endpoint == "GET /users/{id}/messages/{id}/attachments/{id}"
    assert "leader" not in endpoint
    assert "msg-123" not in endpoint
    assert "$select" not in endpoint


def test_sanitize_graph_endpoint_keeps_reply_all_action() -> None:
    endpoint = sanitize_graph_endpoint(
        "POST",
        "https://graph.microsoft.com/v1.0/me/messages/msg-123/createReplyAll",
    )

    assert endpoint == "POST /me/messages/{id}/createreplyall"


def test_summarize_health_reports_hotspots() -> None:
    events = [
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
        },
        {
            "timestamp": "2026-04-18T00:01:00Z",
            "surface": "mcp",
            "name": "search_emails",
            "duration_ms": 100,
            "success": True,
            "result_size_chars": 50_000,
            "result_item_count": 10,
            "truncated": True,
        },
    ]

    report = summarize_health(events, limit=1)

    assert report["summary"]["total_events"] == 2
    assert report["failure_hotspots"][0]["name"] == "mcp:read_meeting_notes"
    assert report["large_responses"][0]["name"] == "mcp:search_emails"
    assert report["graph_hotspots"][0]["endpoint"] == "GET /onlineMeetings"
    assert report["graph_status_hotspots"][0]["status"] == "403:Forbidden"
    assert "recommendations" in report


def test_summarize_health_recommends_common_fixes() -> None:
    events = [
        {
            "timestamp": "2026-04-18T00:00:00Z",
            "surface": "mcp",
            "name": "read_conversation_thread",
            "version": "0.1.18",
            "duration_ms": 300,
            "success": False,
            "error_type": "GraphAPIError",
            "error_code": "400:InefficientFilter",
        },
        {
            "timestamp": "2026-04-18T00:01:00Z",
            "surface": "mcp",
            "name": "search_emails",
            "version": "0.1.19",
            "duration_ms": 200,
            "success": False,
            "error_type": "GraphAPIError",
            "error_code": "400:BadRequest",
            "graph_status_counts": {"2xx": 1, "400:BadRequest": 1},
        },
        {
            "timestamp": "2026-04-18T00:01:30Z",
            "surface": "mcp",
            "name": "download_share_link",
            "version": "0.1.19",
            "duration_ms": 50,
            "success": False,
            "error_type": "ValueError",
            "error_code": "invalid_input:dest_path_outside_profile_downloads",
        },
        {
            "timestamp": "2026-04-18T00:02:00Z",
            "surface": "mcp",
            "name": "read_email_attachment",
            "version": "0.1.19",
            "duration_ms": 400,
            "success": True,
            "result_size_chars": 150_000,
        },
    ]

    report = summarize_health(events, limit=10)

    assert any("Restart stale MCP sessions" in item for item in report["recommendations"])
    assert any("conversation thread" in item for item in report["recommendations"])
    assert any("email search" in item for item in report["recommendations"])
    assert any("profile downloads" in item for item in report["recommendations"])
    assert any("staged reads" in item for item in report["recommendations"])
