from __future__ import annotations

import json
import os
import re
import uuid
from contextvars import ContextVar, Token
from dataclasses import dataclass
from datetime import UTC, datetime, timedelta
from math import ceil
from time import perf_counter
from typing import Any, TypedDict, cast
from urllib import parse

from ms365_toolkit import __version__
from ms365_toolkit.config.loader import get_profile_dir


class ResultMetrics(TypedDict):
    result_size_chars: int | None
    result_item_count: int | None
    truncated: bool | None


class GraphUsageMetrics(TypedDict):
    graph_request_count: int | None
    graph_duration_ms: int | None
    graph_retry_count: int | None
    graph_status_counts: dict[str, int] | None
    graph_endpoint_counts: dict[str, int] | None
    graph_endpoint_duration_ms: dict[str, int] | None


InputMetrics = dict[str, bool | int | str]


@dataclass(frozen=True)
class UsageEvent:
    profile: str
    surface: str
    name: str
    version: str
    duration_ms: int
    success: bool
    timestamp: datetime
    error_type: str | None = None
    error_code: str | None = None
    client_name: str = "unknown"
    session_id: str = ""
    request_id: str = ""
    write_intent: bool = False
    input_metrics: InputMetrics | None = None
    result_size_chars: int | None = None
    result_item_count: int | None = None
    truncated: bool | None = None
    graph_request_count: int | None = None
    graph_duration_ms: int | None = None
    graph_retry_count: int | None = None
    graph_status_counts: dict[str, int] | None = None
    graph_endpoint_counts: dict[str, int] | None = None
    graph_endpoint_duration_ms: dict[str, int] | None = None
    # Rough token estimate for the serialized result (chars / 4). Precomputed so
    # the improvement loop can reason about token cost without re-deriving it.
    result_token_estimate: int | None = None
    # Free-form, per-call signals attached by tools during execution (e.g.
    # {"body_source": "unique_body", "response_clamped": true, "cache_hit": true}).
    # New signals can be added without changing this schema — see
    # add_usage_annotation(). Values must be JSON-serializable scalars.
    annotations: dict[str, Any] | None = None


@dataclass
class UsageRecorder:
    request_count: int = 0
    duration_ms: int = 0
    retry_count: int = 0
    status_counts: dict[str, int] | None = None
    endpoint_counts: dict[str, int] | None = None
    endpoint_duration_ms: dict[str, int] | None = None

    def record(
        self,
        *,
        endpoint: str,
        status: str,
        duration_ms: int,
        retry_count: int,
    ) -> None:
        self.request_count += 1
        self.duration_ms += max(0, duration_ms)
        self.retry_count += max(0, retry_count)
        if self.status_counts is None:
            self.status_counts = {}
        if self.endpoint_counts is None:
            self.endpoint_counts = {}
        if self.endpoint_duration_ms is None:
            self.endpoint_duration_ms = {}
        self.status_counts[status] = self.status_counts.get(status, 0) + 1
        self.endpoint_counts[endpoint] = self.endpoint_counts.get(endpoint, 0) + 1
        self.endpoint_duration_ms[endpoint] = (
            self.endpoint_duration_ms.get(endpoint, 0) + max(0, duration_ms)
        )


_ACTIVE_RECORDER: ContextVar[UsageRecorder | None] = ContextVar(
    "ms365_toolkit_usage_recorder",
    default=None,
)
# Per-call telemetry annotations. Tools call add_usage_annotation() during
# execution; the surrounding tool wrapper starts/stops the scope and folds the
# collected annotations into the emitted UsageEvent. This is the extension point
# for future telemetry: add a new annotation key at the point of interest, no
# schema change required.
_ACTIVE_ANNOTATIONS: ContextVar[dict[str, Any] | None] = ContextVar(
    "ms365_toolkit_usage_annotations",
    default=None,
)
_SESSION_ID = uuid.uuid4().hex


def start_usage_annotations() -> Token[dict[str, Any] | None]:
    return _ACTIVE_ANNOTATIONS.set({})


def add_usage_annotation(key: str, value: Any) -> None:
    """Attach a signal to the in-flight tool call's telemetry event.

    No-op when called outside a tool scope, so client code can annotate
    unconditionally. Values should be JSON-serializable scalars.
    """
    annotations = _ACTIVE_ANNOTATIONS.get()
    if annotations is not None:
        annotations[key] = value


def current_usage_annotations() -> dict[str, Any] | None:
    """Snapshot the annotations collected so far in the active scope."""
    annotations = _ACTIVE_ANNOTATIONS.get()
    return dict(annotations) if annotations else None


def clear_usage_annotations() -> None:
    """End the active annotation scope. Called after a tool call is logged so a
    later call outside a scope sees no leftover annotations."""
    _ACTIVE_ANNOTATIONS.set(None)


@dataclass
class UsageLogger:
    path: os.PathLike[str] | str
    max_bytes: int = 10 * 1024 * 1024
    backup_count: int = 5

    @classmethod
    def for_profile(cls, profile: str) -> UsageLogger:
        return cls(get_profile_dir(profile) / "usage" / "events.jsonl")

    def __post_init__(self) -> None:
        self.path = os.fspath(self.path)
        os.makedirs(os.path.dirname(self.path), mode=0o700, exist_ok=True)

    def log(self, event: UsageEvent) -> None:
        payload = _event_payload(event)
        encoded = json.dumps(payload, separators=(",", ":"), sort_keys=True).encode("utf-8")
        self._rotate_if_needed(len(encoded) + 1)
        fd = os.open(self.path, os.O_WRONLY | os.O_CREAT | os.O_APPEND, 0o600)
        try:
            os.write(fd, encoded + b"\n")
        finally:
            os.close(fd)
        os.chmod(self.path, 0o600)

    def _rotate_if_needed(self, incoming_bytes: int) -> None:
        if not os.path.exists(self.path):
            return
        if os.path.getsize(self.path) + incoming_bytes <= self.max_bytes:
            return
        oldest = f"{self.path}.{self.backup_count}"
        if os.path.exists(oldest):
            os.unlink(oldest)
        for index in range(self.backup_count - 1, 0, -1):
            source = f"{self.path}.{index}"
            target = f"{self.path}.{index + 1}"
            if os.path.exists(source):
                os.replace(source, target)
        os.replace(self.path, f"{self.path}.1")


def start_usage_recording() -> Token[UsageRecorder | None]:
    return _ACTIVE_RECORDER.set(UsageRecorder())


def stop_usage_recording(token: Token[UsageRecorder | None]) -> GraphUsageMetrics:
    recorder = _ACTIVE_RECORDER.get()
    _ACTIVE_RECORDER.reset(token)
    return _recorder_metrics(recorder)


def record_graph_request(
    *,
    method: str,
    url: str,
    status: str,
    duration_ms: int,
    retry_count: int = 0,
) -> None:
    recorder = _ACTIVE_RECORDER.get()
    if recorder is None:
        return
    recorder.record(
        endpoint=sanitize_graph_endpoint(method, url),
        status=status,
        duration_ms=duration_ms,
        retry_count=retry_count,
    )


def sanitize_graph_endpoint(method: str, url: str) -> str:
    parsed = parse.urlparse(url)
    segments = [item for item in parsed.path.split("/") if item]
    if segments and segments[0].lower() in {"v1.0", "beta"}:
        segments = segments[1:]
    sanitized = [
        _sanitize_graph_segment(segment, index, segments)
        for index, segment in enumerate(segments)
    ]
    return f"{method.upper()} /{'/'.join(sanitized)}"


def usage_start() -> float:
    return perf_counter()


def duration_ms(start: float) -> int:
    return max(0, int((perf_counter() - start) * 1000))


def build_usage_event(
    *,
    profile: str,
    surface: str,
    name: str,
    start: float,
    success: bool,
    error_type: str | None = None,
    error_code: str | None = None,
    write_intent: bool = False,
    input_metrics: InputMetrics | None = None,
    result: Any = None,
    graph_metrics: GraphUsageMetrics | None = None,
    annotations: dict[str, Any] | None = None,
) -> UsageEvent:
    result_metrics = _result_metrics(result)
    graph_metrics = graph_metrics or _empty_graph_metrics()
    result_size = result_metrics["result_size_chars"]
    token_estimate = None if result_size is None else result_size // 4
    return UsageEvent(
        profile=profile,
        surface=surface,
        name=name,
        version=__version__,
        duration_ms=duration_ms(start),
        success=success,
        timestamp=datetime.now(UTC),
        error_type=error_type,
        error_code=error_code,
        client_name=usage_client_name(surface=surface),
        session_id=_SESSION_ID,
        request_id=uuid.uuid4().hex,
        write_intent=write_intent,
        input_metrics=input_metrics,
        result_size_chars=result_metrics["result_size_chars"],
        result_item_count=result_metrics["result_item_count"],
        truncated=result_metrics["truncated"],
        graph_request_count=graph_metrics["graph_request_count"],
        graph_duration_ms=graph_metrics["graph_duration_ms"],
        graph_retry_count=graph_metrics["graph_retry_count"],
        graph_status_counts=graph_metrics["graph_status_counts"],
        graph_endpoint_counts=graph_metrics["graph_endpoint_counts"],
        graph_endpoint_duration_ms=graph_metrics["graph_endpoint_duration_ms"],
        result_token_estimate=token_estimate,
        annotations=annotations,
    )


def usage_client_name(*, surface: str | None = None) -> str:
    raw = os.environ.get("MS365_TOOLKIT_CLIENT", "").strip().lower()
    if not raw:
        # Fall back to the surface so CLI invocations are attributed to "cli"
        # instead of the ambiguous "unknown" bucket.
        return "cli" if surface == "cli" else "unknown"
    sanitized = re.sub(r"[^a-z0-9_.-]+", "-", raw).strip("-._")
    return sanitized[:40] or "unknown"


def build_input_metrics(values: dict[str, Any]) -> InputMetrics:
    metrics: InputMetrics = {}
    for field in ("top", "max_chars", "max_body_chars", "report_depth", "max_nodes", "days"):
        value = values.get(field)
        if isinstance(value, bool):
            continue
        if isinstance(value, int) and value >= 0:
            metrics[field] = min(value, 1_000_000)
    limit = values.get("limit")
    if isinstance(limit, int) and not isinstance(limit, bool) and limit >= 0:
        metrics["result_limit"] = min(limit, 1_000_000)
    if values.get("cursor") is not None:
        metrics["has_cursor"] = bool(values.get("cursor"))
    if values.get("offset") is not None or values.get("skip") is not None:
        metrics["has_offset"] = True
    for field in (
        "include_inline",
        "write_intent",
        "sync_index",
        "include_latest",
        "include_channel_messages",
        "include_files",
        "include_share_links",
        "include_ids",
    ):
        if field in values and isinstance(values[field], bool):
            metrics[field] = values[field]
    for field in (
        "query",
        "message_id",
        "message_ref",
        "event_id",
        "transcript_id",
        "conversation_id",
        "draft_id",
        "chat_id",
        "team_id",
        "channel_id",
        "attachment_id",
        "online_meeting_id",
        "join_web_url",
        "url",
        "dest_path",
        "output_dir",
        "body",
        "body_file",
    ):
        if field in values:
            metrics[f"has_{field}"] = bool(values[field])
    return metrics


def read_usage_events(
    profile: str,
    *,
    days: int,
    now: datetime | None = None,
) -> list[dict[str, Any]]:
    cutoff = (now or datetime.now(UTC)) - timedelta(days=days)
    events: list[dict[str, Any]] = []
    for path in _usage_event_paths(profile):
        if not os.path.exists(path):
            continue
        with open(path, encoding="utf-8") as handle:
            for line in handle:
                try:
                    payload = json.loads(line)
                    timestamp = _parse_timestamp(payload.get("timestamp"))
                except (json.JSONDecodeError, TypeError, ValueError):
                    continue
                if timestamp >= cutoff:
                    events.append(payload)
    return sorted(events, key=lambda item: str(item.get("timestamp", "")))


def normalize_usage_version_filter(
    version: str | None,
    *,
    current_version: str = __version__,
) -> str | None:
    if version is None:
        return None
    normalized = version.strip()
    if not normalized:
        return None
    if normalized.lower() == "current":
        return current_version
    return normalized


def filter_usage_events(
    events: list[dict[str, Any]],
    *,
    version: str | None = None,
    client: str | None = None,
    surface: str | None = None,
    name: str | None = None,
    current_version: str = __version__,
) -> list[dict[str, Any]]:
    version_filter = normalize_usage_version_filter(
        version,
        current_version=current_version,
    )
    client_filter = _normalized_optional_filter(client)
    surface_filter = _normalized_optional_filter(surface)
    name_filter = _normalized_optional_filter(name)
    filtered: list[dict[str, Any]] = []
    for event in events:
        if version_filter and event.get("version") != version_filter:
            continue
        if (
            client_filter
            and _safe_label(event.get("client_name"), default="unknown") != client_filter
        ):
            continue
        if (
            surface_filter
            and _safe_label(event.get("surface"), default="unknown") != surface_filter
        ):
            continue
        if name_filter and not _usage_name_matches(event, name_filter):
            continue
        filtered.append(event)
    return filtered


def summarize_usage(events: list[dict[str, Any]]) -> dict[str, Any]:
    durations = [_int_value(item.get("duration_ms")) for item in events]
    failures = [item for item in events if not bool(item.get("success"))]
    versions: dict[str, int] = {}
    for event in events:
        version = event.get("version")
        if isinstance(version, str) and version:
            versions[version] = versions.get(version, 0) + 1
    return {
        "total_events": len(events),
        "successes": len(events) - len(failures),
        "failures": len(failures),
        "failure_rate": (len(failures) / len(events)) if events else 0.0,
        "avg_duration_ms": _average(durations),
        "p95_duration_ms": _percentile(durations, 95),
        "truncated_count": sum(1 for item in events if bool(item.get("truncated"))),
        "total_mcp_result_chars": sum(
            _int_value(item.get("result_size_chars"))
            for item in events
            if item.get("surface") == "mcp"
        ),
        "versions": dict(sorted(versions.items())),
    }


def summarize_tools(events: list[dict[str, Any]]) -> list[dict[str, Any]]:
    grouped: dict[str, list[dict[str, Any]]] = {}
    for event in events:
        key = f"{event.get('surface', 'unknown')}:{event.get('name', 'unknown')}"
        grouped.setdefault(key, []).append(event)
    summaries: list[dict[str, Any]] = []
    for key, items in sorted(grouped.items()):
        durations = [_int_value(item.get("duration_ms")) for item in items]
        failures = [item for item in items if not bool(item.get("success"))]
        summaries.append(
            {
                "name": key,
                "count": len(items),
                "failures": len(failures),
                "avg_duration_ms": _average(durations),
                "p95_duration_ms": _percentile(durations, 95),
                "max_result_chars": max(
                    (_int_value(item.get("result_size_chars")) for item in items),
                    default=0,
                ),
                "truncated_count": sum(1 for item in items if bool(item.get("truncated"))),
            }
        )
    return summaries


def summarize_clients(events: list[dict[str, Any]]) -> list[dict[str, Any]]:
    grouped: dict[str, list[dict[str, Any]]] = {}
    for event in events:
        client = _safe_label(event.get("client_name"), default="unknown")
        grouped.setdefault(client, []).append(event)
    rows: list[dict[str, Any]] = []
    for client, items in sorted(grouped.items()):
        durations = [_int_value(item.get("duration_ms")) for item in items]
        failures = [item for item in items if not bool(item.get("success"))]
        sessions = {
            value
            for item in items
            if isinstance((value := item.get("session_id")), str) and value
        }
        rows.append(
            {
                "client_name": client,
                "count": len(items),
                "failures": len(failures),
                "sessions": len(sessions),
                "avg_duration_ms": _average(durations),
                "p95_duration_ms": _percentile(durations, 95),
            }
        )
    rows.sort(key=lambda item: (item["count"], item["client_name"]), reverse=True)
    return rows


def summarize_sessions(events: list[dict[str, Any]], *, limit: int) -> list[dict[str, Any]]:
    if limit <= 0:
        raise ValueError("limit must be a positive integer")
    grouped: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for event in events:
        client = _safe_label(event.get("client_name"), default="unknown")
        session_id = _safe_label(event.get("session_id"), default="unknown")
        grouped.setdefault((client, session_id), []).append(event)
    rows: list[dict[str, Any]] = []
    for (client, session_id), items in grouped.items():
        durations = [_int_value(item.get("duration_ms")) for item in items]
        failures = [item for item in items if not bool(item.get("success"))]
        rows.append(
            {
                "client_name": client,
                "session_id": session_id,
                "count": len(items),
                "failures": len(failures),
                "first_timestamp": min(str(item.get("timestamp", "")) for item in items),
                "latest_timestamp": max(str(item.get("timestamp", "")) for item in items),
                "avg_duration_ms": _average(durations),
                "p95_duration_ms": _percentile(durations, 95),
            }
        )
    rows.sort(key=lambda item: (item["latest_timestamp"], item["count"]), reverse=True)
    return rows[:limit]


def summarize_slow(events: list[dict[str, Any]], *, limit: int) -> list[dict[str, Any]]:
    if limit <= 0:
        raise ValueError("limit must be a positive integer")
    rows: list[dict[str, Any]] = []
    for event in events:
        rows.append(
            {
                "timestamp": str(event.get("timestamp", "")),
                "name": f"{event.get('surface', 'unknown')}:{event.get('name', 'unknown')}",
                "duration_ms": _int_value(event.get("duration_ms")),
                "result_size_chars": _int_value(event.get("result_size_chars")),
                "result_item_count": _int_value(event.get("result_item_count")),
                "truncated": bool(event.get("truncated")),
                "success": bool(event.get("success")),
            }
        )
    rows.sort(
        key=lambda item: (
            item["duration_ms"],
            item["result_size_chars"],
            item["timestamp"],
        ),
        reverse=True,
    )
    return rows[:limit]


def summarize_errors(events: list[dict[str, Any]]) -> list[dict[str, Any]]:
    grouped: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for event in events:
        if bool(event.get("success")):
            continue
        key = (str(event.get("error_type") or "UnknownError"), str(event.get("error_code") or ""))
        grouped.setdefault(key, []).append(event)
    summaries: list[dict[str, Any]] = []
    for (error_type, error_code), items in sorted(grouped.items()):
        names = sorted(
            {f"{item.get('surface', 'unknown')}:{item.get('name', 'unknown')}" for item in items}
        )
        summaries.append(
            {
                "error_type": error_type,
                "error_code": error_code,
                "count": len(items),
                "latest_timestamp": max(str(item.get("timestamp", "")) for item in items),
                "names": names,
            }
        )
    return summaries


def summarize_health(events: list[dict[str, Any]], *, limit: int) -> dict[str, Any]:
    if limit <= 0:
        raise ValueError("limit must be a positive integer")
    return {
        "summary": summarize_usage(events),
        "failure_hotspots": _failure_hotspots(events, limit=limit),
        "slow_tools": summarize_slow(events, limit=limit),
        "large_responses": _large_responses(events, limit=limit),
        "graph_hotspots": _graph_hotspots(events, limit=limit),
        "graph_status_hotspots": _graph_status_hotspots(events, limit=limit),
        "recommendations": _health_recommendations(events, limit=limit),
    }


def usage_error_type(exc: Exception) -> str:
    exception_name = type(exc).__name__
    if exception_name == "InsufficientScopesError":
        return "InsufficientScopesError"
    if exception_name == "AuthenticationError":
        return "AuthenticationError"
    if exception_name == "RateLimitedError":
        return "RateLimitedError"
    if exception_name == "SafetyDeniedError":
        return "SafetyDeniedError"
    if exception_name == "GraphAPIError":
        return "GraphAPIError"
    return exception_name


def usage_error_code(exc: Exception) -> str | None:
    exception_name = type(exc).__name__
    if exception_name == "InsufficientScopesError":
        required = cast("frozenset[str]", getattr(exc, "required", frozenset()))
        actual = cast("frozenset[str]", getattr(exc, "actual", frozenset()))
        missing = sorted(required - actual)
        if missing:
            return f"insufficient_scopes:{missing[0]}"
        return "insufficient_scopes"
    if exception_name == "AuthenticationError":
        normalized = str(exc).lower()
        if "interactive authentication required" in normalized:
            return "interactive_required"
        if "missing access token" in normalized:
            return "missing_access_token"
        if "signed-in user token" in normalized:
            return "missing_signed_in_user"
        if "device code authentication failed" in normalized:
            return "authentication_failed"
        if "not authorized" in normalized:
            return "not_authorized"
        return "authentication_failed"
    if exception_name == "RateLimitedError":
        return "retry_after" if getattr(exc, "retry_after", None) is not None else None
    if exception_name == "SafetyDeniedError":
        reason = getattr(exc, "reason", None)
        return reason if isinstance(reason, str) else None
    if exception_name == "GraphAPIError":
        return f"{getattr(exc, 'status_code', 0)}:{getattr(exc, 'error_code', 'GraphAPIError')}"
    if exception_name == "ValueError":
        return _value_error_code(str(exc))
    return None


def _event_payload(event: UsageEvent) -> dict[str, Any]:
    payload = {
        "timestamp": event.timestamp.astimezone(UTC).isoformat().replace("+00:00", "Z"),
        "profile": event.profile,
        "surface": event.surface,
        "name": event.name,
        "version": event.version,
        "duration_ms": event.duration_ms,
        "success": event.success,
        "error_type": event.error_type,
        "error_code": event.error_code,
        "client_name": event.client_name or usage_client_name(surface=event.surface),
        "session_id": event.session_id or _SESSION_ID,
        "request_id": event.request_id or uuid.uuid4().hex,
        "write_intent": event.write_intent,
        "input_metrics": event.input_metrics,
        "result_size_chars": event.result_size_chars,
        "result_item_count": event.result_item_count,
        "truncated": event.truncated,
        "graph_request_count": event.graph_request_count,
        "graph_duration_ms": event.graph_duration_ms,
        "graph_retry_count": event.graph_retry_count,
        "graph_status_counts": event.graph_status_counts,
        "graph_endpoint_counts": event.graph_endpoint_counts,
        "graph_endpoint_duration_ms": event.graph_endpoint_duration_ms,
        "result_token_estimate": event.result_token_estimate,
        "annotations": event.annotations,
    }
    return {key: value for key, value in payload.items() if value is not None}


def _usage_event_paths(profile: str) -> list[str]:
    path = os.fspath(UsageLogger.for_profile(profile).path)
    return [path, *(f"{path}.{index}" for index in range(1, 6))]


# MCP tools that legitimately make no Graph request (purely local). These are NOT
# treated as test pollution even when they lack Graph activity.
_LOCAL_ONLY_TOOLS = frozenset({"get_toolkit_status", "get_capability_status"})


def is_test_shaped_event(payload: dict[str, Any]) -> bool:
    """Heuristic for a telemetry event written by the test suite (fake clients).

    Test/harness events go through the MCP surface with a fake runtime, so they
    make no real Graph request and carry no client attribution. Real early
    failures from a genuinely attributed client (e.g. codex) are preserved
    because they either carry ``client_name`` or Graph activity.
    """
    if payload.get("surface") != "mcp":
        return False
    if (payload.get("graph_request_count") or 0) > 0:
        return False
    if payload.get("client_name") not in (None, "unknown"):
        return False
    return payload.get("name") not in _LOCAL_ONLY_TOOLS


def prune_test_events(
    profile: str,
    *,
    apply: bool = False,
) -> dict[str, Any]:
    """Remove test-shaped events from the primary usage log.

    Always writes a timestamped backup before modifying the file. With
    ``apply=False`` (default) it only reports what would be removed.
    """
    path = os.fspath(UsageLogger.for_profile(profile).path)
    kept: list[str] = []
    removed_by_tool: dict[str, int] = {}
    total = 0
    if not os.path.exists(path):
        return {"path": path, "total": 0, "removed": 0, "kept": 0, "removed_by_tool": {}}
    with open(path, encoding="utf-8") as handle:
        for line in handle:
            if not line.strip():
                continue
            total += 1
            try:
                payload = json.loads(line)
            except json.JSONDecodeError:
                kept.append(line.rstrip("\n"))
                continue
            if is_test_shaped_event(payload):
                name = str(payload.get("name", "?"))
                removed_by_tool[name] = removed_by_tool.get(name, 0) + 1
            else:
                kept.append(line.rstrip("\n"))
    removed = total - len(kept)
    backup_path = None
    if apply and removed:
        backup_path = f"{path}.prune-backup-{_prune_stamp()}"
        os.replace(path, backup_path)
        with open(path, "w", encoding="utf-8") as handle:
            if kept:
                handle.write("\n".join(kept) + "\n")
    return {
        "path": path,
        "backup_path": backup_path,
        "total": total,
        "removed": removed,
        "kept": len(kept),
        "removed_by_tool": dict(
            sorted(removed_by_tool.items(), key=lambda item: -item[1])
        ),
        "applied": apply and bool(removed),
    }


def _prune_stamp() -> str:
    return datetime.now(UTC).strftime("%Y%m%d-%H%M%S")


def _result_metrics(result: Any) -> ResultMetrics:
    if result is None:
        return {"result_size_chars": None, "result_item_count": None, "truncated": None}
    size = len(json.dumps(result, default=str, separators=(",", ":"), ensure_ascii=False))
    item_count = None
    truncated = None
    if isinstance(result, dict):
        truncated = bool(result.get("truncated")) if "truncated" in result else None
        for value in result.values():
            if isinstance(value, list):
                item_count = len(value)
                break
    return {
        "result_size_chars": size,
        "result_item_count": item_count,
        "truncated": truncated,
    }


def _recorder_metrics(recorder: UsageRecorder | None) -> GraphUsageMetrics:
    if recorder is None or recorder.request_count == 0:
        return _empty_graph_metrics()
    return {
        "graph_request_count": recorder.request_count,
        "graph_duration_ms": recorder.duration_ms,
        "graph_retry_count": recorder.retry_count,
        "graph_status_counts": dict(sorted((recorder.status_counts or {}).items())),
        "graph_endpoint_counts": dict(sorted((recorder.endpoint_counts or {}).items())),
        "graph_endpoint_duration_ms": dict(
            sorted((recorder.endpoint_duration_ms or {}).items())
        ),
    }


def _empty_graph_metrics() -> GraphUsageMetrics:
    return {
        "graph_request_count": None,
        "graph_duration_ms": None,
        "graph_retry_count": None,
        "graph_status_counts": None,
        "graph_endpoint_counts": None,
        "graph_endpoint_duration_ms": None,
    }


def _sanitize_graph_segment(segment: str, index: int, segments: list[str]) -> str:
    previous = segments[index - 1].lower() if index else ""
    decoded = parse.unquote(segment)
    lower = decoded.lower()
    stable_segments = {
        "$value",
        "aiinsights",
        "attachments",
        "calendarview",
        "channels",
        "chats",
        "content",
        "copilot",
        "createreply",
        "createreplyall",
        "delta",
        "driveitem",
        "drives",
        "events",
        "inbox",
        "items",
        "joinedteams",
        "mailfolders",
        "me",
        "messages",
        "onlineMeetings".lower(),
        "query",
        "replies",
        "search",
        "send",
        "shares",
        "teams",
        "transcripts",
        "users",
    }
    id_after = {
        "attachments",
        "channels",
        "chats",
        "drives",
        "events",
        "items",
        "mailfolders",
        "messages",
        "onlinemeetings",
        "shares",
        "teams",
        "transcripts",
        "users",
    }
    if previous in id_after:
        return "{id}"
    if lower in stable_segments:
        return lower
    if _looks_sensitive_segment(decoded):
        return "{id}"
    return "{value}"


def _looks_sensitive_segment(segment: str) -> bool:
    return (
        "@" in segment
        or len(segment) >= 24
        or bool(re.search(r"[A-Za-z0-9_-]{8,}", segment))
        or bool(re.search(r"\d", segment))
    )


def _failure_hotspots(events: list[dict[str, Any]], *, limit: int) -> list[dict[str, Any]]:
    grouped: dict[tuple[str, str, str], list[dict[str, Any]]] = {}
    for event in events:
        if bool(event.get("success")):
            continue
        key = (
            f"{event.get('surface', 'unknown')}:{event.get('name', 'unknown')}",
            str(event.get("error_type") or "UnknownError"),
            str(event.get("error_code") or ""),
        )
        grouped.setdefault(key, []).append(event)
    rows = [
        {
            "name": name,
            "error_type": error_type,
            "error_code": error_code,
            "count": len(items),
            "latest_timestamp": max(str(item.get("timestamp", "")) for item in items),
        }
        for (name, error_type, error_code), items in grouped.items()
    ]
    rows.sort(key=lambda item: (item["count"], item["latest_timestamp"]), reverse=True)
    return rows[:limit]


def _large_responses(events: list[dict[str, Any]], *, limit: int) -> list[dict[str, Any]]:
    rows = [
        {
            "timestamp": str(event.get("timestamp", "")),
            "name": f"{event.get('surface', 'unknown')}:{event.get('name', 'unknown')}",
            "result_size_chars": _int_value(event.get("result_size_chars")),
            "result_item_count": _int_value(event.get("result_item_count")),
            "truncated": bool(event.get("truncated")),
        }
        for event in events
    ]
    rows.sort(
        key=lambda item: (
            item["result_size_chars"],
            item["result_item_count"],
            item["timestamp"],
        ),
        reverse=True,
    )
    return rows[:limit]


def _graph_hotspots(events: list[dict[str, Any]], *, limit: int) -> list[dict[str, Any]]:
    grouped: dict[str, dict[str, int]] = {}
    for event in events:
        endpoint_counts = event.get("graph_endpoint_counts")
        endpoint_durations = event.get("graph_endpoint_duration_ms")
        if not isinstance(endpoint_counts, dict):
            continue
        if not isinstance(endpoint_durations, dict):
            endpoint_durations = {}
        for endpoint, count in endpoint_counts.items():
            if not isinstance(endpoint, str):
                continue
            row = grouped.setdefault(endpoint, {"count": 0, "duration_ms": 0})
            row["count"] += _int_value(count)
            row["duration_ms"] += _int_value(endpoint_durations.get(endpoint))
    rows = [
        {
            "endpoint": endpoint,
            "count": values["count"],
            "duration_ms": values["duration_ms"],
        }
        for endpoint, values in grouped.items()
    ]
    rows.sort(key=lambda item: (item["duration_ms"], item["count"], item["endpoint"]), reverse=True)
    return rows[:limit]


def _graph_status_hotspots(events: list[dict[str, Any]], *, limit: int) -> list[dict[str, Any]]:
    grouped: dict[tuple[str, str], dict[str, Any]] = {}
    for event in events:
        status_counts = event.get("graph_status_counts")
        if not isinstance(status_counts, dict):
            continue
        name = f"{event.get('surface', 'unknown')}:{event.get('name', 'unknown')}"
        timestamp = str(event.get("timestamp", ""))
        for status, count in status_counts.items():
            if not isinstance(status, str) or status == "2xx":
                continue
            row = grouped.setdefault(
                (name, status),
                {"name": name, "status": status, "count": 0, "latest_timestamp": ""},
            )
            row["count"] += _int_value(count)
            row["latest_timestamp"] = max(str(row["latest_timestamp"]), timestamp)
    rows = list(grouped.values())
    rows.sort(key=lambda item: (item["count"], item["latest_timestamp"]), reverse=True)
    return rows[:limit]


def _health_recommendations(events: list[dict[str, Any]], *, limit: int) -> list[str]:
    recommendations: list[str] = []
    failure_hotspots = _failure_hotspots(events, limit=limit)
    names = {str(item["name"]) for item in failure_hotspots}
    error_codes = {str(item["error_code"]) for item in failure_hotspots}
    graph_status_hotspots = _graph_status_hotspots(events, limit=limit)
    graph_status_names = {str(item["name"]) for item in graph_status_hotspots}
    graph_status_codes = {str(item["status"]) for item in graph_status_hotspots}
    summary = summarize_usage(events)
    versions = summary["versions"]
    if len(versions) > 1:
        recommendations.append(
            "Restart stale MCP sessions so active clients converge on one toolkit version."
        )
    if "mcp:read_conversation_thread" in names and "400:InefficientFilter" in error_codes:
        recommendations.append(
            "Fix conversation thread lookup by sorting messages client-side instead of using "
            "Graph orderby."
        )
    if "mcp:search_emails" in names and "400:BadRequest" in error_codes:
        recommendations.append(
            "Harden email search query fallback to avoid repeated Graph BadRequest retries."
        )
    if "mcp:search_emails" in graph_status_names and "400:BadRequest" in graph_status_codes:
        recommendations.append(
            "Review email search query fallback; Graph BadRequest fallbacks are still occurring "
            "inside successful calls."
        )
    if "invalid_input:dest_path_outside_profile_downloads" in error_codes:
        recommendations.append(
            "Use a relative dest_path under the active profile downloads directory for MCP "
            "share-link downloads."
        )
    if "invalid_input:unknown_message_ref" in error_codes:
        recommendations.append(
            "Refresh expired message_ref handles by rerunning list/search, or pass "
            "include_ids=true."
        )
    if any(str(item["error_code"]) == "interactive_required" for item in failure_hotspots):
        recommendations.append(
            "Run interactive auth for optional scopes before using meeting notes or Teams files."
        )
    slow_tools = summarize_slow(events, limit=limit)
    if any(str(item["name"]) == "mcp:search_teams_messages" for item in slow_tools):
        recommendations.append(
            "Cache repeated Teams global searches and prefer narrower chat/channel reads."
        )
    large_responses = _large_responses(events, limit=limit)
    if any(_int_value(item["result_size_chars"]) >= 100_000 for item in large_responses):
        recommendations.append(
            "Use staged reads, lower max_chars, or lower max_body_chars for very large responses."
        )
    return recommendations[:limit]


def _value_error_code(message: str) -> str | None:
    normalized = message.strip().lower()
    if not normalized:
        return "invalid_input"
    if (
        "dest_path must stay under profile downloads" in normalized
        or "dest_path must be a relative path under the active profile downloads" in normalized
    ):
        return "invalid_input:dest_path_outside_profile_downloads"
    if "message_ref is unknown or expired" in normalized:
        return "invalid_input:unknown_message_ref"
    if "message_ref or message_id must be a non-empty string" in normalized:
        return "invalid_input:missing_message_identifier"
    if "cursor" in normalized:
        return "invalid_input:cursor"
    if "must be a positive integer" in normalized:
        return "invalid_input:positive_integer"
    if "must be zero or greater" in normalized:
        return "invalid_input:non_negative_integer"
    if "must include a timezone offset" in normalized or "timezone-aware" in normalized:
        return "invalid_input:timezone"
    if "must be a valid iso 8601" in normalized or "must be a non-empty iso 8601" in normalized:
        return "invalid_input:datetime"
    if "end must be later than start" in normalized:
        return "invalid_input:datetime_window"
    if "query must be a non-empty string" in normalized:
        return "invalid_input:missing_query"
    if "url must be a non-empty string" in normalized:
        return "invalid_input:missing_url"
    if "share url must be a non-empty http(s) url" in normalized:
        return "invalid_input:invalid_share_url"
    if "must be a non-empty string" in normalized:
        return "invalid_input:missing_text"
    if "provide chat_id or both team_id and channel_id" in normalized:
        return "invalid_input:teams_message_location"
    if "downloaded file exceeds" in normalized:
        return "invalid_input:download_too_large"
    if "attachment exceeds" in normalized:
        return "invalid_input:attachment_too_large"
    return "invalid_input"


def _parse_timestamp(value: Any) -> datetime:
    if not isinstance(value, str):
        raise ValueError("timestamp must be a string")
    return datetime.fromisoformat(value.replace("Z", "+00:00")).astimezone(UTC)


def _int_value(value: Any) -> int:
    return value if isinstance(value, int) and not isinstance(value, bool) else 0


def _average(values: list[int]) -> int:
    if not values:
        return 0
    return int(sum(values) / len(values))


def _safe_label(value: Any, *, default: str) -> str:
    if not isinstance(value, str) or not value.strip():
        return default
    return value.strip()


def _normalized_optional_filter(value: str | None) -> str | None:
    if value is None:
        return None
    normalized = value.strip()
    return normalized or None


def _usage_name_matches(event: dict[str, Any], expected: str) -> bool:
    name = _safe_label(event.get("name"), default="unknown")
    surface = _safe_label(event.get("surface"), default="unknown")
    return expected == name or expected == f"{surface}:{name}"


def _percentile(values: list[int], percentile: int) -> int:
    if not values:
        return 0
    sorted_values = sorted(values)
    index = max(0, ceil((percentile / 100) * len(sorted_values)) - 1)
    return sorted_values[index]
