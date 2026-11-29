from __future__ import annotations

from typing import TYPE_CHECKING, Any

from ms365_toolkit import __version__
from ms365_toolkit.usage import (
    filter_usage_events,
    normalize_usage_version_filter,
    prune_test_events,
    read_usage_events,
    summarize_clients,
    summarize_errors,
    summarize_health,
    summarize_sessions,
    summarize_slow,
    summarize_tools,
    summarize_usage,
)

if TYPE_CHECKING:
    from argparse import Namespace
    from collections.abc import Callable

    from ms365_toolkit.config.loader import ToolkitConfig


def usage_summary_command(args: Namespace, config: ToolkitConfig) -> int:
    events = _usage_events(args, config)
    _print_scope(args)
    summary = summarize_usage(events)
    print(f"Events: {summary['total_events']}")
    print(f"Successes: {summary['successes']}")
    print(f"Failures: {summary['failures']}")
    print(f"Failure rate: {summary['failure_rate']:.1%}")
    print(f"Average duration: {summary['avg_duration_ms']}ms")
    print(f"P95 duration: {summary['p95_duration_ms']}ms")
    print(f"Truncated responses: {summary['truncated_count']}")
    print(f"MCP result chars: {summary['total_mcp_result_chars']}")
    versions = summary["versions"]
    if versions:
        print(
            "Versions: "
            + ", ".join(f"{version}={count}" for version, count in versions.items())
        )
    return 0


def usage_tools_command(args: Namespace, config: ToolkitConfig) -> int:
    rows = summarize_tools(_usage_events(args, config))
    _print_scope(args)
    if not rows:
        print("No usage events found.")
        return 0
    for row in rows:
        print(
            f"{row['name']} count={row['count']} failures={row['failures']} "
            f"avg={row['avg_duration_ms']}ms p95={row['p95_duration_ms']}ms "
            f"max_chars={row['max_result_chars']} truncated={row['truncated_count']}"
        )
    return 0


def usage_clients_command(args: Namespace, config: ToolkitConfig) -> int:
    rows = summarize_clients(_usage_events(args, config))
    _print_scope(args)
    if not rows:
        print("No usage events found.")
        return 0
    for row in rows:
        print(
            f"{row['client_name']} count={row['count']} failures={row['failures']} "
            f"sessions={row['sessions']} avg={row['avg_duration_ms']}ms "
            f"p95={row['p95_duration_ms']}ms"
        )
    return 0


def usage_sessions_command(args: Namespace, config: ToolkitConfig) -> int:
    rows = summarize_sessions(_usage_events(args, config), limit=_top(args))
    _print_scope(args)
    if not rows:
        print("No usage events found.")
        return 0
    for row in rows:
        print(
            f"{row['client_name']} session={row['session_id']} count={row['count']} "
            f"failures={row['failures']} first={row['first_timestamp']} "
            f"latest={row['latest_timestamp']} avg={row['avg_duration_ms']}ms "
            f"p95={row['p95_duration_ms']}ms"
        )
    return 0


def usage_slow_command(args: Namespace, config: ToolkitConfig) -> int:
    rows = summarize_slow(_usage_events(args, config), limit=_top(args))
    _print_scope(args)
    if not rows:
        print("No usage events found.")
        return 0
    for row in rows:
        print(
            f"{row['timestamp']} {row['name']} duration={row['duration_ms']}ms "
            f"chars={row['result_size_chars']} items={row['result_item_count']} "
            f"truncated={row['truncated']} success={row['success']}"
        )
    return 0


def usage_errors_command(args: Namespace, config: ToolkitConfig) -> int:
    rows = summarize_errors(_usage_events(args, config))
    _print_scope(args)
    if not rows:
        print("No usage errors found.")
        return 0
    for row in rows:
        code = f" code={row['error_code']}" if row["error_code"] else ""
        names = ",".join(row["names"])
        print(
            f"{row['error_type']}{code} count={row['count']} "
            f"latest={row['latest_timestamp']} tools={names}"
        )
    return 0


def usage_health_command(args: Namespace, config: ToolkitConfig) -> int:
    base_events = _usage_events(args, config, include_version=False)
    events, scope, fallback = _health_events(args, base_events)
    report = summarize_health(events, limit=_top(args))
    print(f"Scope: {scope}")
    if fallback:
        print(f"No current-version events for {__version__}; showing all matching events.")
    versions = summarize_usage(base_events)["versions"]
    if versions:
        print(
            "Versions in window: "
            + ", ".join(f"{version}={count}" for version, count in versions.items())
        )
    summary = report["summary"]
    print(f"Events: {summary['total_events']}")
    print(f"Failure rate: {summary['failure_rate']:.1%}")
    print(f"P95 duration: {summary['p95_duration_ms']}ms")
    print(f"Truncated responses: {summary['truncated_count']}")
    _print_section("Failure hotspots", report["failure_hotspots"], _format_failure_hotspot)
    _print_section("Slow tools", report["slow_tools"], _format_slow_tool)
    _print_section("Large responses", report["large_responses"], _format_large_response)
    _print_section("Graph hotspots", report["graph_hotspots"], _format_graph_hotspot)
    _print_section(
        "Graph status hotspots",
        report["graph_status_hotspots"],
        _format_graph_status_hotspot,
    )
    _print_section("Recommendations", report["recommendations"], str)
    return 0


def usage_prune_command(args: Namespace, config: ToolkitConfig) -> int:
    result = prune_test_events(config.profile, apply=bool(getattr(args, "apply", False)))
    verb = "Removed" if result.get("applied") else "Would remove"
    print(f"File: {result['path']}")
    print(f"Total events: {result['total']}")
    print(f"{verb} {result['removed']} test-shaped event(s); keeping {result['kept']}.")
    for name, count in result["removed_by_tool"].items():
        print(f"  {name}: {count}")
    if result.get("backup_path"):
        print(f"Backup written to: {result['backup_path']}")
    elif not getattr(args, "apply", False) and result["removed"]:
        print("Re-run with --apply to remove them (a backup is written first).")
    return 0


def _usage_events(
    args: Namespace,
    config: ToolkitConfig,
    *,
    include_version: bool = True,
) -> list[dict[str, Any]]:
    return filter_usage_events(
        read_usage_events(config.profile, days=_days(args)),
        version=getattr(args, "version", None) if include_version else None,
        client=getattr(args, "client", None),
        surface=getattr(args, "surface", None),
        name=getattr(args, "name", None),
    )


def _health_events(
    args: Namespace,
    events: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], str, bool]:
    if getattr(args, "version", None):
        version = normalize_usage_version_filter(args.version) or args.version
        return (
            filter_usage_events(events, version=args.version),
            f"version {version}",
            False,
        )
    if getattr(args, "scope", None) == "all":
        return events, "all matching events", False
    current_events = filter_usage_events(events, version="current")
    if current_events or not events:
        return current_events, f"current version {__version__}", False
    return events, "all matching events", True


def _days(args: Namespace) -> int:
    days = int(args.days)
    if days <= 0:
        raise ValueError("days must be a positive integer")
    return days


def _top(args: Namespace) -> int:
    top = int(args.top)
    if top <= 0:
        raise ValueError("top must be a positive integer")
    return top


def _print_scope(args: Namespace) -> None:
    filters: list[str] = []
    version = normalize_usage_version_filter(getattr(args, "version", None))
    if version:
        filters.append(f"version={version}")
    for field in ("client", "surface", "name"):
        value = getattr(args, field)
        if isinstance(value, str) and value.strip():
            filters.append(f"{field}={value.strip()}")
    if filters:
        print("Scope: " + " ".join(filters))


def _print_section(
    title: str,
    rows: list[dict[str, object]],
    formatter: Callable[[dict[str, object]], str],
) -> None:
    print(f"{title}:")
    if not rows:
        print("  none")
        return
    for row in rows:
        print(f"  {formatter(row)}")


def _format_failure_hotspot(row: dict[str, object]) -> str:
    code = f" code={row['error_code']}" if row.get("error_code") else ""
    return (
        f"{row['name']} {row['error_type']}{code} "
        f"count={row['count']} latest={row['latest_timestamp']}"
    )


def _format_slow_tool(row: dict[str, object]) -> str:
    return (
        f"{row['name']} duration={row['duration_ms']}ms "
        f"chars={row['result_size_chars']} items={row['result_item_count']} "
        f"truncated={row['truncated']} success={row['success']}"
    )


def _format_large_response(row: dict[str, object]) -> str:
    return (
        f"{row['name']} chars={row['result_size_chars']} "
        f"items={row['result_item_count']} truncated={row['truncated']} "
        f"timestamp={row['timestamp']}"
    )


def _format_graph_hotspot(row: dict[str, object]) -> str:
    return (
        f"{row['endpoint']} count={row['count']} "
        f"duration={row['duration_ms']}ms"
    )


def _format_graph_status_hotspot(row: dict[str, object]) -> str:
    return (
        f"{row['name']} status={row['status']} count={row['count']} "
        f"latest={row['latest_timestamp']}"
    )
