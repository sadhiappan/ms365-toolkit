from __future__ import annotations

import argparse
import os
import subprocess  # nosec B404
import tempfile
from dataclasses import dataclass
from pathlib import Path

REPO_PATH = Path(__file__).resolve().parent.parent
PS_COMMAND = Path("/bin/ps")
_UV_CACHE_DIR = os.environ.get("UV_CACHE_DIR")
UVX_ARCHIVE_PREFIXES = (
    str(Path(_UV_CACHE_DIR) / "archive-v0") if _UV_CACHE_DIR else "",
    str(Path(tempfile.gettempdir()) / "ms365-toolkit-uv-cache" / "archive-v0"),
    str(Path("/") / "tmp" / "ms365-toolkit-uv-cache" / "archive-v0"),
    str(Path("/") / "private" / "tmp" / "ms365-toolkit-uv-cache" / "archive-v0"),
)


@dataclass(frozen=True)
class McpProcess:
    pid: str
    ppid: str
    started: str
    command: str


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect running ms365 MCP server processes.")
    parser.add_argument("--repo", default=str(REPO_PATH))
    args = parser.parse_args()
    repo = Path(args.repo)
    for process in running_ms365_processes():
        print(_format_process(process, repo=repo))
    return 0


def running_ms365_processes() -> list[McpProcess]:
    output = subprocess.check_output(  # nosec B603
        [str(PS_COMMAND), "-axo", "pid=,ppid=,lstart=,command="],
        text=True,
    )
    processes: list[McpProcess] = []
    for line in output.splitlines():
        parts = line.split(maxsplit=7)
        if len(parts) < 8:
            continue
        pid, ppid = parts[0], parts[1]
        started = " ".join(parts[2:7])
        command = parts[7]
        if not _is_ms365_mcp_command(command):
            continue
        processes.append(McpProcess(pid=pid, ppid=ppid, started=started, command=command))
    return processes


def _format_process(process: McpProcess, *, repo: Path) -> str:
    launch = "repo-local" if str(repo) in process.command else "published-or-archive"
    if any(prefix and prefix in process.command for prefix in UVX_ARCHIVE_PREFIXES):
        launch = "uvx-archive"
    server = "launcher" if _is_launcher_command(process.command) else "server"
    return (
        f"pid={process.pid} ppid={process.ppid} type={server} launch={launch} "
        f"started='{process.started}' command={process.command}"
    )


def _is_ms365_mcp_command(command: str) -> bool:
    if "inspect_mcp_sessions.py" in command:
        return False
    return (
        "ms365-toolkit-mcp" in command
        or "ms365_toolkit.mcp" in command
        or "uvx --refresh-package ms365-toolkit-mcp" in command
    )


def _is_launcher_command(command: str) -> bool:
    return (
        command.startswith("uv ")
        or " uvx " in command
        or "uv tool uvx" in command
    )


if __name__ == "__main__":
    raise SystemExit(main())
