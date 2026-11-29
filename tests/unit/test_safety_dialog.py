from __future__ import annotations

import subprocess

from ms365_toolkit.safety.dialog import OSASCRIPT_PATH, can_show_dialog, show_confirmation_dialog
from ms365_toolkit.safety.gate import DialogPreview, SafetyResult


def test_can_show_dialog_returns_false_outside_macos() -> None:
    assert can_show_dialog(platform="linux") is False


def test_show_confirmation_dialog_denies_when_preflight_fails() -> None:
    result = show_confirmation_dialog(
        DialogPreview(title="Confirm", body="  hello \n world "),
        platform="linux",
    )

    assert result == SafetyResult(False, "dialog_preflight_failed")


def test_show_confirmation_dialog_allows_when_runner_succeeds() -> None:
    commands: list[list[str]] = []

    def runner(command: list[str]) -> int:
        commands.append(command)
        return 0

    result = show_confirmation_dialog(
        DialogPreview(title="Confirm", body="  hello \n world "),
        platform="darwin",
        session_check=lambda: True,
        smoke_test=lambda: True,
        runner=runner,
    )

    assert result == SafetyResult(True, "dialog_approved")
    assert commands[0][0] == OSASCRIPT_PATH
    # Newlines are preserved (not collapsed to a single line) so the human can
    # read the multi-line To/Cc/Subject/body preview.
    script = commands[0][-1]
    assert "hello" in script
    assert "world" in script
    assert "\n" in script


def test_dialog_command_preserves_newlines_and_escapes_quotes() -> None:
    from ms365_toolkit.safety.dialog import _dialog_command

    command = _dialog_command(
        DialogPreview(title="Confirm", body='To: a@x.com\nSubject: he said "hi"'),
    )
    script = command[-1]
    # Real newline preserved for readability.
    assert "To: a@x.com\nSubject:" in script
    # Double quotes in content are escaped so they cannot break out of the
    # AppleScript string literal.
    assert '\\"hi\\"' in script


def test_show_confirmation_dialog_denies_when_user_cancels() -> None:
    result = show_confirmation_dialog(
        DialogPreview(title="Confirm", body="Body"),
        platform="darwin",
        session_check=lambda: True,
        smoke_test=lambda: True,
        runner=lambda command: 1,
    )

    assert result == SafetyResult(False, "dialog_cancelled")


def test_show_confirmation_dialog_denies_when_runner_raises_os_error() -> None:
    def runner(command: list[str]) -> int:
        raise OSError("osascript unavailable")

    result = show_confirmation_dialog(
        DialogPreview(title="Confirm", body="Body"),
        platform="darwin",
        session_check=lambda: True,
        smoke_test=lambda: True,
        runner=runner,
    )

    assert result == SafetyResult(False, "dialog_cancelled")


def test_run_dialog_command_handles_timeout(monkeypatch) -> None:
    from ms365_toolkit.safety import dialog

    def fake_run(*args, **kwargs):
        raise subprocess.TimeoutExpired(cmd=["/usr/bin/osascript"], timeout=1)

    monkeypatch.setattr(subprocess, "run", fake_run)

    assert dialog._run_dialog_command([OSASCRIPT_PATH, "-e", 'return "ok"']) == 1


def test_mcp_confirmation_dialog_fails_closed_on_preflight_failure(monkeypatch) -> None:
    # Regression: a headless/non-macOS session (dialog cannot be shown) must DENY
    # the write, never silently approve it.
    from ms365_toolkit.mcp import runtime

    monkeypatch.setattr(
        runtime,
        "show_confirmation_dialog",
        lambda preview: SafetyResult(False, "dialog_preflight_failed"),
    )
    result = runtime._confirmation_dialog(DialogPreview(title="Confirm", body="Body"))

    assert result.allowed is False
    assert result.reason == "dialog_preflight_failed"


def test_cli_confirmation_dialog_fails_closed_on_preflight_failure(monkeypatch) -> None:
    from ms365_toolkit.cli import read_common

    monkeypatch.setattr(
        read_common,
        "show_confirmation_dialog",
        lambda preview: SafetyResult(False, "dialog_preflight_failed"),
    )
    result = read_common._confirmation_dialog(DialogPreview(title="Confirm", body="Body"))

    assert result.allowed is False
    assert result.reason == "dialog_preflight_failed"
