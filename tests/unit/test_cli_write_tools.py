from __future__ import annotations

from argparse import Namespace
from datetime import UTC, datetime
from typing import TYPE_CHECKING

from ms365_toolkit.cli.write_tools import (
    cancel_event_command,
    create_email_draft_command,
    create_event_command,
    create_reply_all_draft_command,
    create_reply_draft_command,
    discard_draft_command,
    respond_event_command,
    send_email_draft_command,
    update_event_command,
)
from ms365_toolkit.client.exceptions import SafetyDeniedError
from ms365_toolkit.models.calendar import CalendarActionResult, CalendarEvent
from ms365_toolkit.models.email import EmailActionResult, EmailDraft

if TYPE_CHECKING:
    import pytest


def test_create_email_draft_command_prints_draft(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteEmailClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_email_client",
        lambda config, profile: fake_client,
    )

    exit_code = create_email_draft_command(
        Namespace(
            profile="default",
            to=["to@example.com"],
            cc=["cc@example.com"],
            bcc=None,
            reply_to=None,
            subject="Hello",
            body="<p>Hello</p>",
            body_file=None,
            importance="high",
        ),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls == [
        (
            "create",
            {
                "to": ("to@example.com",),
                "cc": ("cc@example.com",),
                "bcc": (),
                "subject": "Hello",
                "body": "<p>Hello</p>",
                "reply_to": (),
                "importance": "high",
            },
        )
    ]
    output = capsys.readouterr().out
    assert "Draft ID: draft-1" in output
    assert "Content Hash: hash-1" in output


def test_create_reply_draft_command_reads_body_file(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path,
) -> None:
    body_file = tmp_path / "reply.html"
    body_file.write_text("<p>Reply</p>", encoding="utf-8")
    fake_client = _FakeWriteEmailClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_email_client",
        lambda config, profile: fake_client,
    )

    exit_code = create_reply_draft_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            body=None,
            body_file=str(body_file),
            importance=None,
            quote_mode="preserve",
            preserve_thread=True,
        ),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls == [
        (
            "reply",
            {
                "message_id": "msg-1",
                "body": "<p>Reply</p>",
                "importance": None,
                "quote_mode": "preserve",
                "preserve_thread": True,
            },
        )
    ]
    output = capsys.readouterr().out
    assert "Draft ID: draft-1" in output


def test_create_reply_all_draft_command_reads_body_file(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path,
) -> None:
    body_file = tmp_path / "reply-all.html"
    body_file.write_text("<p>Reply all</p>", encoding="utf-8")
    fake_client = _FakeWriteEmailClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_email_client",
        lambda config, profile: fake_client,
    )

    exit_code = create_reply_all_draft_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            body=None,
            body_file=str(body_file),
            importance="high",
            quote_mode="replace",
            preserve_thread=False,
        ),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls == [
        (
            "reply_all",
            {
                "message_id": "msg-1",
                "body": "<p>Reply all</p>",
                "importance": "high",
                "quote_mode": "replace",
                "preserve_thread": False,
            },
        )
    ]
    output = capsys.readouterr().out
    assert "Draft ID: draft-1" in output


def test_send_email_draft_command_prints_confirmation(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteEmailClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_email_client",
        lambda config, profile: fake_client,
    )

    exit_code = send_email_draft_command(
        Namespace(profile="default", draft_id="draft-1", content_hash="hash-1"),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls == [
        (
            "send",
            {
                "draft_id": "draft-1",
                "content_hash": "hash-1",
            },
        )
    ]
    output = capsys.readouterr().out
    assert "Sent draft draft-1" in output


def test_send_email_draft_command_strips_values(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteEmailClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_email_client",
        lambda config, profile: fake_client,
    )

    exit_code = send_email_draft_command(
        Namespace(profile="default", draft_id=" draft-1 ", content_hash=" hash-1 "),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls == [
        (
            "send",
            {
                "draft_id": "draft-1",
                "content_hash": "hash-1",
            },
        )
    ]
    output = capsys.readouterr().out
    assert "Sent draft draft-1" in output


def test_discard_draft_command_prints_action_result(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteEmailClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_email_client",
        lambda config, profile: fake_client,
    )

    exit_code = discard_draft_command(
        Namespace(profile="default", draft_id=" draft-1 "),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls == [
        (
            "discard",
            {
                "draft_id": "draft-1",
            },
        )
    ]
    output = capsys.readouterr().out
    assert "Status: discarded" in output


def test_create_event_command_prints_event(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteCalendarClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_calendar_client",
        lambda config, profile: fake_client,
    )

    exit_code = create_event_command(
        Namespace(
            profile="default",
            subject="Planning",
            start="2026-04-03T09:00:00Z",
            end="2026-04-03T09:30:00Z",
            timezone="UTC",
            body="<p>Agenda</p>",
            body_file=None,
            location="Room A",
            required_attendees=["person@example.com"],
            optional_attendees=None,
            category=["Work"],
            importance="high",
            calendar_id=None,
            online_meeting=True,
            recurrence_json=None,
        ),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls[0][0] == "create_event"
    assert fake_client.calls[0][1]["required_attendees"] == ("person@example.com",)
    assert fake_client.calls[0][1]["is_online_meeting"] is True
    assert "Event ID: event-1" in capsys.readouterr().out


def test_update_event_command_passes_content_hash(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteCalendarClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_calendar_client",
        lambda config, profile: fake_client,
    )

    exit_code = update_event_command(
        Namespace(
            profile="default",
            event_id="event-1",
            content_hash="hash-1",
            subject="Updated",
            start=None,
            end=None,
            timezone=None,
            body=None,
            body_file=None,
            location=None,
            required_attendees=None,
            optional_attendees=None,
            category=None,
            importance=None,
            calendar_id=None,
            online_meeting=None,
            recurrence_json=None,
        ),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls[0] == (
        "update_event",
        {
            "event_id": "event-1",
            "content_hash": "hash-1",
            "subject": "Updated",
            "start": None,
            "end": None,
            "timezone": None,
            "body": None,
            "location": None,
            "required_attendees": None,
            "optional_attendees": None,
            "categories": None,
            "importance": None,
            "calendar_id": None,
            "is_online_meeting": None,
            "recurrence": None,
        },
    )
    assert "Content Hash: hash-1" in capsys.readouterr().out


def test_cancel_event_command_prints_result(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteCalendarClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_calendar_client",
        lambda config, profile: fake_client,
    )

    exit_code = cancel_event_command(
        Namespace(
            profile="default",
            event_id="event-1",
            content_hash="hash-1",
            comment="Conflict",
            calendar_id=None,
        ),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls[0][0] == "cancel_event"
    assert "Status: cancelled" in capsys.readouterr().out


def test_respond_event_command_prints_result(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteCalendarClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_calendar_client",
        lambda config, profile: fake_client,
    )

    exit_code = respond_event_command(
        Namespace(
            profile="default",
            event_id="event-1",
            content_hash="hash-1",
            response="accept",
            comment="See you there",
            no_send_response=True,
            calendar_id=None,
        ),
        _config(),
    )

    assert exit_code == 0
    assert fake_client.calls[0][0] == "respond_event"
    assert fake_client.calls[0][1]["send_response"] is False
    assert "Status: accept" in capsys.readouterr().out


def test_create_email_draft_command_prints_safety_error_to_stderr(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    class DenyingClient(_FakeWriteEmailClient):
        def create_email_draft(self, **kwargs):
            raise SafetyDeniedError(
                "allowlist_denied",
                "draft_email",
                "recipient outside domain allowlist",
            )

    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_email_client",
        lambda config, profile: DenyingClient(),
    )

    exit_code = create_email_draft_command(
        Namespace(
            profile="default",
            to=["outside@example.net"],
            cc=None,
            bcc=None,
            reply_to=None,
            subject="Hello",
            body="<p>Hello</p>",
            body_file=None,
            importance="normal",
        ),
        _config(),
    )

    assert exit_code == 1
    assert "Safety denied for draft_email" in capsys.readouterr().err


def test_create_email_draft_command_rejects_blank_email_values(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    fake_client = _FakeWriteEmailClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.write_tools.build_write_email_client",
        lambda config, profile: fake_client,
    )

    exit_code = create_email_draft_command(
        Namespace(
            profile="default",
            to=["to@example.com", "   "],
            cc=None,
            bcc=None,
            reply_to=None,
            subject="Hello",
            body="<p>Hello</p>",
            body_file=None,
            importance="normal",
        ),
        _config(),
    )

    assert exit_code == 1
    assert fake_client.calls == []
    assert "email lists must not contain empty values" in capsys.readouterr().err


class _FakeWriteEmailClient:
    def __init__(self) -> None:
        self.calls: list[tuple[str, dict[str, object]]] = []

    def create_email_draft(self, **kwargs) -> EmailDraft:
        self.calls.append(("create", kwargs))
        return _draft()

    def create_reply_draft(
        self,
        message_id: str,
        *,
        body: str,
        importance: str | None = None,
        quote_mode: str = "preserve",
        preserve_thread: bool = True,
    ) -> EmailDraft:
        self.calls.append(
            (
                "reply",
                {
                    "message_id": message_id,
                    "body": body,
                    "importance": importance,
                    "quote_mode": quote_mode,
                    "preserve_thread": preserve_thread,
                },
            )
        )
        return _draft()

    def create_reply_all_draft(
        self,
        message_id: str,
        *,
        body: str,
        importance: str | None = None,
        quote_mode: str = "preserve",
        preserve_thread: bool = True,
    ) -> EmailDraft:
        self.calls.append(
            (
                "reply_all",
                {
                    "message_id": message_id,
                    "body": body,
                    "importance": importance,
                    "quote_mode": quote_mode,
                    "preserve_thread": preserve_thread,
                },
            )
        )
        return _draft()

    def send_email_draft(self, draft_id: str, *, content_hash: str) -> None:
        self.calls.append(
            (
                "send",
                {
                    "draft_id": draft_id,
                    "content_hash": content_hash,
                },
            )
        )

    def discard_draft(self, draft_id: str) -> EmailActionResult:
        self.calls.append(("discard", {"draft_id": draft_id}))
        return EmailActionResult(
            action="discard_draft",
            status="discarded",
            message_id=draft_id,
            previous_message_id=draft_id,
            folder_id="",
            flag_status="",
        )


class _FakeWriteCalendarClient:
    def __init__(self) -> None:
        self.calls: list[tuple[str, dict[str, object]]] = []

    def create_event(self, **kwargs) -> CalendarEvent:
        self.calls.append(("create_event", kwargs))
        return _event()

    def update_event(self, event_id: str, **kwargs) -> CalendarEvent:
        self.calls.append(("update_event", {"event_id": event_id, **kwargs}))
        return _event()

    def cancel_event(self, event_id: str, **kwargs) -> CalendarActionResult:
        self.calls.append(("cancel_event", {"event_id": event_id, **kwargs}))
        return _calendar_action_result(status="cancelled")

    def respond_event(self, event_id: str, **kwargs) -> CalendarActionResult:
        self.calls.append(("respond_event", {"event_id": event_id, **kwargs}))
        return _calendar_action_result(status=str(kwargs["response"]))


def _draft() -> EmailDraft:
    return EmailDraft(
        draft_id="draft-1",
        content_hash="hash-1",
        to=("to@example.com",),
        cc=(),
        bcc=(),
        subject="Hello",
        body="<p>Hello</p>",
        attachments=(),
        reply_to=(),
        importance="normal",
        created_at=datetime(2026, 4, 12, 10, 0, tzinfo=UTC),
    )


def _event() -> CalendarEvent:
    return CalendarEvent(
        id="event-1",
        subject="Planning",
        start=datetime(2026, 4, 3, 9, 0, tzinfo=UTC),
        end=datetime(2026, 4, 3, 9, 30, tzinfo=UTC),
        timezone="UTC",
        location="Room A",
        body_content="Agenda",
        attendees=(),
        is_online_meeting=False,
        is_cancelled=False,
        importance="normal",
        categories=("Work",),
        recurrence=None,
        organizer="owner@example.com",
        response_status="accepted",
        calendar_id="calendar-1",
        ical_uid="ical-1",
        content_hash="hash-1",
    )


def _calendar_action_result(*, status: str) -> CalendarActionResult:
    event = _event()
    return CalendarActionResult(
        action="calendar_action",
        status=status,
        event_id=event.id,
        ical_uid=event.ical_uid,
        content_hash=event.content_hash,
        subject=event.subject,
        start=event.start,
        end=event.end,
        calendar_id=event.calendar_id,
    )


def _config():
    class StubAuth:
        tenant_id = "tenant"
        client_id = "client"

    class StubUser:
        endpoint = "me"
        user_principal_name = "owner@example.com"
        timezone = "UTC"

    class StubSafety:
        domain_allowlist = ("example.com",)

    class StubVip:
        emails = ()
        domains = ()

    class StubIntelligence:
        critical_keywords = ()
        noise_keywords = ()
        action_keywords = ()

    class StubConfig:
        auth = StubAuth()
        user = StubUser()
        safety = StubSafety()
        vip = StubVip()
        intelligence = StubIntelligence()

    return StubConfig()
