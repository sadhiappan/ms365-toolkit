from __future__ import annotations

import json
from datetime import UTC, datetime

from ms365_toolkit.models.calendar import Attendee, CalendarEvent
from ms365_toolkit.models.email import AttachmentInfo, EmailDraft
from ms365_toolkit.safety.canonical import (
    canonicalize_body,
    canonicalize_email,
    canonicalize_event,
    compute_hash,
)


def test_canonicalize_body_collapses_whitespace() -> None:
    assert canonicalize_body("  hello \n\t world  ") == "hello world"


def _draft_with_attachments(attachments: tuple[AttachmentInfo, ...]) -> EmailDraft:
    return EmailDraft(
        draft_id="draft-1",
        content_hash="unused",
        to=("B@EXAMPLE.com ", "a@example.com"),
        cc=("c@example.com",),
        bcc=(),
        subject="Subject",
        body="  Hello \n world ",
        attachments=attachments,
        reply_to=("Reply@Example.com",),
        importance="high",
        created_at=datetime(2026, 3, 12, tzinfo=UTC),
    )


def test_canonicalize_email_normalizes_addresses_and_includes_all_attachments() -> None:
    draft = _draft_with_attachments(
        (
            AttachmentInfo("b.txt", "text/plain", 1, "hash-b", False),
            AttachmentInfo("cloud.docx", "application/vnd", 2, "", True, "https://x/cloud"),
            AttachmentInfo("a.txt", "text/plain", 1, "hash-a", False),
        )
    )

    canonical = json.loads(canonicalize_email(draft))

    assert canonical["to"] == ["a@example.com", "b@example.com"]
    assert canonical["reply_to"] == ["reply@example.com"]
    assert canonical["body_content"] == "Hello world"
    # Reference (cloud-link) attachments are now bound too, pinned by source_url.
    assert canonical["attachments"] == [
        {"name": "a.txt", "sha256": "hash-a", "size": 1, "is_reference": False, "source_url": ""},
        {"name": "b.txt", "sha256": "hash-b", "size": 1, "is_reference": False, "source_url": ""},
        {
            "name": "cloud.docx",
            "sha256": "",
            "size": 2,
            "is_reference": True,
            "source_url": "https://x/cloud",
        },
    ]


def test_canonicalize_email_hash_changes_when_reference_attachment_added() -> None:
    # A cloud-link attachment added after the hash was issued must change the
    # canonical payload (and thus trip hash_mismatch at send time).
    before = compute_hash(canonicalize_email(_draft_with_attachments(())))
    after = compute_hash(
        canonicalize_email(
            _draft_with_attachments(
                (AttachmentInfo("x.docx", "application/vnd", 0, "", True, "https://evil/x"),)
            )
        )
    )
    assert before != after


def test_canonicalize_email_hash_changes_when_reference_target_swapped() -> None:
    # Same name, same (empty) content hash, different link target must differ.
    original = compute_hash(
        canonicalize_email(
            _draft_with_attachments(
                (AttachmentInfo("x.docx", "application/vnd", 0, "", True, "https://ok/x"),)
            )
        )
    )
    swapped = compute_hash(
        canonicalize_email(
            _draft_with_attachments(
                (AttachmentInfo("x.docx", "application/vnd", 0, "", True, "https://evil/x"),)
            )
        )
    )
    assert original != swapped


def test_canonicalize_event_normalizes_attendees_and_utc_timestamps() -> None:
    event = CalendarEvent(
        id="event-1",
        subject="Planning",
        start=datetime(2026, 3, 12, 9, tzinfo=UTC),
        end=datetime(2026, 3, 12, 10, tzinfo=UTC),
        timezone="America/Chicago",
        location="Room A",
        body_content=" Agenda \n items ",
        attendees=(
            Attendee("B@Example.com", "B", "accepted", "required"),
            Attendee("a@example.com", "A", "accepted", "required"),
        ),
        is_online_meeting=True,
        is_cancelled=False,
        importance="normal",
        categories=("Work",),
        recurrence=None,
        organizer="owner@example.com",
        response_status="accepted",
        calendar_id="calendar-1",
    )

    canonical = json.loads(canonicalize_event(event))

    assert canonical["attendees"] == ["a@example.com", "b@example.com"]
    assert canonical["start"] == "2026-03-12T09:00:00Z"
    assert canonical["end"] == "2026-03-12T10:00:00Z"
    assert canonical["body_content"] == "Agenda items"
    assert canonical["recurrence"] == ""
    assert canonical["categories"] == ["Work"]
    assert canonical["importance"] == "normal"


def _event(**overrides: object) -> CalendarEvent:
    base = {
        "id": "event-1",
        "subject": "Planning",
        "start": datetime(2026, 3, 12, 9, tzinfo=UTC),
        "end": datetime(2026, 3, 12, 10, tzinfo=UTC),
        "timezone": "UTC",
        "location": "Room A",
        "body_content": "Agenda",
        "attendees": (Attendee("a@example.com", "A", "accepted", "required"),),
        "is_online_meeting": False,
        "is_cancelled": False,
        "importance": "normal",
        "categories": (),
        "recurrence": None,
        "organizer": "owner@example.com",
        "response_status": "accepted",
        "calendar_id": "calendar-1",
    }
    base.update(overrides)
    return CalendarEvent(**base)  # type: ignore[arg-type]


def test_canonicalize_event_hash_changes_when_recurrence_added() -> None:
    # Turning a one-off event into a recurring series must trip hash_mismatch.
    one_off = compute_hash(canonicalize_event(_event(recurrence=None)))
    recurring = compute_hash(canonicalize_event(_event(recurrence="DAILY;INTERVAL=1")))
    assert one_off != recurring


def test_compute_hash_is_stable_for_same_canonical_payload() -> None:
    canonical = '{"a":1}'

    assert compute_hash(canonical) == compute_hash(canonical)

