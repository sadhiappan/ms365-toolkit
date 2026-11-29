from __future__ import annotations

import json
import sys
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING

from ms365_toolkit.cli.read_common import build_write_calendar_client, build_write_email_client
from ms365_toolkit.client.exceptions import (
    AuthenticationError,
    GraphAPIError,
    RateLimitedError,
    SafetyDeniedError,
)

if TYPE_CHECKING:
    from argparse import Namespace

    from ms365_toolkit.config.loader import ToolkitConfig
    from ms365_toolkit.models.calendar import CalendarActionResult, CalendarEvent
    from ms365_toolkit.models.email import EmailActionResult, EmailDraft


def create_email_draft_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        draft = build_write_email_client(config, args.profile).create_email_draft(
            to=_addresses(args.to),
            cc=_addresses(args.cc),
            bcc=_addresses(args.bcc),
            subject=args.subject,
            body=_body_value(args),
            reply_to=_addresses(args.reply_to),
            importance=_importance_value(args),
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_email_draft(draft)
    return 0


def create_reply_draft_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        draft = build_write_email_client(config, args.profile).create_reply_draft(
            args.message_id,
            body=_body_value(args),
            importance=_optional_importance_value(args),
            quote_mode=args.quote_mode,
            preserve_thread=args.preserve_thread,
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_email_draft(draft)
    return 0


def create_reply_all_draft_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        draft = build_write_email_client(config, args.profile).create_reply_all_draft(
            args.message_id,
            body=_body_value(args),
            importance=_optional_importance_value(args),
            quote_mode=args.quote_mode,
            preserve_thread=args.preserve_thread,
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_email_draft(draft)
    return 0


def send_email_draft_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        draft_id = args.draft_id.strip()
        build_write_email_client(config, args.profile).send_email_draft(
            draft_id,
            content_hash=args.content_hash.strip(),
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    print(f"Sent draft {draft_id}")
    return 0


def discard_draft_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        result = build_write_email_client(config, args.profile).discard_draft(
            args.draft_id.strip()
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_action_result(result)
    return 0


def flag_email_command(args: Namespace, config: ToolkitConfig) -> int:
    return _message_state_command(args, config, flagged=True)


def unflag_email_command(args: Namespace, config: ToolkitConfig) -> int:
    return _message_state_command(args, config, flagged=False)


def move_email_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        result = build_write_email_client(config, args.profile).move_message(
            args.message_id,
            folder_id=args.folder_id,
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_action_result(result)
    return 0


def archive_email_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        result = build_write_email_client(config, args.profile).archive_message(args.message_id)
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_action_result(result)
    return 0


def create_event_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        event = build_write_calendar_client(config, args.profile).create_event(
            subject=args.subject,
            start=_datetime_value(args.start, "start"),
            end=_datetime_value(args.end, "end"),
            timezone=args.timezone,
            body=_optional_body_value(args) or "",
            location=args.location or "",
            required_attendees=_addresses(args.required_attendees),
            optional_attendees=_addresses(args.optional_attendees),
            categories=tuple(args.category or ()),
            importance=_importance_value(args),
            calendar_id=args.calendar_id,
            is_online_meeting=args.online_meeting,
            recurrence=_optional_json_value(args.recurrence_json),
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
        json.JSONDecodeError,
    ) as exc:
        return _print_write_error(exc)
    _print_calendar_event(event)
    return 0


def update_event_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        event = build_write_calendar_client(config, args.profile).update_event(
            args.event_id,
            content_hash=args.content_hash,
            subject=args.subject,
            start=_optional_datetime_value(args.start, "start"),
            end=_optional_datetime_value(args.end, "end"),
            timezone=args.timezone,
            body=_optional_body_value(args),
            location=args.location,
            required_attendees=_optional_addresses(args.required_attendees),
            optional_attendees=_optional_addresses(args.optional_attendees),
            categories=None if args.category is None else tuple(args.category),
            importance=args.importance,
            calendar_id=args.calendar_id,
            is_online_meeting=args.online_meeting,
            recurrence=_optional_json_value(args.recurrence_json),
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
        json.JSONDecodeError,
    ) as exc:
        return _print_write_error(exc)
    _print_calendar_event(event)
    return 0


def cancel_event_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        result = build_write_calendar_client(config, args.profile).cancel_event(
            args.event_id,
            content_hash=args.content_hash,
            comment=args.comment or "",
            calendar_id=args.calendar_id,
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_calendar_action_result(result)
    return 0


def respond_event_command(args: Namespace, config: ToolkitConfig) -> int:
    try:
        result = build_write_calendar_client(config, args.profile).respond_event(
            args.event_id,
            content_hash=args.content_hash,
            response=args.response,
            comment=args.comment or "",
            send_response=not args.no_send_response,
            calendar_id=args.calendar_id,
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_calendar_action_result(result)
    return 0


def _message_state_command(args: Namespace, config: ToolkitConfig, *, flagged: bool) -> int:
    try:
        result = build_write_email_client(config, args.profile).set_message_flag(
            args.message_id,
            flagged=flagged,
        )
    except (
        AuthenticationError,
        GraphAPIError,
        RateLimitedError,
        SafetyDeniedError,
        OSError,
        ValueError,
    ) as exc:
        return _print_write_error(exc)
    _print_action_result(result)
    return 0


def _addresses(value: list[str] | None) -> tuple[str, ...]:
    if not value:
        return ()
    normalized = tuple(item.strip() for item in value)
    if any(not item for item in normalized):
        raise ValueError("email lists must not contain empty values")
    return normalized


def _optional_addresses(value: list[str] | None) -> tuple[str, ...] | None:
    if value is None:
        return None
    return _addresses(value)


def _body_value(args: Namespace) -> str:
    body = getattr(args, "body", None)
    if body is not None:
        if not isinstance(body, str):
            raise ValueError("--body must be a string")
        return body
    body_file = getattr(args, "body_file", None)
    if not isinstance(body_file, str) or not body_file.strip():
        raise ValueError("provide --body or --body-file")
    return Path(body_file).read_text(encoding="utf-8")


def _optional_body_value(args: Namespace) -> str | None:
    if getattr(args, "body", None) is not None or getattr(args, "body_file", None) is not None:
        return _body_value(args)
    return None


def _datetime_value(value: str, field: str) -> datetime:
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError as exc:
        raise ValueError(f"{field} must be timezone-aware ISO 8601") from exc
    if parsed.tzinfo is None:
        raise ValueError(f"{field} must be timezone-aware ISO 8601")
    return parsed


def _optional_datetime_value(value: str | None, field: str) -> datetime | None:
    if value is None:
        return None
    return _datetime_value(value, field)


def _optional_json_value(value: str | None) -> dict[str, object] | None:
    if value is None:
        return None
    parsed = json.loads(value)
    if not isinstance(parsed, dict):
        raise ValueError("recurrence JSON must be an object")
    return parsed


def _importance_value(args: Namespace) -> str:
    value = getattr(args, "importance", "normal")
    return str(value).strip().lower()


def _optional_importance_value(args: Namespace) -> str | None:
    value = getattr(args, "importance", None)
    if value is None:
        return None
    return str(value).strip().lower()


def _print_email_draft(draft: EmailDraft) -> None:
    print(f"Draft ID: {draft.draft_id}")
    print(f"Content Hash: {draft.content_hash}")
    print(f"Created: {draft.created_at.isoformat()}")
    print(f"Importance: {draft.importance}")
    if draft.is_threaded_reply:
        print("Threaded Reply: yes")
    if draft.quote_mode != "replace" or draft.source_conversation_id or draft.thread_warnings:
        print(f"Quote Mode: {draft.quote_mode}")
        print(f"Thread Preservation: {draft.thread_preservation_status}")
    for warning in draft.thread_warnings:
        print(f"Warning: {warning}")
    if draft.conversation_id:
        print(f"Conversation ID: {draft.conversation_id}")
    if draft.source_conversation_id:
        print(f"Source Conversation ID: {draft.source_conversation_id}")
    if draft.source_internet_message_id:
        print(f"Source Internet Message ID: {draft.source_internet_message_id}")
    if draft.draft_in_reply_to:
        print(f"Draft In-Reply-To: {draft.draft_in_reply_to}")
    if draft.draft_references:
        print(f"Draft References Source: {'yes' if draft.draft_references_source else 'no'}")
    print(f"To: {', '.join(draft.to) or '(none)'}")
    if draft.cc:
        print(f"Cc: {', '.join(draft.cc)}")
    if draft.bcc:
        print(f"Bcc: {', '.join(draft.bcc)}")
    if draft.reply_to:
        print(f"Reply-To: {', '.join(draft.reply_to)}")
    print(f"Subject: {draft.subject or '(no subject)'}")
    if draft.attachments:
        print("Attachments:")
        for attachment in draft.attachments:
            print(f" - {attachment.name or '(unnamed attachment)'}")
    print("Body:")
    print(draft.body or "(empty body)")


def _print_calendar_event(event: CalendarEvent) -> None:
    print(f"Event ID: {event.id}")
    print(f"Content Hash: {event.content_hash}")
    print(f"iCal UID: {event.ical_uid or '(none)'}")
    print(f"Calendar ID: {event.calendar_id or '(none)'}")
    print(f"Subject: {event.subject or '(no subject)'}")
    print(f"Start: {event.start.isoformat()}")
    print(f"End: {event.end.isoformat()}")
    print(f"Timezone: {event.timezone}")
    print(f"Location: {event.location or '(none)'}")
    print(f"Importance: {event.importance}")
    print(f"Online Meeting: {'yes' if event.is_online_meeting else 'no'}")
    if event.join_url:
        print(f"Join URL: {event.join_url}")
    attendees = ", ".join(attendee.email for attendee in event.attendees)
    print(f"Attendees: {attendees or '(none)'}")


def _print_calendar_action_result(result: CalendarActionResult) -> None:
    print(f"Action: {result.action}")
    print(f"Status: {result.status}")
    print(f"Event ID: {result.event_id}")
    print(f"Content Hash: {result.content_hash}")
    print(f"iCal UID: {result.ical_uid or '(none)'}")
    print(f"Calendar ID: {result.calendar_id or '(none)'}")
    print(f"Subject: {result.subject or '(no subject)'}")
    print(f"Start: {result.start.isoformat()}")
    print(f"End: {result.end.isoformat()}")


def _print_action_result(result: EmailActionResult) -> None:
    print(f"Status: {result.status}")
    print(f"Message ID: {result.message_id}")
    previous_message_id = result.previous_message_id
    if previous_message_id != result.message_id:
        print(f"Previous Message ID: {previous_message_id}")
    if result.folder_id:
        print(f"Folder ID: {result.folder_id}")
    if result.flag_status:
        print(f"Flag Status: {result.flag_status}")


def _print_write_error(exc: Exception) -> int:
    if isinstance(exc, AuthenticationError):
        print(f"Authentication failed: {exc}", file=sys.stderr)
        return 1
    if isinstance(exc, RateLimitedError):
        print(str(exc), file=sys.stderr)
        return 1
    if isinstance(exc, GraphAPIError):
        print(
            f"Microsoft Graph error {exc.status_code} ({exc.error_code}): {exc.message}",
            file=sys.stderr,
        )
        return 1
    print(str(exc), file=sys.stderr)
    return 1
