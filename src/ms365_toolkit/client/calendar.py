from __future__ import annotations

import json
import re
from dataclasses import replace
from datetime import UTC, datetime, timedelta
from typing import TYPE_CHECKING, Any, Protocol, TypeVar
from urllib.parse import quote

import jwt

from ms365_toolkit.client.exceptions import AuthenticationError, GraphAPIError, SafetyDeniedError
from ms365_toolkit.client.paging import GraphPage, graph_next_link
from ms365_toolkit.client.sanitize import strip_html
from ms365_toolkit.graph_datetime import graph_zoneinfo, parse_graph_datetime
from ms365_toolkit.models.calendar import (
    Attendee,
    CalendarActionResult,
    CalendarEvent,
    ExtractedMeetingTranscript,
    FreeBusySlot,
    MeetingActionItem,
    MeetingAiInsight,
    MeetingMentionEvent,
    MeetingNotePoint,
    MeetingTranscript,
    TranscriptSegment,
)
from ms365_toolkit.safety import (
    DialogPreview,
    WriteOperation,
    canonicalize_event,
    compute_hash,
)

if TYPE_CHECKING:
    from ms365_toolkit.client.graph import GraphClient
    from ms365_toolkit.safety import SafetyGate


class SupportsMeetingWindow(Protocol):
    @property
    def created_at(self) -> datetime: ...

    @property
    def end_at(self) -> datetime: ...


T = TypeVar("T", bound=SupportsMeetingWindow)


class CalendarClient:
    def __init__(
        self,
        graph: GraphClient,
        *,
        online_meeting_graph: GraphClient | None = None,
        transcript_graph: GraphClient | None = None,
        ai_insights_graph: GraphClient | None = None,
        safety_gate: SafetyGate | None = None,
    ) -> None:
        self.graph = graph
        self.online_meeting_graph = online_meeting_graph or graph
        self.transcript_graph = transcript_graph or self.online_meeting_graph
        self.ai_insights_graph = ai_insights_graph
        self.safety_gate = safety_gate

    def list_events(
        self,
        *,
        start: datetime,
        end: datetime,
        calendar_id: str | None = None,
        calendar_filter: str | None = None,
    ) -> list[CalendarEvent]:
        return self.list_events_page(
            start=start,
            end=end,
            calendar_id=calendar_id,
            calendar_filter=calendar_filter,
        ).items

    def list_events_page(
        self,
        *,
        start: datetime | None = None,
        end: datetime | None = None,
        calendar_id: str | None = None,
        calendar_filter: str | None = None,
        next_link: str | None = None,
    ) -> GraphPage[CalendarEvent]:
        if next_link:
            response = self.graph.get(next_link, query=None)
            return self._events_page_from_response(response)
        if start is None or end is None:
            raise ValueError("start and end are required unless next_link is provided")
        path = _calendar_view_path(calendar_id)
        query: dict[str, Any] = {
            "startDateTime": _to_graph_datetime(start),
            "endDateTime": _to_graph_datetime(end),
            "$orderby": "start/dateTime",
        }
        if calendar_filter:
            query["$filter"] = calendar_filter
        response = self.graph.get(path, query=query)
        return self._events_page_from_response(response)

    def get_event(self, event_id: str) -> CalendarEvent:
        response = self.graph.get(_event_path(event_id))
        return self._event_from_item(response)

    def find_free_slots(
        self,
        *,
        attendees: list[str],
        start: datetime,
        end: datetime,
        duration: int,
    ) -> list[FreeBusySlot]:
        response = self.graph.post(
            "calendar/getSchedule",
            body={
                "schedules": attendees,
                "startTime": {"dateTime": _to_graph_datetime(start), "timeZone": "UTC"},
                "endTime": {"dateTime": _to_graph_datetime(end), "timeZone": "UTC"},
                "availabilityViewInterval": duration,
            },
        )
        slots: list[FreeBusySlot] = []
        for schedule in response.get("value", []):
            for item in schedule.get("scheduleItems", []):
                slots.append(
                    FreeBusySlot(
                        start=_parse_graph_datetime(item.get("start", {})),
                        end=_parse_graph_datetime(item.get("end", {})),
                        status=item.get("status", "unknown"),
                    )
                )
        return slots

    def list_calendars(self) -> list[dict[str, str]]:
        return self.list_calendars_page().items

    def list_calendars_page(self, *, next_link: str | None = None) -> GraphPage[dict[str, str]]:
        response = (
            self.graph.get(next_link, query=None)
            if next_link
            else self.graph.get("calendars", query={"$top": 100})
        )
        return GraphPage(
            items=[
                {"id": item.get("id", ""), "name": item.get("name", "")}
                for item in response.get("value", [])
            ],
            next_link=graph_next_link(response),
        )

    def search_events(
        self,
        *,
        query: str,
        start: datetime | None = None,
        end: datetime | None = None,
    ) -> list[CalendarEvent]:
        return self.search_events_page(query=query, start=start, end=end).items

    def search_events_page(
        self,
        *,
        query: str,
        start: datetime | None = None,
        end: datetime | None = None,
        next_link: str | None = None,
    ) -> GraphPage[CalendarEvent]:
        if next_link:
            response = self.graph.get(next_link, query=None)
            return self._events_page_from_response(response)
        filters = [f"contains(subject,'{_escape_odata_string(query)}')"]
        if start is not None:
            filters.append(f"start/dateTime ge '{_to_graph_datetime(start)}'")
        if end is not None:
            filters.append(f"end/dateTime le '{_to_graph_datetime(end)}'")
        response = self.graph.get("events", query={"$filter": " and ".join(filters)})
        return self._events_page_from_response(response)

    def create_event(
        self,
        *,
        subject: str,
        start: datetime,
        end: datetime,
        timezone: str | None = None,
        body: str = "",
        location: str = "",
        required_attendees: tuple[str, ...] = (),
        optional_attendees: tuple[str, ...] = (),
        categories: tuple[str, ...] = (),
        importance: str = "normal",
        calendar_id: str | None = None,
        is_online_meeting: bool = False,
        recurrence: dict[str, Any] | None = None,
    ) -> CalendarEvent:
        self._require_write_support("create_event")
        normalized_subject = _required_text(subject, "subject")
        normalized_start, normalized_end = _normalize_window(start, end)
        normalized_timezone = _normalize_timezone(timezone, self.graph.config.user.timezone)
        normalized_required = _normalize_emails(required_attendees)
        normalized_optional = _normalize_emails(optional_attendees)
        normalized_importance = _normalize_importance(importance)
        payload = _event_payload(
            subject=normalized_subject,
            start=normalized_start,
            end=normalized_end,
            timezone=normalized_timezone,
            body=body,
            location=location,
            required_attendees=normalized_required,
            optional_attendees=normalized_optional,
            categories=categories,
            importance=normalized_importance,
            is_online_meeting=is_online_meeting,
            recurrence=recurrence,
        )
        event = _operation_event(
            subject=normalized_subject,
            start=normalized_start,
            end=normalized_end,
            timezone=normalized_timezone,
            body=body,
            location=location,
            required_attendees=normalized_required,
            optional_attendees=normalized_optional,
            categories=categories,
            importance=normalized_importance,
            calendar_id=calendar_id or "",
            is_online_meeting=is_online_meeting,
            recurrence=recurrence,
        )
        canonical = canonicalize_event(event)
        attendees = normalized_required + normalized_optional
        self._run_safety_check(
            WriteOperation(
                tool_name="create_event",
                payload_hash=compute_hash(canonical),
                canonical_payload=canonical,
                recipients=attendees,
                dialog_preview=DialogPreview(
                    title="Confirm Calendar Event Create",
                    body=_event_dialog_body(
                        event,
                        action="Create",
                        target=_calendar_target_label(self.graph.config),
                    ),
                ),
                target_endpoint=self.graph.config.user.endpoint,
                target_user=self.graph.config.user.user_principal_name,
            )
        )
        item = self.graph.post(_events_collection_path(calendar_id), body=payload)
        return self._event_from_item(item)

    def update_event(
        self,
        event_id: str,
        *,
        content_hash: str,
        subject: str | None = None,
        start: datetime | None = None,
        end: datetime | None = None,
        timezone: str | None = None,
        body: str | None = None,
        location: str | None = None,
        required_attendees: tuple[str, ...] | None = None,
        optional_attendees: tuple[str, ...] | None = None,
        categories: tuple[str, ...] | None = None,
        importance: str | None = None,
        calendar_id: str | None = None,
        is_online_meeting: bool | None = None,
        recurrence: dict[str, Any] | None = None,
    ) -> CalendarEvent:
        normalized_event_id = _required_text(event_id, "event_id")
        normalized_hash = _required_text(content_hash, "content_hash")
        self._require_write_support("update_event")
        current = self._event_from_item(
            self.graph.get(_event_path(normalized_event_id, calendar_id))
        )
        current_canonical = canonicalize_event(current)
        if compute_hash(current_canonical) != normalized_hash:
            raise SafetyDeniedError(
                "hash_mismatch",
                "update_event",
                "event contents changed since the content hash was issued",
            )
        normalized_timezone = _normalize_timezone(timezone, current.timezone)
        normalized_start = start if start is not None else current.start
        normalized_end = end if end is not None else current.end
        normalized_start, normalized_end = _normalize_window(normalized_start, normalized_end)
        payload = _event_update_payload(
            subject=subject,
            start=start,
            end=end,
            timezone=normalized_timezone,
            body=body,
            location=location,
            required_attendees=required_attendees,
            optional_attendees=optional_attendees,
            categories=categories,
            importance=importance,
            is_online_meeting=is_online_meeting,
            recurrence=recurrence,
        )
        if not payload:
            raise ValueError("provide at least one event field to update")
        updated_event = _updated_operation_event(
            current,
            subject=subject,
            start=normalized_start,
            end=normalized_end,
            timezone=normalized_timezone,
            body=body,
            location=location,
            required_attendees=required_attendees,
            optional_attendees=optional_attendees,
            categories=categories,
            importance=importance,
            is_online_meeting=is_online_meeting,
            recurrence=recurrence,
        )
        canonical = canonicalize_event(updated_event)
        recipients = tuple(attendee.email for attendee in updated_event.attendees)
        existing_recipients = tuple(attendee.email for attendee in current.attendees)
        self._run_safety_check(
            WriteOperation(
                tool_name="update_event",
                payload_hash=compute_hash(canonical),
                canonical_payload=canonical,
                recipients=recipients,
                domain_exempt_recipients=existing_recipients,
                dialog_preview=DialogPreview(
                    title="Confirm Calendar Event Update",
                    body=_event_dialog_body(
                        updated_event,
                        action="Update",
                        target=_calendar_target_label(self.graph.config),
                    ),
                ),
                ical_uid=current.ical_uid,
                operation_id=current.ical_uid or current.id,
                target_endpoint=self.graph.config.user.endpoint,
                target_user=self.graph.config.user.user_principal_name,
            )
        )
        item = self.graph.patch(_event_path(normalized_event_id, calendar_id), body=payload)
        return self._event_from_item(item)

    def cancel_event(
        self,
        event_id: str,
        *,
        content_hash: str,
        comment: str = "",
        calendar_id: str | None = None,
    ) -> CalendarActionResult:
        normalized_event_id = _required_text(event_id, "event_id")
        normalized_hash = _required_text(content_hash, "content_hash")
        self._require_write_support("update_event")
        current = self._event_from_item(
            self.graph.get(_event_path(normalized_event_id, calendar_id))
        )
        canonical = canonicalize_event(current)
        if compute_hash(canonical) != normalized_hash:
            raise SafetyDeniedError(
                "hash_mismatch",
                "update_event",
                "event contents changed since the content hash was issued",
            )
        recipients = tuple(attendee.email for attendee in current.attendees)
        self._run_safety_check(
            WriteOperation(
                tool_name="update_event",
                payload_hash=compute_hash(canonical),
                canonical_payload=canonical,
                recipients=recipients,
                domain_exempt_recipients=recipients,
                dialog_preview=DialogPreview(
                    title="Confirm Calendar Event Cancel",
                    body=_event_dialog_body(
                        current,
                        action="Cancel",
                        comment=comment,
                        target=_calendar_target_label(self.graph.config),
                    ),
                ),
                ical_uid=current.ical_uid,
                operation_id=current.ical_uid or current.id,
                target_endpoint=self.graph.config.user.endpoint,
                target_user=self.graph.config.user.user_principal_name,
            )
        )
        self.graph.post(
            f"{_event_path(normalized_event_id, calendar_id)}/cancel",
            body={"comment": comment},
        )
        return _calendar_action_result(current, action="cancel_event", status="cancelled")

    def respond_event(
        self,
        event_id: str,
        *,
        content_hash: str,
        response: str,
        comment: str = "",
        send_response: bool = True,
        calendar_id: str | None = None,
    ) -> CalendarActionResult:
        normalized_event_id = _required_text(event_id, "event_id")
        normalized_hash = _required_text(content_hash, "content_hash")
        normalized_response = _normalize_response(response)
        self._require_write_support("respond_event")
        current = self._event_from_item(
            self.graph.get(_event_path(normalized_event_id, calendar_id))
        )
        canonical = canonicalize_event(current)
        if compute_hash(canonical) != normalized_hash:
            raise SafetyDeniedError(
                "hash_mismatch",
                "respond_event",
                "event contents changed since the content hash was issued",
            )
        self._run_safety_check(
            WriteOperation(
                tool_name="respond_event",
                payload_hash=compute_hash(canonical),
                canonical_payload=canonical,
                dialog_preview=DialogPreview(
                    title="Confirm Calendar Event Response",
                    body=_event_dialog_body(
                        current,
                        action=f"Respond {normalized_response}",
                        comment=comment,
                        target=_calendar_target_label(self.graph.config),
                    ),
                ),
                ical_uid=current.ical_uid,
                operation_id=f"{current.ical_uid or current.id}:{normalized_response}",
                target_endpoint=self.graph.config.user.endpoint,
                target_user=self.graph.config.user.user_principal_name,
            )
        )
        self.graph.post(
            (
                f"{_event_path(normalized_event_id, calendar_id)}/"
                f"{_response_action(normalized_response)}"
            ),
            body={"comment": comment, "sendResponse": send_response},
        )
        return _calendar_action_result(
            current,
            action="respond_event",
            status=normalized_response,
        )

    def list_meeting_transcripts(
        self,
        *,
        event_id: str | None = None,
        join_web_url: str | None = None,
        online_meeting_id: str | None = None,
        top: int = 10,
    ) -> list[MeetingTranscript]:
        self._ensure_supported_online_meeting_endpoint()
        event = self._event_for_online_meeting_artifact(event_id)
        meeting_id = self._resolve_online_meeting_id(
            join_web_url=event.join_url if event is not None else join_web_url,
            online_meeting_id=online_meeting_id,
        )
        transcripts = self._meeting_transcripts(
            meeting_id,
            top=_bounded_top(top, maximum=50),
        )
        if event is None:
            return transcripts
        return self._transcripts_for_event_window(transcripts, event=event)

    def read_meeting_transcript(
        self,
        *,
        event_id: str | None = None,
        join_web_url: str | None = None,
        online_meeting_id: str | None = None,
        transcript_id: str | None = None,
        max_chars: int = 20_000,
    ) -> ExtractedMeetingTranscript:
        if max_chars <= 0:
            raise ValueError("max_chars must be a positive integer")
        self._ensure_supported_online_meeting_endpoint()
        event = self._event_for_online_meeting_artifact(event_id)
        meeting_id = self._resolve_online_meeting_id(
            join_web_url=event.join_url if event is not None else join_web_url,
            online_meeting_id=online_meeting_id,
        )
        if transcript_id is not None and transcript_id.strip():
            transcript = self._meeting_transcript(meeting_id, transcript_id.strip())
        else:
            transcripts = self._meeting_transcripts(meeting_id, top=None)
            if event is not None:
                transcripts = self._transcripts_for_event_window(transcripts, event=event)
            transcript = self._select_transcript(transcripts, transcript_id=None)
        try:
            content = self.transcript_graph.get_bytes(
                "onlineMeetings/"
                f"{_path_segment('online_meeting_id', meeting_id)}/transcripts/"
                f"{_path_segment('transcript_id', transcript.id)}/content"
            ).decode("utf-8", errors="replace")
        except GraphAPIError as exc:
            raise _meeting_transcript_permission_error(exc) from exc
        segments = _extract_transcript_segments(content)
        text_content, segments, is_truncated = _truncate_transcript_segments(segments, max_chars)
        warnings: list[str] = []
        if not text_content:
            warnings.append("No extractable transcript text found.")
        if is_truncated:
            warnings.append(f"Content truncated to {max_chars} characters.")
        return ExtractedMeetingTranscript(
            transcript=transcript,
            format="vtt" if content.lstrip().startswith("WEBVTT") else "text",
            text_content=text_content,
            is_truncated=is_truncated,
            warnings=tuple(warnings),
            segments=segments,
        )

    def list_meeting_ai_insights(
        self,
        *,
        event_id: str | None = None,
        join_web_url: str | None = None,
        online_meeting_id: str | None = None,
        top: int = 10,
    ) -> list[MeetingAiInsight]:
        self._ensure_supported_online_meeting_endpoint()
        graph = self._require_ai_insights_graph()
        user_id = _current_user_id(graph.token)
        if not user_id:
            raise AuthenticationError("meeting notes require a signed-in user token")
        event = self._event_for_online_meeting_artifact(event_id)
        meeting_id = self._resolve_online_meeting_id(
            join_web_url=event.join_url if event is not None else join_web_url,
            online_meeting_id=online_meeting_id,
        )
        insights = self._meeting_ai_insights(
            graph,
            user_id=user_id,
            meeting_id=meeting_id,
            top=_bounded_top(top, maximum=25),
        )
        if event is None:
            return insights
        return self._ai_insights_for_event_window(insights, event=event)

    def read_meeting_ai_insight(
        self,
        *,
        event_id: str | None = None,
        join_web_url: str | None = None,
        online_meeting_id: str | None = None,
        ai_insight_id: str | None = None,
    ) -> MeetingAiInsight:
        self._ensure_supported_online_meeting_endpoint()
        graph = self._require_ai_insights_graph()
        user_id = _current_user_id(graph.token)
        if not user_id:
            raise AuthenticationError("meeting notes require a signed-in user token")
        event = self._event_for_online_meeting_artifact(event_id)
        meeting_id = self._resolve_online_meeting_id(
            join_web_url=event.join_url if event is not None else join_web_url,
            online_meeting_id=online_meeting_id,
        )
        insights = self._meeting_ai_insights(
            graph,
            user_id=user_id,
            meeting_id=meeting_id,
            top=None,
        )
        if event is not None and ai_insight_id is None:
            insights = self._ai_insights_for_event_window(insights, event=event)
        insight = self._select_ai_insight(insights, ai_insight_id=ai_insight_id)
        try:
            response = graph.get(
                "https://graph.microsoft.com/v1.0/copilot/users/"
                f"{_path_segment('user_id', user_id)}/onlineMeetings/"
                f"{_path_segment('online_meeting_id', meeting_id)}/aiInsights/"
                f"{_path_segment('ai_insight_id', insight.id)}"
            )
        except GraphAPIError as exc:
            raise _meeting_notes_permission_error(exc) from exc
        if not isinstance(response, dict):
            raise GraphAPIError(0, "InvalidMeetingInsight", "meeting insight lookup failed")
        return self._ai_insight_from_item(response)

    def _event_from_item(self, item: dict[str, Any]) -> CalendarEvent:
        attendees = tuple(
            self._attendee_from_item(value) for value in (item.get("attendees") or [])
        )
        body = (item.get("body") or {}).get("content", "")
        start_time = item.get("start") or {}
        end_time = item.get("end") or {}
        location = (item.get("location") or {}).get("displayName", "")
        response_status = (item.get("responseStatus") or {}).get("response", "none")
        organizer = (
            ((item.get("organizer") or {}).get("emailAddress") or {}).get("address", "")
        )
        event = CalendarEvent(
            id=item.get("id", ""),
            subject=item.get("subject", ""),
            start=_parse_graph_datetime(start_time),
            end=_parse_graph_datetime(end_time),
            timezone=start_time.get("timeZone", "UTC"),
            location=location,
            body_content=strip_html(body),
            attendees=attendees,
            is_online_meeting=bool(item.get("isOnlineMeeting", False)),
            is_cancelled=bool(item.get("isCancelled", False)),
            importance=item.get("importance", "normal"),
            categories=tuple(item.get("categories", [])),
            recurrence=str(item.get("recurrence")) if item.get("recurrence") is not None else None,
            organizer=organizer,
            response_status=response_status,
            calendar_id=(item.get("calendar") or {}).get("id", ""),
            join_url=_event_join_url(item),
            ical_uid=_string_value(item.get("iCalUId")),
        )
        return replace(event, content_hash=compute_hash(canonicalize_event(event)))

    def _events_page_from_response(self, response: dict[str, Any]) -> GraphPage[CalendarEvent]:
        return GraphPage(
            items=[self._event_from_item(item) for item in response.get("value", [])],
            next_link=graph_next_link(response),
        )

    def _attendee_from_item(self, item: dict[str, Any]) -> Attendee:
        email = item.get("emailAddress") or {}
        status = item.get("status") or {}
        return Attendee(
            email=email.get("address", ""),
            name=email.get("name", ""),
            response=status.get("response", "none"),
            type=item.get("type", "required"),
        )

    def _resolve_online_meeting_id(
        self,
        *,
        join_web_url: str | None = None,
        online_meeting_id: str | None = None,
    ) -> str:
        if online_meeting_id is not None and online_meeting_id.strip():
            return online_meeting_id.strip()
        normalized_join_url = (join_web_url or "").strip()
        if not normalized_join_url:
            raise ValueError("provide join_web_url or online_meeting_id")
        response = self.online_meeting_graph.get(
            "onlineMeetings",
            query={
                "$filter": f"JoinWebUrl eq '{_escape_odata_string(normalized_join_url)}'",
            },
        )
        for item in response.get("value", []):
            if not isinstance(item, dict):
                continue
            meeting_id = _string_value(item.get("id"))
            if meeting_id:
                return meeting_id
        raise ValueError("online meeting was not found for the provided join URL")

    def _event_for_online_meeting_artifact(self, event_id: str | None) -> CalendarEvent | None:
        if event_id is None or not event_id.strip():
            return None
        event = self.graph.get(
            f"events/{_path_segment('event_id', event_id)}",
            query={"$select": "id,start,end,isOnlineMeeting,onlineMeeting,onlineMeetingUrl"},
        )
        if not isinstance(event, dict):
            raise GraphAPIError(0, "InvalidEvent", "event lookup failed")
        parsed = self._event_from_item(event)
        if parsed.join_url:
            return parsed
        raise ValueError("event does not have an online meeting join URL")

    def _meeting_transcripts(
        self,
        meeting_id: str,
        *,
        top: int | None,
    ) -> list[MeetingTranscript]:
        try:
            items = _paged_graph_values(
                self.transcript_graph,
                f"onlineMeetings/{_path_segment('online_meeting_id', meeting_id)}/transcripts",
                query={"$top": top} if top is not None else None,
                maximum=top,
            )
        except GraphAPIError as exc:
            raise _meeting_transcript_permission_error(exc) from exc
        return [self._transcript_from_item(item) for item in items]

    def _meeting_transcript(self, meeting_id: str, transcript_id: str) -> MeetingTranscript:
        try:
            item = self.transcript_graph.get(
                "onlineMeetings/"
                f"{_path_segment('online_meeting_id', meeting_id)}/transcripts/"
                f"{_path_segment('transcript_id', transcript_id)}"
            )
        except GraphAPIError as exc:
            raise _meeting_transcript_permission_error(exc) from exc
        return self._transcript_from_item(item)

    def _meeting_ai_insights(
        self,
        graph: GraphClient,
        *,
        user_id: str,
        meeting_id: str,
        top: int | None,
    ) -> list[MeetingAiInsight]:
        try:
            items = _paged_graph_values(
                graph,
                (
                    "https://graph.microsoft.com/v1.0/copilot/users/"
                    f"{_path_segment('user_id', user_id)}/onlineMeetings/"
                    f"{_path_segment('online_meeting_id', meeting_id)}/aiInsights"
                ),
                query={"$top": top} if top is not None else None,
                maximum=top,
            )
        except GraphAPIError as exc:
            raise _meeting_notes_permission_error(exc) from exc
        return [self._ai_insight_from_item(item) for item in items]

    def _transcript_from_item(self, item: dict[str, Any]) -> MeetingTranscript:
        organizer = item.get("meetingOrganizer")
        if not isinstance(organizer, dict):
            organizer = {}
        organizer_user = organizer.get("user")
        if not isinstance(organizer_user, dict):
            organizer_user = {}
        return MeetingTranscript(
            id=_string_value(item.get("id")),
            meeting_id=_string_value(item.get("meetingId")),
            call_id=_string_value(item.get("callId")),
            created_at=_parse_graph_datetime(item.get("createdDateTime")),
            end_at=_parse_graph_datetime(item.get("endDateTime")),
            content_correlation_id=_string_value(item.get("contentCorrelationId")),
            transcript_content_url=_string_value(item.get("transcriptContentUrl")),
            organizer_user_id=_string_value(organizer_user.get("id")),
            organizer_display_name=_string_value(organizer_user.get("displayName")),
            organizer_tenant_id=_string_value(organizer_user.get("tenantId")),
        )

    def _ai_insight_from_item(self, item: dict[str, Any]) -> MeetingAiInsight:
        viewpoint = item.get("viewpoint")
        if not isinstance(viewpoint, dict):
            viewpoint = {}
        return MeetingAiInsight(
            id=_string_value(item.get("id")),
            call_id=_string_value(item.get("callId")),
            content_correlation_id=_string_value(item.get("contentCorrelationId")),
            created_at=_parse_graph_datetime(item.get("createdDateTime")),
            end_at=_parse_graph_datetime(item.get("endDateTime")),
            meeting_notes=tuple(
                self._meeting_note_point_from_item(note) for note in item.get("meetingNotes", [])
            ),
            action_items=tuple(
                self._meeting_action_item_from_item(action)
                for action in item.get("actionItems", [])
            ),
            mention_events=tuple(
                self._meeting_mention_event_from_item(event)
                for event in viewpoint.get("mentionEvents", [])
            ),
        )

    def _meeting_note_point_from_item(self, item: dict[str, Any]) -> MeetingNotePoint:
        return MeetingNotePoint(
            title=_string_value(item.get("title")),
            text=_string_value(item.get("text")),
            subpoints=tuple(
                self._meeting_note_point_from_item(subpoint)
                for subpoint in item.get("subpoints", [])
            ),
        )

    def _meeting_action_item_from_item(self, item: dict[str, Any]) -> MeetingActionItem:
        return MeetingActionItem(
            title=_string_value(item.get("title")),
            text=_string_value(item.get("text")),
            owner_display_name=_string_value(item.get("ownerDisplayName")),
        )

    def _meeting_mention_event_from_item(self, item: dict[str, Any]) -> MeetingMentionEvent:
        speaker = item.get("speaker")
        if not isinstance(speaker, dict):
            speaker = {}
        speaker_user = speaker.get("user")
        if not isinstance(speaker_user, dict):
            speaker_user = {}
        return MeetingMentionEvent(
            event_at=_parse_graph_datetime(item.get("eventDateTime")),
            speaker_name=_string_value(speaker_user.get("displayName")),
            speaker_user_id=_string_value(speaker_user.get("id")),
            transcript_utterance=_string_value(item.get("transcriptUtterance")),
        )

    def _select_transcript(
        self,
        transcripts: list[MeetingTranscript],
        *,
        transcript_id: str | None,
    ) -> MeetingTranscript:
        if transcript_id is not None and transcript_id.strip():
            for transcript in transcripts:
                if transcript.id == transcript_id.strip():
                    return transcript
            raise ValueError("transcript_id was not found for the specified meeting")
        if not transcripts:
            raise ValueError("no transcripts were found for the specified meeting")
        return max(transcripts, key=lambda item: item.created_at.timestamp())

    def _select_ai_insight(
        self,
        insights: list[MeetingAiInsight],
        *,
        ai_insight_id: str | None,
    ) -> MeetingAiInsight:
        if ai_insight_id is not None and ai_insight_id.strip():
            for insight in insights:
                if insight.id == ai_insight_id.strip():
                    return insight
            raise ValueError("ai_insight_id was not found for the specified meeting")
        if not insights:
            raise ValueError("no meeting notes were found for the specified meeting")
        return max(insights, key=lambda item: item.created_at.timestamp())

    def _ensure_supported_online_meeting_endpoint(self) -> None:
        if self.graph.config.user.endpoint != "me":
            raise ValueError("Meeting transcripts and notes only support user.endpoint='me'")

    def _transcripts_for_event_window(
        self,
        transcripts: list[MeetingTranscript],
        *,
        event: CalendarEvent,
    ) -> list[MeetingTranscript]:
        return _artifacts_for_event_window(transcripts, event=event)

    def _ai_insights_for_event_window(
        self,
        insights: list[MeetingAiInsight],
        *,
        event: CalendarEvent,
    ) -> list[MeetingAiInsight]:
        return _artifacts_for_event_window(insights, event=event)

    def _require_ai_insights_graph(self) -> GraphClient:
        if self.ai_insights_graph is None:
            raise AuthenticationError("meeting notes are not configured for this client")
        return self.ai_insights_graph

    def _require_write_support(self, tool_name: str) -> None:
        if self.safety_gate is None:
            raise SafetyDeniedError(
                "safety_gate_unavailable",
                tool_name,
                "configured safety gate required for write operations",
            )

    def _run_safety_check(self, operation: WriteOperation) -> None:
        if self.safety_gate is None:
            raise SafetyDeniedError(
                "safety_gate_unavailable",
                operation.tool_name,
                "configured safety gate required for write operations",
            )
        result = self.safety_gate.full_check(operation)
        if result.allowed:
            return
        raise SafetyDeniedError(
            result.reason,
            operation.tool_name,
            _safety_denial_details(result.reason),
        )


def _events_collection_path(calendar_id: str | None = None) -> str:
    normalized_calendar_id = (calendar_id or "").strip()
    if not normalized_calendar_id:
        return "events"
    return f"calendars/{_path_segment('calendar_id', normalized_calendar_id)}/events"


def _calendar_view_path(calendar_id: str | None = None) -> str:
    normalized_calendar_id = (calendar_id or "").strip()
    if not normalized_calendar_id:
        return "calendarView"
    return f"calendars/{_path_segment('calendar_id', normalized_calendar_id)}/calendarView"


def _event_path(event_id: str, calendar_id: str | None = None) -> str:
    normalized_event_id = _required_text(event_id, "event_id")
    normalized_calendar_id = (calendar_id or "").strip()
    if not normalized_calendar_id:
        return f"events/{_path_segment('event_id', normalized_event_id)}"
    return (
        f"calendars/{_path_segment('calendar_id', normalized_calendar_id)}/events/"
        f"{_path_segment('event_id', normalized_event_id)}"
    )


def _event_payload(
    *,
    subject: str,
    start: datetime,
    end: datetime,
    timezone: str,
    body: str,
    location: str,
    required_attendees: tuple[str, ...],
    optional_attendees: tuple[str, ...],
    categories: tuple[str, ...],
    importance: str,
    is_online_meeting: bool,
    recurrence: dict[str, Any] | None,
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "subject": subject,
        "start": _datetime_timezone_payload(start, timezone),
        "end": _datetime_timezone_payload(end, timezone),
        "importance": importance,
    }
    if body:
        payload["body"] = {"contentType": "html", "content": body}
    if location:
        payload["location"] = {"displayName": location}
    attendees = _attendee_payload(required_attendees, attendee_type="required")
    attendees.extend(_attendee_payload(optional_attendees, attendee_type="optional"))
    if attendees:
        payload["attendees"] = attendees
    if categories:
        payload["categories"] = list(categories)
    if is_online_meeting:
        payload["isOnlineMeeting"] = True
        payload["onlineMeetingProvider"] = "teamsForBusiness"
    if recurrence is not None:
        payload["recurrence"] = recurrence
    return payload


def _event_update_payload(
    *,
    subject: str | None,
    start: datetime | None,
    end: datetime | None,
    timezone: str,
    body: str | None,
    location: str | None,
    required_attendees: tuple[str, ...] | None,
    optional_attendees: tuple[str, ...] | None,
    categories: tuple[str, ...] | None,
    importance: str | None,
    is_online_meeting: bool | None,
    recurrence: dict[str, Any] | None,
) -> dict[str, Any]:
    payload: dict[str, Any] = {}
    if subject is not None:
        payload["subject"] = _required_text(subject, "subject")
    if start is not None:
        payload["start"] = _datetime_timezone_payload(start, timezone)
    if end is not None:
        payload["end"] = _datetime_timezone_payload(end, timezone)
    if body is not None:
        payload["body"] = {"contentType": "html", "content": body}
    if location is not None:
        payload["location"] = {"displayName": location}
    if required_attendees is not None or optional_attendees is not None:
        required = _normalize_emails(required_attendees or ())
        optional = _normalize_emails(optional_attendees or ())
        attendees = _attendee_payload(required, attendee_type="required")
        attendees.extend(_attendee_payload(optional, attendee_type="optional"))
        payload["attendees"] = attendees
    if categories is not None:
        payload["categories"] = list(categories)
    if importance is not None:
        payload["importance"] = _normalize_importance(importance)
    if is_online_meeting is not None:
        payload["isOnlineMeeting"] = is_online_meeting
        if is_online_meeting:
            payload["onlineMeetingProvider"] = "teamsForBusiness"
    if recurrence is not None:
        payload["recurrence"] = recurrence
    return payload


def _operation_event(
    *,
    subject: str,
    start: datetime,
    end: datetime,
    timezone: str,
    body: str,
    location: str,
    required_attendees: tuple[str, ...],
    optional_attendees: tuple[str, ...],
    categories: tuple[str, ...],
    importance: str,
    calendar_id: str,
    is_online_meeting: bool,
    recurrence: dict[str, Any] | None,
) -> CalendarEvent:
    attendees = tuple(
        [
            *(Attendee(email, "", "none", "required") for email in required_attendees),
            *(Attendee(email, "", "none", "optional") for email in optional_attendees),
        ]
    )
    return CalendarEvent(
        id="",
        subject=subject,
        start=start,
        end=end,
        timezone=timezone,
        location=location,
        body_content=strip_html(body),
        attendees=attendees,
        is_online_meeting=is_online_meeting,
        is_cancelled=False,
        importance=importance,
        categories=categories,
        recurrence=json_dumps_or_none(recurrence),
        organizer="",
        response_status="none",
        calendar_id=calendar_id,
    )


def _updated_operation_event(
    current: CalendarEvent,
    *,
    subject: str | None,
    start: datetime,
    end: datetime,
    timezone: str,
    body: str | None,
    location: str | None,
    required_attendees: tuple[str, ...] | None,
    optional_attendees: tuple[str, ...] | None,
    categories: tuple[str, ...] | None,
    importance: str | None,
    is_online_meeting: bool | None,
    recurrence: dict[str, Any] | None,
) -> CalendarEvent:
    attendees = current.attendees
    if required_attendees is not None or optional_attendees is not None:
        required = _normalize_emails(required_attendees or ())
        optional = _normalize_emails(optional_attendees or ())
        attendees = tuple(
            [
                *(Attendee(email, "", "none", "required") for email in required),
                *(Attendee(email, "", "none", "optional") for email in optional),
            ]
        )
    return replace(
        current,
        subject=current.subject if subject is None else _required_text(subject, "subject"),
        start=start,
        end=end,
        timezone=timezone,
        location=current.location if location is None else location,
        body_content=current.body_content if body is None else strip_html(body),
        attendees=attendees,
        is_online_meeting=(
            current.is_online_meeting if is_online_meeting is None else is_online_meeting
        ),
        importance=current.importance if importance is None else _normalize_importance(importance),
        categories=current.categories if categories is None else categories,
        recurrence=current.recurrence if recurrence is None else json_dumps_or_none(recurrence),
    )


def _attendee_payload(
    attendees: tuple[str, ...],
    *,
    attendee_type: str,
) -> list[dict[str, Any]]:
    return [
        {
            "emailAddress": {"address": attendee},
            "type": attendee_type,
        }
        for attendee in attendees
    ]


def _datetime_timezone_payload(value: datetime, timezone: str) -> dict[str, str]:
    local_value = _datetime_for_timezone(value, timezone)
    return {
        "dateTime": local_value.replace(tzinfo=None).isoformat(),
        "timeZone": timezone,
    }


def _datetime_for_timezone(value: datetime, timezone: str) -> datetime:
    if timezone.upper() == "UTC":
        return value.astimezone(UTC)
    try:
        return value.astimezone(graph_zoneinfo(timezone))
    except ValueError:
        return value


def _normalize_window(start: datetime, end: datetime) -> tuple[datetime, datetime]:
    if start.tzinfo is None or end.tzinfo is None:
        raise ValueError("start and end must be timezone-aware datetimes")
    if end <= start:
        raise ValueError("end must be later than start")
    return start, end


def _normalize_emails(values: tuple[str, ...]) -> tuple[str, ...]:
    normalized = tuple(item.strip() for item in values)
    if any(not item for item in normalized):
        raise ValueError("attendee lists must not contain empty values")
    return normalized


def _normalize_timezone(value: str | None, fallback: str) -> str:
    normalized = (value or fallback or "UTC").strip()
    if not normalized:
        raise ValueError("timezone must be a non-empty string")
    return normalized


def _normalize_importance(value: str) -> str:
    normalized = value.strip().lower()
    if normalized not in {"low", "normal", "high"}:
        raise ValueError("importance must be one of: low, normal, high")
    return normalized


def _normalize_response(value: str) -> str:
    normalized = value.strip().lower().replace("_", "-")
    if normalized not in {"accept", "tentative", "decline"}:
        raise ValueError("response must be one of: accept, tentative, decline")
    return normalized


def _response_action(value: str) -> str:
    return "tentativelyAccept" if value == "tentative" else value


def _required_text(value: str, field: str) -> str:
    normalized = value.strip()
    if not normalized:
        raise ValueError(f"{field} must be a non-empty string")
    return normalized


def _event_dialog_body(
    event: CalendarEvent,
    *,
    action: str,
    comment: str = "",
    target: str = "",
) -> str:
    attendees = ", ".join(attendee.email for attendee in event.attendees) or "(none)"
    parts = [
        f"Action: {action}",
    ]
    if target:
        parts.append(f"Calendar Target: {target}")
    parts.extend(
        [
            f"Subject: {event.subject or '(no subject)'}",
            f"Start: {event.start.isoformat()}",
            f"End: {event.end.isoformat()}",
            f"Location: {event.location or '(none)'}",
            f"Attendees: {attendees}",
        ]
    )
    if event.recurrence:
        parts.append(f"Recurrence: {event.recurrence}")
    if comment:
        parts.append(f"Comment: {comment}")
    if event.body_content:
        parts.extend(("", event.body_content))
    return "\n".join(parts)


def _calendar_target_label(config: Any) -> str:
    if config.user.endpoint == "users":
        return f"users/{config.user.user_principal_name}"
    return "me"


def _calendar_action_result(
    event: CalendarEvent,
    *,
    action: str,
    status: str,
) -> CalendarActionResult:
    return CalendarActionResult(
        action=action,
        status=status,
        event_id=event.id,
        ical_uid=event.ical_uid,
        content_hash=event.content_hash,
        subject=event.subject,
        start=event.start,
        end=event.end,
        calendar_id=event.calendar_id,
    )


def _safety_denial_details(reason: str) -> str | None:
    mapping = {
        "allowlist_denied": "attendee outside domain allowlist",
        "rate_limit_exceeded": "rate limit exceeded",
        "rate_limit_unavailable": "rate limiter unavailable",
        "dialog_cancelled": "calendar action cancelled at confirmation dialog",
        "hash_mismatch": "event contents changed since the content hash was issued",
    }
    return mapping.get(reason)


def json_dumps_or_none(value: dict[str, Any] | None) -> str | None:
    if value is None:
        return None
    return json.dumps(value, sort_keys=True, separators=(",", ":"))


def _to_graph_datetime(value: datetime) -> str:
    if value.tzinfo is None:
        value = value.replace(tzinfo=UTC)
    return value.astimezone(UTC).isoformat().replace("+00:00", "Z")


def _parse_graph_datetime(value: Any) -> datetime:
    if isinstance(value, str):
        return parse_graph_datetime(value)
    if not isinstance(value, dict):
        return datetime.fromtimestamp(0, tz=UTC)
    return parse_graph_datetime(value.get("dateTime"), value.get("timeZone", "UTC"))


def _extract_transcript_segments(content: str) -> tuple[TranscriptSegment, ...]:
    blocks = re.split(r"\r?\n\r?\n", content.replace("\ufeff", "").strip())
    segments: list[TranscriptSegment] = []
    for block in blocks:
        lines = [line.strip() for line in block.splitlines() if line.strip()]
        if not lines:
            continue
        if lines[0].upper() in {"WEBVTT", "STYLE", "REGION"} or lines[0].startswith("NOTE"):
            continue
        timestamp_index = next(
            (index for index, line in enumerate(lines) if _parse_vtt_timestamp_line(line)),
            -1,
        )
        if timestamp_index < 0:
            continue
        timestamp = _parse_vtt_timestamp_line(lines[timestamp_index])
        if timestamp is None:
            continue
        speaker, text = _normalize_transcript_segment(lines[timestamp_index + 1 :])
        if text:
            segments.append(
                TranscriptSegment(
                    start=timestamp[0],
                    end=timestamp[1],
                    speaker=speaker,
                    text=text,
                )
            )
    return tuple(segments)


def _parse_vtt_timestamp_line(line: str) -> tuple[str, str] | None:
    if "-->" not in line:
        return None
    start, end = line.split("-->", 1)
    start_parts = start.strip().split()
    end_parts = end.strip().split()
    if not start_parts or not end_parts:
        return None
    start_timestamp = _normalize_vtt_timestamp(start_parts[0])
    end_timestamp = _normalize_vtt_timestamp(end_parts[0])
    if start_timestamp is None or end_timestamp is None:
        return None
    return start_timestamp, end_timestamp


def _normalize_vtt_timestamp(value: str) -> str | None:
    normalized = value.replace(",", ".")
    if not re.fullmatch(r"\d{2}:\d{2}(?::\d{2})?\.\d{3}", normalized):
        return None
    if normalized.count(":") == 1:
        return f"00:{normalized}"
    return normalized


def _normalize_transcript_segment(lines: list[str]) -> tuple[str, str]:
    speaker = ""
    text_lines: list[str] = []
    for line in lines:
        normalized = line.strip()
        if not normalized:
            continue
        match = re.match(r"<v(?:\s+([^>]+))?>(.*)", normalized)
        if match is not None:
            speaker = speaker or (match.group(1) or "").strip()
            normalized = match.group(2)
        normalized = normalized.replace("</v>", "")
        text = re.sub(r"\s+([,.;:!?])", r"\1", strip_html(normalized)).strip()
        if text:
            text_lines.append(text)
    return speaker, "\n".join(text_lines).strip()


def _segments_to_transcript_text(segments: tuple[TranscriptSegment, ...]) -> str:
    return "\n\n".join(_segment_text_content(segment) for segment in segments)


def _segment_text_content(segment: TranscriptSegment) -> str:
    if segment.speaker:
        return f"{segment.speaker}: {segment.text}"
    return segment.text


def _truncate_transcript_segments(
    segments: tuple[TranscriptSegment, ...],
    max_chars: int,
) -> tuple[str, tuple[TranscriptSegment, ...], bool]:
    text_content = _segments_to_transcript_text(segments)
    truncated_text, is_truncated = _truncate_text(text_content, max_chars)
    if not is_truncated:
        return text_content, segments, False

    kept_segments: list[TranscriptSegment] = []
    used_chars = 0
    for segment in segments:
        separator_chars = 2 if kept_segments else 0
        display_text = _segment_text_content(segment)
        available = max_chars - used_chars - separator_chars
        if available <= 0:
            break
        if len(display_text) <= available:
            kept_segments.append(segment)
            used_chars += separator_chars + len(display_text)
            continue
        prefix = f"{segment.speaker}: " if segment.speaker else ""
        available_text = available - len(prefix)
        if available_text > 0:
            segment_text, _ = _truncate_text(segment.text, available_text)
            kept_segments.append(
                TranscriptSegment(
                    start=segment.start,
                    end=segment.end,
                    speaker=segment.speaker,
                    text=segment_text,
                )
            )
        break
    return truncated_text, tuple(kept_segments), True

def _truncate_text(text: str, max_chars: int) -> tuple[str, bool]:
    if len(text) <= max_chars:
        return text, False
    return text[:max_chars].rstrip(), True


def _escape_odata_string(value: str) -> str:
    return value.replace("'", "''")


def _string_value(value: Any) -> str:
    if isinstance(value, str):
        return value
    return ""


def _event_join_url(item: dict[str, Any]) -> str:
    online_meeting = item.get("onlineMeeting")
    if isinstance(online_meeting, dict):
        join_url = _string_value(online_meeting.get("joinUrl"))
        if join_url:
            return join_url
    return _string_value(item.get("onlineMeetingUrl"))


def _current_user_id(token: str) -> str:
    try:
        payload = jwt.decode(token, options={"verify_signature": False, "verify_aud": False})
    except jwt.PyJWTError:
        payload = {}
    return _string_value(payload.get("oid") or payload.get("sub"))


def _paged_graph_values(
    graph: GraphClient,
    path: str,
    *,
    query: dict[str, Any] | None = None,
    maximum: int | None = None,
) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    next_path = path
    next_query = query
    while next_path:
        response = graph.get(next_path, query=next_query)
        values = [item for item in response.get("value", []) if isinstance(item, dict)]
        if maximum is None:
            items.extend(values)
        else:
            remaining = maximum - len(items)
            if remaining <= 0:
                break
            items.extend(values[:remaining])
            if len(items) >= maximum:
                break
        next_path = _string_value(response.get("@odata.nextLink"))
        next_query = None
    return items


def _artifacts_for_event_window(items: list[T], *, event: CalendarEvent) -> list[T]:
    grace_before = timedelta(hours=1)
    grace_after = timedelta(hours=2)
    by_end = [item for item in items if event.start <= item.end_at <= (event.end + grace_after)]
    if by_end:
        return by_end
    by_created = [
        item
        for item in items
        if (event.start - grace_before) <= item.created_at <= (event.end + grace_after)
    ]
    return by_created or items


def _path_segment(name: str, value: str) -> str:
    normalized = value.strip()
    if not normalized:
        raise ValueError(f"{name} must be a non-empty string")
    return quote(normalized, safe="")


def _bounded_top(value: int, *, maximum: int) -> int:
    if value <= 0:
        raise ValueError("top must be a positive integer")
    return min(value, maximum)


def _meeting_transcript_permission_error(error: GraphAPIError) -> GraphAPIError:
    return _permission_error(
        error,
        markers=("onlinemeetingtranscript.read.all",),
        message=(
            "Meeting transcript reads require OnlineMeetingTranscript.Read.All consent; "
            "run auth login --meeting-transcripts"
        ),
    )


def _meeting_notes_permission_error(error: GraphAPIError) -> GraphAPIError:
    return _permission_error(
        error,
        markers=("onlinemeetingaiinsight.read.all",),
        message=(
            "Meeting notes require OnlineMeetingAiInsight.Read.All consent and a "
            "Copilot-licensed user; run auth login --meeting-notes"
        ),
    )


def _permission_error(
    error: GraphAPIError,
    *,
    markers: tuple[str, ...],
    message: str,
) -> GraphAPIError:
    if error.status_code != 403:
        return error
    normalized_message = error.message.lower()
    if not any(
        marker in normalized_message
        for marker in (*markers, "missing role permissions", "insufficient privileges")
    ):
        return error
    return GraphAPIError(error.status_code, error.error_code, message)
