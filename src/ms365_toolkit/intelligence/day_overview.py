from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from ms365_toolkit.intelligence.calendar_scoring import ScoredEvent, score_event

if TYPE_CHECKING:
    from ms365_toolkit.config.loader import ToolkitConfig
    from ms365_toolkit.models.calendar import CalendarEvent


@dataclass(frozen=True)
class FreeTimeBlock:
    start_iso: str
    end_iso: str


@dataclass(frozen=True)
class Conflict:
    first_event_id: str
    second_event_id: str


@dataclass(frozen=True)
class DayOverview:
    ranked_events: tuple[ScoredEvent, ...]
    free_blocks: tuple[FreeTimeBlock, ...]
    conflicts: tuple[Conflict, ...]


def day_overview(events: list[CalendarEvent], config: ToolkitConfig) -> DayOverview:
    # Cancelled events must not create phantom busy time or conflicts.
    active_events = [event for event in events if not event.is_cancelled]
    ordered_events = sorted(active_events, key=lambda event: event.start)
    ranked_events = tuple(
        sorted(
            (score_event(event, config) for event in ordered_events),
            key=lambda item: item.score,
            reverse=True,
        )
    )

    # Conflicts: every overlapping pair, not just adjacent ones. Events are sorted
    # by start, so for a fixed earlier event, once a later event starts at/after
    # its end no subsequent event can overlap it either (starts only increase).
    conflicts: list[Conflict] = []
    for index, current in enumerate(ordered_events):
        for other in ordered_events[index + 1 :]:
            if other.start >= current.end:
                break
            conflicts.append(
                Conflict(first_event_id=current.id, second_event_id=other.id)
            )

    # Free blocks: gaps between the running "busy_until" high-water mark and the
    # next event's start. Using the max end seen so far (not the previous event's
    # end) avoids reporting free time that an earlier long meeting still occupies.
    free_blocks: list[FreeTimeBlock] = []
    busy_until = None
    for event in ordered_events:
        if busy_until is not None and event.start > busy_until:
            free_blocks.append(
                FreeTimeBlock(
                    start_iso=busy_until.isoformat(),
                    end_iso=event.start.isoformat(),
                )
            )
        if busy_until is None or event.end > busy_until:
            busy_until = event.end

    return DayOverview(
        ranked_events=ranked_events,
        free_blocks=tuple(free_blocks),
        conflicts=tuple(conflicts),
    )
