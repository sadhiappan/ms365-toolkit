from __future__ import annotations

import secrets
from collections import OrderedDict
from dataclasses import dataclass, field


def _new_session_token() -> str:
    # Short random namespace so that refs minted by one server process never
    # collide with refs from a previous process. Without this, sequential refs
    # (e1, e2, ...) reset on restart, and a stale ref held by an agent could
    # silently resolve to a DIFFERENT email in the new process — a write-safety
    # hazard. With a per-process token, a foreign-session ref simply misses and
    # the agent is told to re-run the search.
    return secrets.token_hex(3)


@dataclass
class EmailRefStore:
    # Raised from the old default of 200: a couple of large searches used to
    # evict refs the agent had just received, forcing avoidable re-searches.
    max_refs: int = 2000
    session_token: str = field(default_factory=_new_session_token)
    _refs: OrderedDict[str, str] = field(default_factory=OrderedDict)
    _message_refs: dict[str, str] = field(default_factory=dict)
    _next_index: int = 1

    def ref_for(self, message_id: str) -> str:
        normalized_message_id = message_id.strip()
        if not normalized_message_id:
            raise ValueError("message id must be a non-empty string")
        existing = self._message_refs.get(normalized_message_id)
        if existing is not None:
            self._refs.move_to_end(existing)
            return existing
        ref = f"{self.session_token}-e{self._next_index}"
        self._next_index += 1
        self._refs[ref] = normalized_message_id
        self._message_refs[normalized_message_id] = ref
        self._evict_if_needed()
        return ref

    def resolve(self, message_ref: str) -> str | None:
        # Fails closed: an unknown or foreign-session ref returns None, and the
        # caller surfaces "unknown or expired; re-run search" rather than acting
        # on a guessed message id.
        normalized_ref = message_ref.strip()
        if not normalized_ref:
            return None
        message_id = self._refs.get(normalized_ref)
        if message_id is None:
            return None
        self._refs.move_to_end(normalized_ref)
        return message_id

    def _evict_if_needed(self) -> None:
        while len(self._refs) > self.max_refs:
            _, message_id = self._refs.popitem(last=False)
            self._message_refs.pop(message_id, None)
