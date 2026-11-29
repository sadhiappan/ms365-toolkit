from __future__ import annotations

import json
import os
from dataclasses import dataclass
from datetime import UTC, datetime, timedelta
from hashlib import sha256
from typing import TYPE_CHECKING, Any

from ms365_toolkit.config.loader import harden_dir

if TYPE_CHECKING:
    from pathlib import Path


@dataclass(frozen=True)
class ReplyDraftSafetyRegistry:
    path: Path
    ttl_days: int = 30

    def record(
        self,
        *,
        draft_id: str,
        conversation_id: str,
        recipients: tuple[str, ...],
    ) -> None:
        normalized_draft_id = draft_id.strip()
        if not normalized_draft_id:
            raise ValueError("draft_id must be a non-empty string")
        recipient_hashes = sorted({_address_hash(recipient) for recipient in recipients})
        data = self._pruned(self._load())
        data[normalized_draft_id] = {
            "conversation_id": conversation_id,
            "recipient_hashes": recipient_hashes,
            "created_at": datetime.now(UTC).isoformat(),
        }
        self._write(data)

    def matching_exempt_recipients(
        self,
        *,
        draft_id: str,
        conversation_id: str,
        recipients: tuple[str, ...],
    ) -> tuple[str, ...]:
        entry = self._load().get(draft_id.strip())
        if not isinstance(entry, dict):
            return ()
        if entry.get("conversation_id") != conversation_id:
            return ()
        recipient_hashes = entry.get("recipient_hashes")
        if not isinstance(recipient_hashes, list):
            return ()
        allowed = {value for value in recipient_hashes if isinstance(value, str)}
        return tuple(recipient for recipient in recipients if _address_hash(recipient) in allowed)

    def _load(self) -> dict[str, Any]:
        if not self.path.exists():
            return {}
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return {}
        if not isinstance(data, dict):
            return {}
        return {key: value for key, value in data.items() if isinstance(key, str)}

    def _write(self, data: dict[str, Any]) -> None:
        harden_dir(self.path.parent)
        tmp_path = self.path.with_name(f"{self.path.name}.tmp")
        encoded = json.dumps(data, sort_keys=True, separators=(",", ":")).encode("utf-8")
        fd = os.open(tmp_path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        try:
            os.write(fd, encoded)
        finally:
            os.close(fd)
        os.replace(tmp_path, self.path)
        os.chmod(self.path, 0o600)

    def _pruned(self, data: dict[str, Any]) -> dict[str, Any]:
        cutoff = datetime.now(UTC) - timedelta(days=self.ttl_days)
        pruned: dict[str, Any] = {}
        for draft_id, entry in data.items():
            if not isinstance(entry, dict):
                continue
            created_at = _parse_datetime(entry.get("created_at"))
            if created_at is None or created_at < cutoff:
                continue
            pruned[draft_id] = entry
        return pruned


def _address_hash(address: str) -> str:
    return sha256(address.strip().lower().encode("utf-8")).hexdigest()


def _parse_datetime(value: Any) -> datetime | None:
    if not isinstance(value, str) or not value:
        return None
    try:
        return datetime.fromisoformat(value.replace("Z", "+00:00")).astimezone(UTC)
    except ValueError:
        return None
