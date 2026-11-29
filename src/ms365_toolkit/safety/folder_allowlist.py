from __future__ import annotations

import json
from dataclasses import dataclass
from typing import TYPE_CHECKING

from ms365_toolkit.config.loader import harden_dir, harden_file
from ms365_toolkit.safety.gate import SafetyResult

if TYPE_CHECKING:
    from collections.abc import Callable
    from pathlib import Path

SYSTEM_FOLDER_BLOCKLIST = frozenset(
    {
        "deleted items",
        "junk email",
        "outbox",
        "sent items",
        "drafts",
        "recoverable items deletions",
    }
)
# Graph well-known folder IDs are the no-space forms (deleteditems, junkemail,
# sentitems, ...). A move_message call can pass one of these directly as the
# destination, so comparing only the spaced display names above would miss them.
# We match on the space-stripped token, which collapses "Deleted Items",
# "deleted items", and "deleteditems" all to the same blocked value.
_SYSTEM_FOLDER_COMPACT = frozenset(name.replace(" ", "") for name in SYSTEM_FOLDER_BLOCKLIST)


def _is_system_folder(value: str) -> bool:
    return _normalize_name(value).replace(" ", "") in _SYSTEM_FOLDER_COMPACT


@dataclass
class FolderAllowlistChecker:
    profile: str
    allowed_folders: tuple[str, ...]
    folder_provider: Callable[[], list[dict[str, str]]]
    cache_path: Path

    def check_folder(self, folder_id: str) -> SafetyResult:
        mapping = self._load_mapping()
        folder_name = mapping.get(folder_id)
        if folder_name is None:
            mapping = self._refresh_mapping()
            folder_name = mapping.get(folder_id)
        if folder_name is None:
            # An unresolved folder_id may itself be a Graph well-known folder
            # name (e.g. "deleteditems") passed straight through as the move
            # destination; block those before the allowlist check.
            if _is_system_folder(folder_id):
                return SafetyResult(False, "system_folder_blocked")
            if _allowed_folder_name(folder_id, self.allowed_folders):
                return SafetyResult(True, "folder_allowed")
            return SafetyResult(False, "folder_not_found")
        if _is_system_folder(folder_name):
            return SafetyResult(False, "system_folder_blocked")
        if not _allowed_folder_name(folder_name, self.allowed_folders):
            return SafetyResult(False, "folder_not_allowed")
        return SafetyResult(True, "folder_allowed")

    def update_allowed_folders(self, allowed_folders: tuple[str, ...]) -> None:
        self.allowed_folders = allowed_folders

    def _load_mapping(self) -> dict[str, str]:
        if self.cache_path.exists():
            payload = json.loads(self.cache_path.read_text(encoding="utf-8"))
            if isinstance(payload, dict):
                return {str(key): str(value) for key, value in payload.items()}
        return self._refresh_mapping()

    def _refresh_mapping(self) -> dict[str, str]:
        mapping = {
            str(item.get("id", "")): str(item.get("display_name") or item.get("name") or "")
            for item in self.folder_provider()
            if item.get("id")
        }
        harden_dir(self.cache_path.parent)
        self.cache_path.write_text(json.dumps(mapping, sort_keys=True), encoding="utf-8")
        harden_file(self.cache_path)
        return mapping


def _normalize_name(value: str) -> str:
    return " ".join(value.strip().lower().split())


def _allowed_folder_name(value: str, allowed_folders: tuple[str, ...]) -> bool:
    if _is_system_folder(value):
        return False
    normalized_name = _normalize_name(value)
    return normalized_name in {_normalize_name(name) for name in allowed_folders}
