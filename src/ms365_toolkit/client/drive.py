from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import TYPE_CHECKING, Any
from urllib.parse import quote

from ms365_toolkit.client.exceptions import SafetyDeniedError
from ms365_toolkit.safety.gate import DialogPreview, WriteOperation

if TYPE_CHECKING:
    from ms365_toolkit.client.graph import GraphClient
    from ms365_toolkit.safety.gate import SafetyGate

MAX_UPLOAD_BYTES = 50 * 1024 * 1024
_FIELDS = ("id", "name", "size", "eTag", "lastModifiedDateTime", "webUrl")


class DriveClient:
    def __init__(
        self,
        graph: GraphClient,
        *,
        safety_gate: SafetyGate | None = None,
        upload_dirs: tuple[str, ...] = (),
    ) -> None:
        self.graph = graph
        self.safety_gate = safety_gate
        self.upload_dirs = upload_dirs

    def metadata(self, drive_id: str, item_id: str) -> dict[str, Any]:
        data = self.graph.get(
            self._path(drive_id, item_id), query={"$select": ",".join((*_FIELDS, "file"))}
        )
        if data.get("id") != item_id or "file" not in data:
            raise ValueError("target must be an existing file with the requested item ID")
        return {key: data[key] for key in _FIELDS if key in data}

    def replace(
        self, drive_id: str, item_id: str, source: Path, *, expected_etag: str, content_sha256: str
    ) -> dict[str, Any]:
        if (
            not expected_etag.strip()
            or "*" in expected_etag
            or any(ch in expected_etag for ch in "\r\n")
        ):
            raise ValueError("an exact non-wildcard eTag is required")
        if self.safety_gate is None:
            raise SafetyDeniedError(
                "file update requires a configured safety gate", "replace_drive_item"
            )
        if source.is_symlink():
            raise SafetyDeniedError("source must not be a symlink", "replace_drive_item")
        if not source.is_file():
            raise ValueError("source must be a regular local file")
        source = source.resolve(strict=True)
        if not any(source.is_relative_to(Path(d).resolve()) for d in self.upload_dirs):
            raise SafetyDeniedError(
                "source is outside the directories listed in safety.upload_dirs",
                "replace_drive_item",
            )
        with source.open("rb") as handle:
            data = handle.read(MAX_UPLOAD_BYTES + 1)
        if not data or len(data) > MAX_UPLOAD_BYTES:
            raise ValueError("source must contain 1 byte to 50 MiB")
        digest = hashlib.sha256(data).hexdigest()
        if digest != content_sha256:
            raise SafetyDeniedError(
                "local content hash changed; review the file again", "replace_drive_item"
            )
        metadata = self.metadata(drive_id, item_id)
        if metadata.get("eTag") != expected_etag:
            raise SafetyDeniedError(
                "remote version changed; read and reconcile before updating", "replace_drive_item"
            )
        canonical = json.dumps(
            {"drive_id": drive_id, "item_id": item_id, "etag": expected_etag, "sha256": digest},
            sort_keys=True,
        )
        decision = self.safety_gate.full_check(
            WriteOperation(
                tool_name="replace_drive_item",
                canonical_payload=canonical,
                payload_hash=hashlib.sha256(canonical.encode()).hexdigest(),
                target_endpoint=self._path(drive_id, item_id),
                dialog_preview=DialogPreview(
                    title="Confirm File Replacement",
                    body="\n".join(
                        (
                            f"Replace: {metadata.get('name', '(unnamed)')}",
                            f"Location: {metadata.get('webUrl', '(unknown)')}",
                            f"Drive: {drive_id}",
                            f"Item: {item_id}",
                            f"Version (eTag): {expected_etag}",
                            f"With local file: {source}",
                            f"Size: {len(data)} bytes",
                            f"SHA-256: {digest}",
                        )
                    ),
                ),
            )
        )
        if not decision.allowed:
            raise SafetyDeniedError(decision.reason, "replace_drive_item")
        updated = self.graph.put_bytes(
            self._path(drive_id, item_id) + "/content",
            data=data,
            headers={"If-Match": expected_etag},
        )
        if updated.get("id") != item_id:
            raise ValueError("unexpected item ID after update; inspect the destination")
        return {
            **{key: updated[key] for key in _FIELDS if key in updated},
            "uploaded_sha256": digest,
            "uploaded_bytes": len(data),
        }

    @staticmethod
    def _path(drive_id: str, item_id: str) -> str:
        if not drive_id.strip() or not item_id.strip():
            raise ValueError("drive_id and item_id are required")
        return f"drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}"
