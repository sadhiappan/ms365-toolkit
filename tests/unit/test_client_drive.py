from __future__ import annotations

import hashlib
from typing import TYPE_CHECKING, Any

import pytest

from ms365_toolkit.client.drive import DriveClient
from ms365_toolkit.client.exceptions import SafetyDeniedError
from ms365_toolkit.config.loader import load_config, write_config_text
from ms365_toolkit.safety.audit import AuditLogger
from ms365_toolkit.safety.gate import (
    ConfiguredSafetyGate,
    DialogPreview,
    NoOpSafetyGate,
    SafetyResult,
)
from ms365_toolkit.safety.rate_limiter import RateLimiter

if TYPE_CHECKING:
    from pathlib import Path


class FakeGraph:
    def __init__(self) -> None:
        self.writes: list[dict[str, Any]] = []
        self.meta = {"id": "item", "name": "review.xlsx", "eTag": '"v1"', "file": {}}

    def get(self, path: str, **kwargs: Any) -> dict[str, Any]:
        return self.meta

    def put_bytes(self, path: str, **kwargs: Any) -> dict[str, Any]:
        self.writes.append({"path": path, **kwargs})
        return {**self.meta, "eTag": '"v2"', "@microsoft.graph.downloadUrl": "secret-url"}


def test_replace_is_conditional_and_does_not_return_download_secrets(tmp_path: Path) -> None:
    source = tmp_path / "review.xlsx"
    source.write_bytes(b"workbook")
    graph = FakeGraph()
    client = DriveClient(graph, safety_gate=NoOpSafetyGate(), upload_dirs=(str(tmp_path),))  # type: ignore[arg-type]
    result = client.replace(
        "drive",
        "item",
        source,
        expected_etag='"v1"',
        content_sha256=hashlib.sha256(b"workbook").hexdigest(),
    )
    assert graph.writes[0]["data"] == b"workbook"
    assert graph.writes[0]["headers"]["If-Match"] == '"v1"'
    assert result["id"] == "item"
    assert "@microsoft.graph.downloadUrl" not in result


@pytest.mark.parametrize("etag,digest", [('"stale"', None), ("*", None), ('"v1"', "0" * 64)])
def test_replace_rejects_stale_or_unreviewed_content(
    tmp_path: Path, etag: str, digest: str | None
) -> None:
    source = tmp_path / "review.xlsx"
    source.write_bytes(b"workbook")
    graph = FakeGraph()
    client = DriveClient(graph, safety_gate=NoOpSafetyGate(), upload_dirs=(str(tmp_path),))  # type: ignore[arg-type]
    with pytest.raises((ValueError, SafetyDeniedError)):
        client.replace(
            "drive",
            "item",
            source,
            expected_etag=etag,
            content_sha256=digest or hashlib.sha256(b"workbook").hexdigest(),
        )
    assert graph.writes == []


def test_replace_requires_safety_gate(tmp_path: Path) -> None:
    source = tmp_path / "review.xlsx"
    source.write_bytes(b"workbook")
    graph = FakeGraph()
    with pytest.raises(SafetyDeniedError):
        DriveClient(graph).replace(
            "drive",
            "item",
            source,
            expected_etag='"v1"',  # type: ignore[arg-type]
            content_sha256=hashlib.sha256(b"workbook").hexdigest(),
        )
    assert graph.writes == []


def test_replace_respects_safety_denial(tmp_path: Path) -> None:
    class DenyGate(NoOpSafetyGate):
        def full_check(self, operation: Any) -> SafetyResult:
            return SafetyResult(False, "rate_limit_exceeded")

    source = tmp_path / "review.xlsx"
    source.write_bytes(b"workbook")
    graph = FakeGraph()
    with pytest.raises(SafetyDeniedError, match="rate_limit_exceeded"):
        DriveClient(graph, safety_gate=DenyGate(), upload_dirs=(str(tmp_path),)).replace(  # type: ignore[arg-type]
            "drive",
            "item",
            source,
            expected_etag='"v1"',
            content_sha256=hashlib.sha256(b"workbook").hexdigest(),
        )
    assert graph.writes == []


def test_metadata_rejects_folder() -> None:
    graph = FakeGraph()
    graph.meta.pop("file")
    with pytest.raises(ValueError, match="existing file"):
        DriveClient(graph).metadata("drive", "item")  # type: ignore[arg-type]


def test_replace_rejects_oversize_before_write(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr("ms365_toolkit.client.drive.MAX_UPLOAD_BYTES", 3)
    source = tmp_path / "review.xlsx"
    source.write_bytes(b"workbook")
    graph = FakeGraph()
    with pytest.raises(ValueError, match="50 MiB"):
        DriveClient(graph, safety_gate=NoOpSafetyGate(), upload_dirs=(str(tmp_path),)).replace(  # type: ignore[arg-type]
            "drive",
            "item",
            source,
            expected_etag='"v1"',
            content_sha256=hashlib.sha256(b"workbook").hexdigest(),
        )
    assert graph.writes == []


def _replace(client: DriveClient, source: Path) -> dict[str, Any]:
    return client.replace(
        "drive",
        "item",
        source,
        expected_etag='"v1"',
        content_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),
    )


@pytest.mark.safety
def test_replace_rejects_source_when_no_upload_dirs_configured(tmp_path: Path) -> None:
    source = tmp_path / "review.xlsx"
    source.write_bytes(b"workbook")
    graph = FakeGraph()
    client = DriveClient(graph, safety_gate=NoOpSafetyGate())  # type: ignore[arg-type]
    with pytest.raises(SafetyDeniedError, match="upload_dirs"):
        _replace(client, source)
    assert graph.writes == []


@pytest.mark.safety
def test_replace_rejects_source_outside_upload_dirs(tmp_path: Path) -> None:
    allowed = tmp_path / "uploads"
    allowed.mkdir()
    source = tmp_path / "id_ed25519"
    source.write_bytes(b"private key")
    graph = FakeGraph()
    client = DriveClient(
        graph,  # type: ignore[arg-type]
        safety_gate=NoOpSafetyGate(),
        upload_dirs=(str(allowed),),
    )
    with pytest.raises(SafetyDeniedError, match="upload_dirs"):
        _replace(client, source)
    with pytest.raises(SafetyDeniedError, match="upload_dirs"):
        _replace(client, allowed / ".." / "id_ed25519")
    assert graph.writes == []


@pytest.mark.safety
def test_replace_rejects_symlink_into_upload_dir(tmp_path: Path) -> None:
    allowed = tmp_path / "uploads"
    allowed.mkdir()
    secret = tmp_path / "id_ed25519"
    secret.write_bytes(b"private key")
    link = allowed / "review.xlsx"
    link.symlink_to(secret)
    graph = FakeGraph()
    client = DriveClient(
        graph,  # type: ignore[arg-type]
        safety_gate=NoOpSafetyGate(),
        upload_dirs=(str(allowed),),
    )
    with pytest.raises(SafetyDeniedError, match="symlink"):
        _replace(client, link)
    assert graph.writes == []


def _configured_gate(tmp_path: Path, dialog: Any) -> ConfiguredSafetyGate:
    content = """
[auth]
tenant_id = "tenant"
client_id = "client"

[user]
endpoint = "me"
user_principal_name = ""
timezone = "America/Chicago"

[safety]
domain_allowlist = ["example.com"]
folder_allowlist = ["Archive"]
send_email_per_hour = 5
send_email_per_day = 20
draft_email_per_hour = 10
draft_email_per_day = 30
reply_email_per_hour = 5
reply_email_per_day = 20
forward_email_per_hour = 5
forward_email_per_day = 20
move_email_per_hour = 20
flag_email_per_hour = 50
create_event_per_hour = 5
create_event_per_day = 20
update_event_per_hour = 10
respond_event_per_hour = 10

[vip]
emails = []
domains = []

[intelligence]
critical_keywords = []
noise_keywords = []
action_keywords = []
""".strip()
    base = tmp_path / "profiles"
    write_config_text(base / "default" / "config.toml", content)
    config = load_config(base_dir=base)
    return ConfiguredSafetyGate(
        config=config,
        rate_limiter=RateLimiter(
            profile="default",
            rate_limits=config.safety.rate_limits,
            path=tmp_path / "rate_limits.sqlite3",
        ),
        audit_logger=AuditLogger(path=tmp_path / "audit.jsonl"),
        dialog=dialog,
    )


@pytest.mark.safety
def test_replace_shows_dialog_and_does_not_write_when_denied(tmp_path: Path) -> None:
    uploads = tmp_path / "uploads"
    uploads.mkdir()
    source = uploads / "local.xlsx"
    source.write_bytes(b"workbook")
    previews: list[DialogPreview] = []

    def deny(preview: DialogPreview) -> SafetyResult:
        previews.append(preview)
        return SafetyResult(False, "dialog_denied")

    graph = FakeGraph()
    graph.meta["webUrl"] = "https://contoso.sharepoint.com/review.xlsx"
    client = DriveClient(
        graph,  # type: ignore[arg-type]
        safety_gate=_configured_gate(tmp_path, deny),
        upload_dirs=(str(uploads),),
    )
    with pytest.raises(SafetyDeniedError, match="dialog_denied"):
        _replace(client, source)
    assert graph.writes == []
    assert len(previews) == 1
    body = previews[0].body
    assert "review.xlsx" in body
    assert "https://contoso.sharepoint.com/review.xlsx" in body
    assert str(source.resolve()) in body
    assert hashlib.sha256(b"workbook").hexdigest() in body
    assert "8 bytes" in body


@pytest.mark.safety
def test_replace_writes_after_dialog_approval(tmp_path: Path) -> None:
    uploads = tmp_path / "uploads"
    uploads.mkdir()
    source = uploads / "local.xlsx"
    source.write_bytes(b"workbook")
    graph = FakeGraph()
    client = DriveClient(
        graph,  # type: ignore[arg-type]
        safety_gate=_configured_gate(tmp_path, lambda preview: SafetyResult(True, "approved")),
        upload_dirs=(str(uploads),),
    )
    _replace(client, source)
    assert len(graph.writes) == 1
