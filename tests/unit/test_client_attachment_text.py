from __future__ import annotations

import io
import zipfile

import pytest

from ms365_toolkit.client.attachment_text import (
    MAX_DECOMPRESSED_BYTES,
    extract_attachment_text,
)
from ms365_toolkit.models.email import EmailAttachment

pytestmark = pytest.mark.unit


def _attachment(name: str, content_type: str) -> EmailAttachment:
    return EmailAttachment(
        id="att-1",
        name=name,
        content_type=content_type,
        size=100,
        is_inline=False,
        is_reference=False,
        odata_type="#microsoft.graph.fileAttachment",
    )


def _zip_bomb_bytes() -> bytes:
    # A tiny archive whose ZIP directory advertises a huge uncompressed member.
    # We craft the central-directory sizes so the guard trips before any parser
    # attempts to inflate the payload.
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        # Highly compressible payload: declared/actual uncompressed size is huge,
        # compressed size is tiny.
        archive.writestr("word/document.xml", b"\x00" * (MAX_DECOMPRESSED_BYTES + 1024))
    return buffer.getvalue()


def test_extract_attachment_text_rejects_zip_bomb() -> None:
    bomb = _zip_bomb_bytes()
    # Sanity: the compressed archive itself is small (well under the byte cap),
    # so only the decompressed-size guard can catch it.
    assert len(bomb) < 1_000_000

    with pytest.raises(ValueError, match="decompress"):
        extract_attachment_text(
            _attachment(
                "evil.docx",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            ),
            bomb,
        )


def test_extract_attachment_text_rejects_understated_bomb_via_ratio() -> None:
    # Central directory that would (hypothetically) understate the total but
    # still carries one member with an absurd compression ratio over the member
    # threshold. Uses a large-but-under-total member so only the ratio guard trips.
    from ms365_toolkit.client.attachment_text import MAX_MEMBER_BYTES

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("word/document.xml", b"\x00" * (MAX_MEMBER_BYTES + 4096))
    payload = buffer.getvalue()
    assert len(payload) < 1_000_000

    with pytest.raises(ValueError, match=r"compression ratio|decompress"):
        extract_attachment_text(
            _attachment(
                "evil.docx",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            ),
            payload,
        )


def test_extract_attachment_text_reads_normal_docx() -> None:
    docx = __import__("docx").Document()
    docx.add_paragraph("Hello world")
    buffer = io.BytesIO()
    docx.save(buffer)

    result = extract_attachment_text(
        _attachment(
            "ok.docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ),
        buffer.getvalue(),
    )

    assert "Hello world" in result.text_content
