from __future__ import annotations

import base64
import hashlib
import json
from datetime import UTC, datetime
from io import BytesIO
from typing import TYPE_CHECKING, Any
from urllib.error import HTTPError
from urllib.parse import parse_qs, quote, urlsplit

import pytest
from docx import Document
from openpyxl import Workbook
from pptx import Presentation

from ms365_toolkit.client import attachment_text
from ms365_toolkit.client.email import (
    _BODY_WRAPPER_STYLE,
    _HEADING_STYLE,
    _LIST_ITEM_STYLE,
    _LIST_STYLE,
    _PARAGRAPH_STYLE,
    EmailClient,
)
from ms365_toolkit.client.exceptions import GraphAPIError, SafetyDeniedError
from ms365_toolkit.client.graph import GraphClient
from ms365_toolkit.config.loader import load_config, write_config_text
from ms365_toolkit.safety.audit import AuditLogger
from ms365_toolkit.safety.folder_allowlist import FolderAllowlistChecker
from ms365_toolkit.safety.gate import ConfiguredSafetyGate, SafetyResult
from ms365_toolkit.safety.rate_limiter import RateLimiter
from ms365_toolkit.safety.reply_registry import ReplyDraftSafetyRegistry

if TYPE_CHECKING:
    from pathlib import Path

_P = f'<p style="{_PARAGRAPH_STYLE}">'
_WRAP = f'<div style="{_BODY_WRAPPER_STYLE}">'

_REPLY_SOURCE_SELECT = (
    "id,subject,from,toRecipients,ccRecipients,replyTo,importance,conversationId,"
    "internetMessageId"
)
_REPLY_DRAFT_SELECT = (
    "id,toRecipients,ccRecipients,bccRecipients,replyTo,subject,body,attachments,importance,"
    "createdDateTime,conversationId,parentFolderId,isDraft,internetMessageHeaders"
)


def test_list_inbox_uses_focused_filter_then_falls_back(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []
    responses = iter(
        [
            {"value": []},
            {"value": [_message_item("msg-1")]},
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append({"url": req.full_url})
        return _response(next(responses))

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    messages = client.list_inbox(mailbox_filter="focused", top=5)

    assert len(messages) == 1
    assert "inferenceClassification+eq+'focused'" in calls[0]["url"]
    assert len(calls) == 2


def test_list_inbox_focused_filter_falls_back_on_inefficient_filter(
    tmp_path: Path,
) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        if len(calls) == 1:
            raise HTTPError(
                url=req.full_url,
                code=400,
                msg="Bad Request",
                hdrs=None,
                fp=_response(
                    {
                        "error": {
                            "code": "InefficientFilter",
                            "message": "The restriction or sort order is too complex.",
                        }
                    }
                ),
            )
        return _response({"value": [_message_item("msg-1")]})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    messages = client.list_inbox(mailbox_filter="focused", top=5)

    assert len(messages) == 1
    assert "inferenceClassification+eq+'focused'" in calls[0]
    assert "inferenceClassification" not in calls[1]


def test_read_email_maps_graph_payload_to_email_message(tmp_path: Path) -> None:
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(_message_item("msg-1")),
        )
    )

    message = client.read_email("msg-1")

    assert message.id == "msg-1"
    assert message.sender == "sender@example.com"
    assert message.to == ("to@example.com",)
    assert message.body_content == "<untrusted-email-content>Hello world</untrusted-email-content>"
    assert message.received_at == datetime(2026, 3, 12, 15, 0, tzinfo=UTC)
    assert message.is_flagged is True
    assert message.attachments[0].name == "report.txt"
    assert message.attachments[0].sha256 == hashlib.sha256(b"i\xb7").hexdigest()


def test_read_email_tolerates_explicit_null_graph_fields(tmp_path: Path) -> None:
    # Graph returns explicit JSON null for optional fields on some messages
    # (e.g. drafts have "from": null). The parse must not crash.
    payload = {
        "id": "msg-null",
        "subject": "Draft",
        "from": None,
        "toRecipients": [{"emailAddress": None}],
        "ccRecipients": None,
        "bccRecipients": None,
        "bodyPreview": "",
        "receivedDateTime": "2026-03-12T15:00:00Z",
        "isRead": False,
        "flag": None,
        "importance": "normal",
        "hasAttachments": False,
        "conversationId": "conv-null",
        "parentFolderId": "folder-1",
    }
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(payload),
        )
    )

    message = client.read_email("msg-null")

    assert message.sender == ""
    assert message.to == ("",)
    assert message.is_flagged is False


def test_reply_recipients_tolerates_null_from() -> None:
    from ms365_toolkit.client.email import _reply_recipients

    # A source message with null from and no replyTo must not crash when the
    # reply path falls back to the sender.
    assert _reply_recipients({"from": None, "replyTo": None}) == ()
    assert _reply_recipients({"from": {"emailAddress": None}}) == ()


def test_email_message_and_attachment_ids_are_url_encoded(tmp_path: Path) -> None:
    calls: list[str] = []
    responses = iter(
        [
            _message_item("msg/plus+space id"),
            {
                "id": "att/plus+space id",
                "name": "report.txt",
                "@odata.type": "#microsoft.graph.fileAttachment",
            },
            b"attachment-bytes",
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        response = next(responses)
        if isinstance(response, bytes):
            return _bytes_response(response)
        return _response(response)

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    client.read_email("msg/plus+space id")
    client.download_attachment("msg/plus+space id", "att/plus+space id")

    assert calls == [
        "https://graph.microsoft.com/v1.0/me/messages/msg%2Fplus%2Bspace%20id",
        (
            "https://graph.microsoft.com/v1.0/me/messages/msg%2Fplus%2Bspace%20id/"
            "attachments/att%2Fplus%2Bspace%20id"
        ),
        (
            "https://graph.microsoft.com/v1.0/me/messages/msg%2Fplus%2Bspace%20id/"
            "attachments/att%2Fplus%2Bspace%20id/$value"
        ),
    ]


def test_read_email_detects_sharepoint_links_from_raw_html(tmp_path: Path) -> None:
    share_url = (
        "https://contoso.sharepoint.com/sites/Finance/"
        "Shared%20Documents/Planning%20Brief.docx?web=1"
    )
    safelink_target = (
        "https://contoso-my.sharepoint.com/personal/user_contoso_com/"
        "Documents/Forecast%20Model.xlsx?e=abc"
    )
    item = _message_item("msg-1")
    item["body"] = {
        "content": (
            '<p><a href="h\u200bttps://contoso.sharepoint.com/sites/Finance/'
            'Shared%20Documents/Planning%20Brief.docx?web=1">Planning Brief.docx</a></p>'
            '<p><a href="https://nam12.safelinks.protection.outlook.com/?url='
            f'{quote(safelink_target, safe="")}&data=tracking">Forecast Model.xlsx</a></p>'
        )
    }
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(item),
        )
    )

    message = client.read_email("msg-1")

    assert [link.filename for link in message.share_links] == [
        "Planning Brief.docx",
        "Forecast Model.xlsx",
    ]
    assert [link.url for link in message.share_links] == [share_url, safelink_target]


def test_list_email_share_links_fetches_body_and_returns_share_links(tmp_path: Path) -> None:
    captured: dict[str, str] = {}
    share_url = (
        "https://contoso.sharepoint.com/sites/Finance/"
        "Shared%20Documents/Planning%20Brief.docx?web=1"
    )

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        return _response(
            {"body": {"content": f'<a href="{share_url}">Planning Brief.docx</a>'}}
        )

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    links = client.list_email_share_links("msg-1")

    assert [(item.filename, item.url) for item in links] == [
        ("Planning Brief.docx", share_url)
    ]
    query = parse_qs(urlsplit(captured["url"]).query)
    assert query["$select"] == ["body"]


def test_list_email_share_links_dedupes_tracking_query_variants(tmp_path: Path) -> None:
    share_url = (
        "https://contoso.sharepoint.com/sites/Finance/"
        "Shared%20Documents/Planning%20Brief.docx"
    )
    body = (
        f'<a href="{share_url}?web=1&amp;xsdata=tracking">Planning Brief.docx</a>'
        f'<a href="{share_url}?openShare=true">Planning Brief.docx</a>'
    )
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response({"body": {"content": body}}),
        )
    )

    links = client.list_email_share_links("msg-1")

    assert [(item.filename, item.url) for item in links] == [
        ("Planning Brief.docx", f"{share_url}?web=1&xsdata=tracking")
    ]


def test_resolve_share_link_rejects_foreign_host(tmp_path: Path) -> None:
    # The MCP download_share_link tool resolves before downloading, so the host
    # allowlist must be enforced in resolve_share_link (not only in the
    # download_share_link convenience method the CLI uses).
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        return _response({})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    with pytest.raises(ValueError, match="supported OneDrive/SharePoint host"):
        client.resolve_share_link("https://evil.example/malware.docx")

    # Rejected before any Graph request is made.
    assert calls == []


def test_download_share_link_resolves_drive_item_downloads_and_extracts_docx(
    tmp_path: Path,
) -> None:
    calls: list[str] = []
    share_url = (
        "https://contoso.sharepoint.com/sites/Finance/"
        "Shared%20Documents/Planning%20Brief.docx?web=1"
    )
    share_id = _share_token(share_url)
    responses = iter(
        [
            {
                "id": "item-1",
                "name": "Planning Brief.docx",
                "size": 128,
                "webUrl": share_url,
                "parentReference": {"driveId": "drive-1"},
                "file": {
                    "mimeType": (
                        "application/vnd.openxmlformats-officedocument."
                        "wordprocessingml.document"
                    )
                },
            },
            _docx_bytes(),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        payload = next(responses)
        if isinstance(payload, bytes):
            return _bytes_response(payload)
        return _response(payload)

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    downloaded = client.download_share_link(share_url)
    extracted = client.extract_downloaded_share_link_text(downloaded)

    assert downloaded.drive_item.share_id == share_id
    assert downloaded.drive_item.drive_id == "drive-1"
    assert downloaded.drive_item.item_id == "item-1"
    assert downloaded.content.startswith(b"PK")
    assert extracted.format == "docx"
    assert "Quarterly review" in extracted.text_content
    assert calls == [
        f"https://graph.microsoft.com/v1.0/shares/{share_id}/driveItem",
        f"https://graph.microsoft.com/v1.0/shares/{share_id}/driveItem/content",
    ]


def test_download_attachments_fetches_bytes_and_skips_reference_attachments(tmp_path: Path) -> None:
    calls: list[str] = []
    responses = iter(
        [
            {
                "value": [
                    {
                        "id": "att-1",
                        "name": "report.txt",
                        "contentType": "text/plain",
                        "size": 10,
                        "@odata.type": "#microsoft.graph.fileAttachment",
                    },
                    {
                        "id": "att-2",
                        "name": "shared.docx",
                        "contentType": (
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        ),
                        "size": 0,
                        "@odata.type": "#microsoft.graph.referenceAttachment",
                    },
                ]
            },
            {
                "id": "att-1",
                "name": "report.txt",
                "contentType": "text/plain",
                "size": 10,
                "@odata.type": "#microsoft.graph.fileAttachment",
            },
            b"hello",
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        payload = next(responses)
        if isinstance(payload, bytes):
            return _bytes_response(payload)
        return _response(payload)

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    attachments = client.download_attachments("msg-1")

    assert [item.name for item in attachments] == ["report.txt"]
    assert attachments[0].content == b"hello"
    assert (
        calls[0]
        == "https://graph.microsoft.com/v1.0/me/messages/msg-1/attachments?$top=100"
    )
    assert (
        calls[1]
        == "https://graph.microsoft.com/v1.0/me/messages/msg-1/attachments/att-1"
    )
    assert (
        calls[2]
        == "https://graph.microsoft.com/v1.0/me/messages/msg-1/attachments/att-1/$value"
    )


def test_download_attachments_uses_inline_content_bytes_when_available(tmp_path: Path) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        if len(calls) == 1:
            return _response(
                {
                    "value": [
                        {
                            "id": "att-1",
                            "name": "report.txt",
                            "contentType": "text/plain",
                            "size": 10,
                            "contentBytes": "aGVsbG8=",
                            "@odata.type": "#microsoft.graph.fileAttachment",
                        }
                    ]
                }
            )
        return _response(
            {
                "id": "att-1",
                "name": "report.txt",
                "contentType": "text/plain",
                "size": 10,
                "contentBytes": "aGVsbG8=",
                "@odata.type": "#microsoft.graph.fileAttachment",
            }
        )

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    attachments = client.download_attachments("msg-1")

    assert len(attachments) == 1
    assert attachments[0].content == b"hello"
    assert calls == [
        "https://graph.microsoft.com/v1.0/me/messages/msg-1/attachments?$top=100",
        "https://graph.microsoft.com/v1.0/me/messages/msg-1/attachments/att-1",
    ]


def test_list_attachments_returns_file_metadata_and_skips_inline_by_default(tmp_path: Path) -> None:
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(
                {
                    "value": [
                        _attachment_item_payload(
                            attachment_id="att-1",
                            name="report.docx",
                            content_type=(
                                "application/vnd.openxmlformats-officedocument."
                                "wordprocessingml.document"
                            ),
                            size=120,
                        ),
                        _attachment_item_payload(
                            attachment_id="att-2",
                            name="inline.pdf",
                            content_type="application/pdf",
                            size=80,
                            is_inline=True,
                        ),
                    ]
                }
            ),
        )
    )

    attachments = client.list_attachments("msg-1")

    assert [(item.id, item.name) for item in attachments] == [("att-1", "report.docx")]


def test_download_attachment_fetches_single_attachment_by_id(tmp_path: Path) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        if req.full_url.endswith("/$value"):
            return _bytes_response(b"report body")
        return _response(
            _attachment_item_payload(
                attachment_id="att-1",
                name="report.docx",
                content_type="application/pdf",
                size=11,
            )
        )

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    attachment = client.download_attachment("msg-1", "att-1")

    assert attachment.name == "report.docx"
    assert attachment.content == b"report body"
    assert calls == [
        "https://graph.microsoft.com/v1.0/me/messages/msg-1/attachments/att-1",
        "https://graph.microsoft.com/v1.0/me/messages/msg-1/attachments/att-1/$value",
    ]


def test_read_attachment_text_extracts_docx_content(tmp_path: Path) -> None:
    payload = _attachment_item_payload(
        attachment_id="att-1",
        name="brief.docx",
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        size=128,
        content=_docx_bytes(),
    )
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(payload),
        )
    )

    extracted = client.read_attachment_text("msg-1", "att-1")

    assert extracted.format == "docx"
    assert "Quarterly review" in extracted.text_content
    assert "Owner\tStatus" in extracted.text_content


def test_read_attachment_text_extracts_xlsx_content(tmp_path: Path) -> None:
    payload = _attachment_item_payload(
        attachment_id="att-1",
        name="brief.xlsx",
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        size=128,
        content=_xlsx_bytes(),
    )
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(payload),
        )
    )

    extracted = client.read_attachment_text("msg-1", "att-1")

    assert extracted.format == "xlsx"
    assert "[Sheet Summary]" in extracted.text_content
    assert "Owner\tStatus" in extracted.text_content
    assert "Alyssa\tReady" in extracted.text_content


def test_read_attachment_text_extracts_pptx_content(tmp_path: Path) -> None:
    payload = _attachment_item_payload(
        attachment_id="att-1",
        name="brief.pptx",
        content_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        size=128,
        content=_pptx_bytes(),
    )
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(payload),
        )
    )

    extracted = client.read_attachment_text("msg-1", "att-1")

    assert extracted.format == "pptx"
    assert "[Slide 1]" in extracted.text_content
    assert "Renewal status" in extracted.text_content
    assert "Need legal sign-off" in extracted.text_content


def test_read_attachment_text_extracts_pdf_content(tmp_path: Path) -> None:
    payload = _attachment_item_payload(
        attachment_id="att-1",
        name="brief.pdf",
        content_type="application/pdf",
        size=128,
        content=_pdf_bytes("Renewal Summary"),
    )
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(payload),
        )
    )

    extracted = client.read_attachment_text("msg-1", "att-1")

    assert extracted.format == "pdf"
    assert "[Page 1]" in extracted.text_content
    assert "Renewal Summary" in extracted.text_content


def test_read_attachment_text_marks_truncation(tmp_path: Path) -> None:
    payload = _attachment_item_payload(
        attachment_id="att-1",
        name="brief.docx",
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        size=128,
        content=_docx_bytes(),
    )
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(payload),
        )
    )

    extracted = client.read_attachment_text("msg-1", "att-1", max_chars=12)

    assert extracted.is_truncated is True
    assert extracted.warnings == ("Content truncated to 12 characters.",)


def test_read_attachment_text_rejects_oversized_content(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(attachment_text, "MAX_EXTRACTABLE_BYTES", 4)
    payload = _attachment_item_payload(
        attachment_id="att-1",
        name="report.docx",
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        size=9,
        content=b"too-large",
    )
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(payload),
        )
    )

    with pytest.raises(ValueError, match="attachment exceeds"):
        client.read_attachment_text("msg-1", "att-1")


def test_read_attachment_text_rejects_unsupported_formats(tmp_path: Path) -> None:
    payload = _attachment_item_payload(
        attachment_id="att-1",
        name="brief.txt",
        content_type="text/plain",
        size=8,
        content=b"hello",
    )
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(payload),
        )
    )

    try:
        client.read_attachment_text("msg-1", "att-1")
    except ValueError as exc:
        assert "not supported" in str(exc)
    else:
        raise AssertionError("expected unsupported attachment format to raise ValueError")


def test_search_emails_builds_filter_query(tmp_path: Path) -> None:
    captured: dict[str, Any] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        captured["headers"] = dict(req.headers)
        return _response({"value": []})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    client.search_emails("board", mailbox_filter="focused")

    assert "$search=board" in captured["url"]
    assert "$search=%22board%22" not in captured["url"]
    assert captured["headers"]["Consistencylevel"] == "eventual"


def test_search_emails_strips_surrounding_quotes_before_building_search(tmp_path: Path) -> None:
    captured: dict[str, Any] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        return _response({"value": []})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    client.search_emails('"board review"')

    assert "$search=%22board+review%22" in captured["url"]


def test_search_emails_tries_plain_search_first_for_quoted_colon_subject(
    tmp_path: Path,
) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        if len(calls) == 1:
            raise HTTPError(
                url=req.full_url,
                code=400,
                msg="Bad Request",
                hdrs=None,
                fp=_response(
                    {
                        "error": {
                            "code": "BadRequest",
                            "message": "An identifier was expected at position 0.",
                        }
                    }
                ),
            )
        return _response({"value": [_message_item("msg-1")]})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    messages = client.search_emails('"RE: EOS AWS EDP Renewal"')

    assert len(messages) == 1
    assert "$search=RE:+EOS+AWS+EDP+Renewal" in calls[0]


def test_search_emails_tries_plain_search_first_for_quoted_subject_with_colon(
    tmp_path: Path,
) -> None:
    captured: dict[str, Any] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        return _response({"value": []})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    client.search_emails('"Project: Alpha"')

    query = parse_qs(urlsplit(captured["url"]).query)
    assert query["$search"] == ["Project: Alpha"]


def test_search_emails_preserves_phrase_for_quoted_time_query(tmp_path: Path) -> None:
    captured: dict[str, Any] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        return _response({"value": []})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    client.search_emails('"10:30 planning"')

    query = parse_qs(urlsplit(captured["url"]).query)
    assert query["$search"] == ['"10:30 planning"']


def test_search_emails_preserves_phrase_for_quoted_url_query(tmp_path: Path) -> None:
    captured: dict[str, Any] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        return _response({"value": []})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    client.search_emails('"https://example.com/plan"')

    query = parse_qs(urlsplit(captured["url"]).query)
    assert query["$search"] == ['"https://example.com/plan"']


def test_search_emails_preserves_advanced_query_before_fallback(tmp_path: Path) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        if len(calls) == 1:
            raise HTTPError(
                url=req.full_url,
                code=400,
                msg="Bad Request",
                hdrs=None,
                fp=_response(
                    {
                        "error": {
                            "code": "BadRequest",
                            "message": "Search query syntax was invalid.",
                        }
                    }
                ),
            )
        return _response({"value": [_message_item("msg-1")]})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    messages = client.search_emails("from:alex.sender@example.com roadmap")

    assert len(messages) == 1
    assert "$search=from:alex.sender%40example.com+roadmap" in calls[0]
    assert "$search=%22from:alex.sender%40example.com+roadmap%22" in calls[1]


def test_search_emails_fallback_escapes_odata_quotes(tmp_path: Path) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        if len(calls) == 1:
            raise HTTPError(
                url=req.full_url,
                code=400,
                msg="Bad Request",
                hdrs=None,
                fp=_response(
                    {
                        "error": {
                            "code": "Request_UnsupportedQuery",
                            "message": "The property does not support filtering.",
                        }
                    }
                ),
            )
        return _response({"value": []})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    client.search_emails("o'brien")

    assert "contains(subject,'o''brien')" in calls[1]


def test_search_emails_annotates_subject_fallback(tmp_path: Path) -> None:
    from ms365_toolkit.usage import (
        clear_usage_annotations,
        current_usage_annotations,
        start_usage_annotations,
    )

    def transport(req: Any, timeout: float) -> Any:
        if req.full_url.count("%24search") or "$search" in req.full_url:
            raise HTTPError(
                url=req.full_url,
                code=400,
                msg="Bad Request",
                hdrs=None,
                fp=_response(
                    {
                        "error": {
                            "code": "Request_UnsupportedQuery",
                            "message": "The property does not support filtering.",
                        }
                    }
                ),
            )
        return _response({"value": []})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    start_usage_annotations()
    try:
        client.search_emails("quarterly report")
        annotations = current_usage_annotations() or {}
    finally:
        clear_usage_annotations()

    assert annotations.get("search_used_subject_fallback") is True
    assert annotations.get("search_rejected_candidates", 0) >= 1


def test_list_inbox_summary_only_uses_select_and_omits_body_content(tmp_path: Path) -> None:
    captured: dict[str, str] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        return _response({"value": [_message_item("msg-1", include_body=False)]})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    messages = client.list_inbox(top=5, skip=2, summary_only=True)

    query = parse_qs(urlsplit(captured["url"]).query)
    assert query["$top"] == ["5"]
    assert query["$skip"] == ["2"]
    assert query["$select"] == [
        (
            "id,subject,from,bodyPreview,receivedDateTime,isRead,importance,hasAttachments"
        )
    ]
    assert messages[0].body_content == ""


def test_list_inbox_page_returns_next_link(tmp_path: Path) -> None:
    next_link = "https://graph.microsoft.com/v1.0/me/messages?$skiptoken=abc"

    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(
                {"@odata.nextLink": next_link, "value": [_message_item("msg-1")]}
            ),
        )
    )

    page = client.list_inbox_page(top=5)

    assert page.next_link == next_link
    assert page.items[0].id == "msg-1"


def test_search_emails_summary_only_uses_requested_top_and_select(tmp_path: Path) -> None:
    captured: dict[str, str] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        return _response({"value": [_message_item("msg-1", include_body=False)]})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    client.search_emails("board", top=7, summary_only=True)

    query = parse_qs(urlsplit(captured["url"]).query)
    assert query["$search"] == ["board"]
    assert query["$top"] == ["7"]
    assert query["$select"] == [
        "id,subject,from,bodyPreview,receivedDateTime,isRead,importance,hasAttachments"
    ]


def test_search_emails_page_uses_next_link_with_consistency_header(tmp_path: Path) -> None:
    captured: dict[str, str] = {}
    next_link = "https://graph.microsoft.com/v1.0/me/messages?$skiptoken=search"

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        captured["consistency"] = req.headers["Consistencylevel"]
        return _response({"value": [_message_item("msg-2")]})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    page = client.search_emails_page("", next_link=next_link)

    assert captured["url"] == next_link
    assert captured["consistency"] == "eventual"
    assert page.items[0].id == "msg-2"


def test_read_conversation_thread_filters_and_sorts_client_side(tmp_path: Path) -> None:
    captured: dict[str, str] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["url"] = req.full_url
        return _response(
            {
                "value": [
                    _message_item("msg-2", received_at="2026-03-12T16:00:00Z"),
                    _message_item("msg-1", received_at="2026-03-12T15:00:00Z"),
                ]
            }
        )

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    messages = client.read_conversation_thread("conv-1", top=4)

    query = parse_qs(urlsplit(captured["url"]).query)
    assert query["$filter"] == ["conversationId eq 'conv-1'"]
    assert "$orderby" not in query
    assert query["$top"] == ["4"]
    # Thread reads request uniqueBody to strip the quoted reply chain.
    assert "uniqueBody" in query["$select"][0]
    assert [message.id for message in messages] == ["msg-1", "msg-2"]


def test_thread_read_prefers_unique_body_over_full_body(tmp_path: Path) -> None:
    def transport(req: Any, timeout: float) -> Any:
        item = _message_item("msg-1")
        item["body"] = {
            "contentType": "html",
            "content": "<p>New reply</p><blockquote>...500 lines of quoted history...</blockquote>",
        }
        item["uniqueBody"] = {"contentType": "html", "content": "<p>New reply</p>"}
        return _response({"value": [item]})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    messages = client.read_conversation_thread("conv-1", top=4)

    assert "New reply" in messages[0].body_content
    assert "quoted history" not in messages[0].body_content


def test_thread_read_falls_back_to_body_when_unique_body_empty(tmp_path: Path) -> None:
    def transport(req: Any, timeout: float) -> Any:
        item = _message_item("msg-1")
        item["body"] = {"contentType": "html", "content": "<p>Only body</p>"}
        item["uniqueBody"] = {"contentType": "html", "content": ""}
        return _response({"value": [item]})

    client = EmailClient(GraphClient(config=_config(tmp_path), token="token", transport=transport))

    messages = client.read_conversation_thread("conv-1", top=4)

    assert "Only body" in messages[0].body_content


def test_list_folders_returns_folder_summaries(tmp_path: Path) -> None:
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(
                {"value": [{"id": "folder-1", "displayName": "Archive"}]}
            ),
        )
    )

    assert client.list_folders() == [{"id": "folder-1", "display_name": "Archive"}]


def test_delta_sync_returns_messages_removed_ids_and_links(tmp_path: Path) -> None:
    client = EmailClient(
        GraphClient(
            config=_config(tmp_path),
            token="token",
            transport=lambda req, timeout: _response(
                {
                    "value": [
                        _message_item("msg-1"),
                        {"id": "msg-2", "@removed": {"reason": "deleted"}},
                    ],
                    "@odata.deltaLink": "https://delta-link",
                }
            ),
        )
    )

    result = client.delta_sync(top=25)

    assert [message.id for message in result.messages] == ["msg-1"]
    assert result.removed_ids == ["msg-2"]
    assert result.delta_link == "https://delta-link"


def test_create_email_draft_posts_message_and_returns_hashed_draft(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(
            {
                "url": req.full_url,
                "body": req.data.decode("utf-8") if req.data else "",
                "method": req.get_method(),
            }
        )
        return _response(_draft_item("draft-1"))

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    draft = client.create_email_draft(
        to=("to@example.com",),
        cc=("cc@example.com",),
        subject="Hello",
        body="<p>Hello</p>",
        importance="high",
    )

    assert draft.draft_id == "draft-1"
    assert draft.content_hash
    assert calls == [
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages",
            "body": (
                '{"subject": "Hello", "importance": "high", "body": {"contentType": "html", '
                '"content": "<p>Hello</p>"}, "toRecipients": [{"emailAddress": {"address": '
                '"to@example.com"}}], "ccRecipients": [{"emailAddress": {"address": '
                '"cc@example.com"}}]}'
            ),
            "method": "POST",
        }
    ]


def test_create_email_draft_renders_markdown_body_to_html(tmp_path: Path) -> None:
    captured: dict[str, Any] = {}

    def transport(req: Any, timeout: float) -> Any:
        captured["body"] = req.data.decode("utf-8") if req.data else ""
        return _response(_draft_item("draft-1"))

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    client.create_email_draft(
        to=("to@example.com",),
        cc=(),
        subject="Plan",
        body="Hi team,\n\nHighlights:\n- Ship **pilot** Aug 1\n- Owner is shiv_a",
        importance="normal",
    )

    payload = json.loads(captured["body"])
    content = payload["body"]["content"]
    assert payload["body"]["contentType"] == "html"
    # Blank line -> separate paragraph; single newline within a block is a break.
    # Paragraphs and lists carry inline margins and font so spacing AND the Calibri
    # font survive a quoted section's `p { margin:0 }` / Times New Roman fallback.
    assert content.startswith(_WRAP)
    assert f"{_P}Hi team,</p>" in content
    assert f'<ul style="{_LIST_STYLE}"><li' in content
    assert "Ship <strong>pilot</strong> Aug 1</li>" in content
    # Underscores in identifiers must not become italics.
    assert "shiv_a" in content
    assert "<em>" not in content


def test_response_body_html_renders_common_markdown() -> None:
    from ms365_toolkit.client.email import _response_body_html

    rendered = _response_body_html(
        "## Heading\n\nSee [doc](https://x.example.com/a) and `code`.\n\n1. First\n2. Second"
    )
    assert f'<h2 style="{_HEADING_STYLE}">Heading</h2>' in rendered
    assert '<a href="https://x.example.com/a">doc</a>' in rendered
    assert "<code>code</code>" in rendered
    assert f'<ol style="{_LIST_STYLE}">' in rendered
    assert f'<li style="{_LIST_ITEM_STYLE}">First</li>' in rendered
    assert f'<li style="{_LIST_ITEM_STYLE}">Second</li>' in rendered


def test_response_body_html_passes_through_existing_html() -> None:
    from ms365_toolkit.client.email import _response_body_html

    html_body = "<p>Already <strong>formatted</strong></p>"
    assert _response_body_html(html_body) == html_body


def test_response_body_html_preserves_plain_text_line_breaks() -> None:
    from ms365_toolkit.client.email import _response_body_html

    rendered = _response_body_html("Line one\nLine two\n\nNew paragraph")
    assert rendered == (
        f"{_WRAP}{_P}Line one<br>Line two</p>{_P}New paragraph</p></div>"
    )


def test_response_body_html_escapes_and_does_not_mangle_underscores() -> None:
    from ms365_toolkit.client.email import _response_body_html

    rendered = _response_body_html("Email john_doe@example.com re: a<b & c")
    assert "john_doe@example.com" in rendered
    assert "&lt;" in rendered and "&amp;" in rendered
    assert "<em>" not in rendered


def test_create_reply_draft_uses_reply_to_recipients_before_mutation(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []
    responses = iter(
        [
            _message_item("msg-1", reply_to=("reply@example.com",)),
            _draft_item("draft-1", to=("reply@example.com",)),
            _draft_item(
                "draft-1",
                to=("reply@example.com",),
                body="<blockquote>Original</blockquote>",
            ),
            {},
            _draft_item(
                "draft-1",
                to=("reply@example.com",),
                body="<p>Reply</p><blockquote>Original</blockquote>",
                in_reply_to="<source@example.com>",
                references=("<prior@example.com>", "<source@example.com>"),
            ),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append(
            {
                "url": req.full_url,
                "body": req.data.decode("utf-8") if req.data else "",
                "method": req.get_method(),
            }
        )
        return _response(next(responses))

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    draft = client.create_reply_draft("msg-1", body="<p>Reply</p>")

    assert draft.to == ("reply@example.com",)
    assert draft.body == "<p>Reply</p><blockquote>Original</blockquote>"
    assert draft.conversation_id == "conv-1"
    assert draft.is_threaded_reply is True
    assert draft.quote_mode == "preserve"
    assert draft.preserve_thread is True
    assert draft.thread_preservation_status == "preserved"
    assert draft.source_internet_message_id == "<source@example.com>"
    assert draft.draft_in_reply_to_matches is True
    assert draft.draft_references_source is True
    assert calls == [
        {
            "url": _reply_source_url("msg-1"),
            "body": "",
            "method": "GET",
        },
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/msg-1/createReply",
            "body": "",
            "method": "POST",
        },
        {
            "url": _reply_draft_url("draft-1"),
            "body": "",
            "method": "GET",
        },
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1",
            "body": (
                '{"body": {"contentType": "html", '
                '"content": "<p>Reply</p><blockquote>Original</blockquote>"}}'
            ),
            "method": "PATCH",
        },
        {
            "url": _reply_draft_url("draft-1"),
            "body": "",
            "method": "GET",
        },
    ]


def test_create_reply_draft_strips_message_id_before_graph_calls(tmp_path: Path) -> None:
    calls: list[str] = []
    responses = iter(
        [
            _message_item("msg-1", reply_to=("reply@example.com",)),
            _draft_item("draft-1", to=("reply@example.com",)),
            _draft_item("draft-1", to=("reply@example.com",)),
            {},
            _draft_item("draft-1", to=("reply@example.com",), body="<p>Reply</p>"),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        return _response(next(responses))

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    client.create_reply_draft(" msg-1 ", body="<p>Reply</p>")

    assert calls == [
            _reply_source_url("msg-1"),
            "https://graph.microsoft.com/v1.0/me/messages/msg-1/createReply",
            _reply_draft_url("draft-1"),
            "https://graph.microsoft.com/v1.0/me/messages/draft-1",
            _reply_draft_url("draft-1"),
    ]


def test_create_reply_all_draft_uses_create_reply_all_endpoint(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []
    responses = iter(
        [
            _message_item(
                "msg-1",
                to=("owner@example.com", "teammate@example.com"),
                cc=("cc@example.com",),
            ),
            _draft_item("draft-1", to=("sender@example.com", "teammate@example.com")),
            _draft_item(
                "draft-1",
                to=("sender@example.com", "teammate@example.com"),
                cc=("cc@example.com",),
                body="<div>From: sender</div>",
            ),
            {},
            _draft_item(
                "draft-1",
                to=("sender@example.com", "teammate@example.com"),
                cc=("cc@example.com",),
                body="<p>Reply all</p><div>From: sender</div>",
                in_reply_to="<source@example.com>",
                references=("<source@example.com>",),
            ),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append(
            {
                "url": req.full_url,
                "body": req.data.decode("utf-8") if req.data else "",
                "method": req.get_method(),
            }
        )
        return _response(next(responses))

    config = _config(tmp_path, user_principal_name="owner@example.com")
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    draft = client.create_reply_all_draft("msg-1", body="<p>Reply all</p>")

    assert draft.to == ("sender@example.com", "teammate@example.com")
    assert draft.body == "<p>Reply all</p><div>From: sender</div>"
    assert draft.conversation_id == "conv-1"
    assert draft.is_threaded_reply is True
    assert draft.quote_mode == "preserve"
    assert draft.preserve_thread is True
    assert draft.thread_preservation_status == "preserved"
    assert calls == [
        {
            "url": _reply_source_url("msg-1"),
            "body": "",
            "method": "GET",
        },
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/msg-1/createReplyAll",
            "body": "",
            "method": "POST",
        },
        {
            "url": _reply_draft_url("draft-1"),
            "body": "",
            "method": "GET",
        },
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1",
            "body": (
                '{"body": {"contentType": "html", '
                '"content": "<p>Reply all</p><div>From: sender</div>"}}'
            ),
            "method": "PATCH",
        },
        {
            "url": _reply_draft_url("draft-1"),
            "body": "",
            "method": "GET",
        },
    ]


def test_reply_all_is_threaded_via_conversation_without_smtp_headers(tmp_path: Path) -> None:
    # Real Graph behavior: createReplyAll links the draft to the source
    # conversation but does NOT populate In-Reply-To/References on the draft
    # (Exchange materializes those at send time). The reply must still be reported
    # as genuinely threaded, based on the matching conversationId.
    responses = iter(
        [
            _message_item("msg-1", to=("owner@example.com",), cc=("teammate@example.com",)),
            _draft_item("draft-1", to=("sender@example.com",), cc=("teammate@example.com",)),
            _draft_item(
                "draft-1",
                to=("sender@example.com",),
                cc=("teammate@example.com",),
                body="<blockquote>Original</blockquote>",
            ),
            {},
            # Final readback: quoted body present, conversation matches, but NO
            # In-Reply-To / References headers on the draft (the real case).
            _draft_item(
                "draft-1",
                to=("sender@example.com",),
                cc=("teammate@example.com",),
                body='<p style="margin:0 0 1em 0;">Reply all</p><blockquote>Original</blockquote>',
                conversation_id="conv-1",
            ),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        return _response(next(responses))

    config = _config(tmp_path, user_principal_name="owner@example.com")
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    draft = client.create_reply_all_draft("msg-1", body="Reply all")

    # Threading is genuine and verified via the conversation linkage...
    assert draft.thread_preservation_status == "preserved"
    assert draft.is_threaded_reply is True
    assert draft.preserve_thread is True
    assert draft.source_conversation_id == "conv-1"
    assert draft.conversation_id == "conv-1"
    # ...even though the SMTP headers are (accurately) absent on the draft.
    assert draft.draft_in_reply_to == ""
    assert draft.draft_references == ()


def test_reply_all_preserves_quote_and_readback_confirms_structure(tmp_path: Path) -> None:
    # Regression: quoted original preserved verbatim; our body rendered with
    # spacing-preserving inline styles; draft readback reflects that structure.
    patch_bodies: list[str] = []
    styled = (
        f"{_WRAP}{_P}Hi all,</p>{_P}Two updates:</p>"
        f'<ul style="{_LIST_STYLE}">'
        f'<li style="{_LIST_ITEM_STYLE}">Pilot shipped</li>'
        f'<li style="{_LIST_ITEM_STYLE}">Docs next</li></ul>'
        f"{_P}Thanks,<br>Shiv</p></div>"
    )
    quoted = '<blockquote id="original">From: sender<br>Original body</blockquote>'
    responses = iter(
        [
            _message_item("msg-1", to=("owner@example.com",), cc=("teammate@example.com",)),
            _draft_item("draft-1", to=("sender@example.com",), cc=("teammate@example.com",)),
            _draft_item(
                "draft-1",
                to=("sender@example.com",),
                cc=("teammate@example.com",),
                body=quoted,
            ),
            {},
            _draft_item(
                "draft-1",
                to=("sender@example.com",),
                cc=("teammate@example.com",),
                body=f"{styled}{quoted}",
                conversation_id="conv-1",
            ),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        if req.get_method() == "PATCH":
            patch_bodies.append(req.data.decode("utf-8"))
        return _response(next(responses))

    config = _config(tmp_path, user_principal_name="owner@example.com")
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    draft = client.create_reply_all_draft(
        "msg-1",
        body="Hi all,\n\nTwo updates:\n- Pilot shipped\n- Docs next\n\nThanks,\nShiv",
    )

    # The PATCH sends our styled body immediately followed by the quoted original,
    # with the quoted block byte-for-byte unchanged.
    assert len(patch_bodies) == 1
    sent = json.loads(patch_bodies[0])["body"]["content"]
    assert sent == f"{styled}{quoted}"
    assert quoted in sent  # quoted original unchanged

    # Draft readback confirms the rendered HTML structure round-trips.
    assert draft.body == f"{styled}{quoted}"
    assert draft.body.startswith(_WRAP)
    assert draft.body.count(_P) == 3
    assert f'<ul style="{_LIST_STYLE}">' in draft.body
    assert "font-family:Aptos,Calibri," in draft.body
    assert draft.body.endswith(quoted)


def test_create_reply_all_draft_replace_quote_mode_requires_explicit_non_preserved_thread(
    tmp_path: Path,
) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        return _response({})

    config = _config(tmp_path, user_principal_name="owner@example.com")
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    try:
        client.create_reply_all_draft(
            "msg-1",
            body="<p>Reply all</p>",
            quote_mode="replace",
        )
    except ValueError as exc:
        assert "preserve_thread=false" in str(exc)
    else:
        raise AssertionError("expected replace quote mode to require preserve_thread=false")
    assert calls == []


def test_create_reply_all_draft_replace_quote_mode_removes_generated_body_when_explicit(
    tmp_path: Path,
) -> None:
    patch_bodies: list[str] = []
    responses = iter(
        [
            _message_item(
                "msg-1",
                to=("owner@example.com", "teammate@example.com"),
            ),
            _draft_item("draft-1", to=("sender@example.com", "teammate@example.com")),
            _draft_item(
                "draft-1",
                to=("sender@example.com", "teammate@example.com"),
                subject="RE: Hello",
                body="<div>From: sender</div>",
            ),
            {},
            _draft_item(
                "draft-1",
                to=("sender@example.com", "teammate@example.com"),
                subject="RE: Hello",
                body="<p>Reply all</p>",
            ),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        if req.get_method() == "PATCH":
            patch_bodies.append(req.data.decode("utf-8"))
        return _response(next(responses))

    config = _config(tmp_path, user_principal_name="owner@example.com")
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    draft = client.create_reply_all_draft(
        "msg-1",
        body="<p>Reply all</p>",
        quote_mode="replace",
        preserve_thread=False,
    )

    assert draft.body == "<p>Reply all</p>"
    assert draft.quote_mode == "replace"
    assert draft.is_threaded_reply is False
    assert draft.preserve_thread is False
    assert draft.thread_preservation_status == "not_preserved"
    assert draft.thread_warnings == (
        "subject starts with RE: but thread is not preserved; this draft may look like a reply "
        "without sending in the original thread",
    )
    assert patch_bodies == [
        '{"body": {"contentType": "html", "content": "<p>Reply all</p>"}}'
    ]


def test_create_reply_draft_plain_text_is_escaped_and_paragraphized(tmp_path: Path) -> None:
    patch_bodies: list[str] = []
    responses = iter(
        [
            _message_item("msg-1", reply_to=("reply@example.com",)),
            _draft_item("draft-1", to=("reply@example.com",)),
            _draft_item(
                "draft-1",
                to=("reply@example.com",),
                body="<blockquote>Original</blockquote>",
            ),
            {},
            _draft_item(
                "draft-1",
                to=("reply@example.com",),
                body=(
                    "<p>Hello &lt;team&gt;</p><p>Line 2</p>"
                    "<blockquote>Original</blockquote>"
                ),
            ),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        if req.get_method() == "PATCH":
            patch_bodies.append(req.data.decode("utf-8"))
        return _response(next(responses))

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    client.create_reply_draft("msg-1", body="Hello <team>\n\nLine 2")

    # Our paragraphs carry inline spacing + font inside a font-scoped div; the
    # quoted original (<blockquote>) is concatenated verbatim, formatting unchanged.
    assert len(patch_bodies) == 1
    content = json.loads(patch_bodies[0])["body"]["content"]
    assert content == (
        f"{_WRAP}{_P}Hello &lt;team&gt;</p>{_P}Line 2</p></div>"
        "<blockquote>Original</blockquote>"
    )


def test_create_reply_all_draft_rejects_non_threaded_draft(tmp_path: Path) -> None:
    responses = iter(
        [
            _message_item(
                "msg-1",
                to=("owner@example.com", "teammate@example.com"),
            ),
            _draft_item("draft-1", to=("sender@example.com", "teammate@example.com")),
            {},
            _draft_item(
                "draft-1",
                to=("sender@example.com", "teammate@example.com"),
                body="<p>Reply all</p>",
                conversation_id="conv-2",
            ),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        return _response(next(responses))

    config = _config(tmp_path, user_principal_name="owner@example.com")
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    try:
        client.create_reply_all_draft("msg-1", body="<p>Reply all</p>")
    except GraphAPIError as exc:
        assert exc.error_code == "InvalidDraft"
        assert "not linked to the source conversation" in exc.message
    else:
        raise AssertionError("expected create_reply_all_draft to reject non-threaded draft")


def test_create_reply_all_draft_exempts_only_original_sender(tmp_path: Path) -> None:
    # The original external sender is exempt from the domain allowlist (you can
    # always reply to whoever emailed you), but the remaining To/Cc recipients
    # must be allowlisted. Here the sender is external and the only other
    # recipient is internal, so the reply-all is allowed and the registry records
    # ONLY the sender as exempt.
    calls: list[str] = []
    responses = iter(
        [
            _message_item(
                "msg-1",
                sender="partner@external.org",
                to=("owner@example.com",),
                cc=("colleague@example.com",),
            ),
            _draft_item("draft-1", to=("partner@external.org",), cc=("colleague@example.com",)),
            _draft_item(
                "draft-1",
                to=("partner@external.org",),
                cc=("colleague@example.com",),
                body="<blockquote>Original</blockquote>",
            ),
            {},
            _draft_item(
                "draft-1",
                to=("partner@external.org",),
                cc=("colleague@example.com",),
                body="<p>Reply all</p><blockquote>Original</blockquote>",
            ),
        ]
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        return _response(next(responses))

    config = _config(tmp_path, user_principal_name="owner@example.com")
    registry = _reply_registry(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
        reply_draft_registry=registry,
    )

    client.create_reply_all_draft("msg-1", body="<p>Reply all</p>")

    # Only the original sender is exempt; an unrelated external address is not.
    assert registry.matching_exempt_recipients(
        draft_id="draft-1",
        conversation_id="conv-1",
        recipients=("partner@external.org", "added@outside.com"),
    ) == ("partner@external.org",)


def test_create_reply_all_draft_checks_cc_recipients_against_allowlist(tmp_path: Path) -> None:
    # A Cc address on the inbound message (attacker-controllable) that is not on
    # the domain allowlist must be denied — it is no longer blanket-exempt.
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        return _response(
            _message_item(
                "msg-1",
                sender="sender@example.com",
                to=("owner@example.com",),
                cc=("exfil@attacker.tld",),
            )
        )

    config = _config(tmp_path, user_principal_name="owner@example.com")
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
        reply_draft_registry=_reply_registry(tmp_path),
    )

    with pytest.raises(SafetyDeniedError):
        client.create_reply_all_draft("msg-1", body="<p>Reply all</p>")

    # Denied before any draft is created on the server.
    assert calls == [_reply_source_url("msg-1")]


def test_create_reply_all_draft_rejects_message_without_recipients(tmp_path: Path) -> None:
    def transport(req: Any, timeout: float) -> Any:
        return _response(
            _message_item(
                "msg-1",
                sender="",
                to=(),
                cc=(),
            )
        )

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    try:
        client.create_reply_all_draft("msg-1", body="<p>Reply all</p>")
    except GraphAPIError as exc:
        assert exc.error_code == "InvalidMessage"
    else:
        raise AssertionError("expected create_reply_all_draft to reject missing recipients")


def test_create_reply_all_draft_rejects_shared_mailbox_mode(tmp_path: Path) -> None:
    config = _config(tmp_path, endpoint="users", user_principal_name="owner@example.com")
    client = EmailClient(
        GraphClient(config=config, token="token", transport=lambda req, timeout: _response({})),
        safety_gate=_gate(tmp_path, config),
    )

    try:
        client.create_reply_all_draft("msg-1", body="<p>Reply all</p>")
    except SafetyDeniedError as exc:
        assert exc.reason == "unsupported_endpoint"
    else:
        raise AssertionError("expected create_reply_all_draft to reject shared mailbox mode")


def test_send_email_draft_posts_send_when_hash_matches(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []
    draft_item = _draft_item("draft-1")

    def transport(req: Any, timeout: float) -> Any:
        calls.append({"url": req.full_url, "method": req.get_method()})
        if req.full_url.endswith("/send"):
            return _response({})
        return _response(draft_item)

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )
    draft = client._draft_from_item(draft_item)

    client.send_email_draft("draft-1", content_hash=draft.content_hash)

    assert calls == [
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1?$expand=attachments",
            "method": "GET",
        },
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1?$expand=attachments",
            "method": "GET",
        },
        {"url": "https://graph.microsoft.com/v1.0/me/messages/draft-1/send", "method": "POST"},
    ]


def test_send_email_draft_aborts_when_draft_mutated_after_approval(tmp_path: Path) -> None:
    # A concurrent writer changes the draft between approval and /send. The
    # re-hash before send must detect it and abort without transmitting.
    calls: list[dict[str, Any]] = []
    approved_item = _draft_item("draft-1", to=("bob@example.com",))
    mutated_item = _draft_item("draft-1", to=("attacker@example.com",))
    gets = {"count": 0}

    def transport(req: Any, timeout: float) -> Any:
        calls.append({"url": req.full_url, "method": req.get_method()})
        if req.full_url.endswith("/send"):
            return _response({})
        gets["count"] += 1
        # First GET (approval snapshot) returns the benign draft; the second GET
        # (pre-send re-hash) returns the mutated draft.
        return _response(approved_item if gets["count"] == 1 else mutated_item)

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )
    approved_hash = client._draft_from_item(approved_item).content_hash

    with pytest.raises(SafetyDeniedError):
        client.send_email_draft("draft-1", content_hash=approved_hash)

    assert not any(call["url"].endswith("/send") for call in calls)


def test_send_email_draft_aborts_when_draft_deleted_before_send(tmp_path: Path) -> None:
    # Draft vanishes during the dialog window (deleted / already sent elsewhere).
    # The pre-send re-fetch must fail closed with a denial, not a raw Graph error.
    approved_item = _draft_item("draft-1", to=("bob@example.com",))
    gets = {"count": 0}

    def transport(req: Any, timeout: float) -> Any:
        if req.full_url.endswith("/send"):
            return _response({})
        gets["count"] += 1
        if gets["count"] >= 2:
            raise HTTPError(
                url=req.full_url,
                code=404,
                msg="Not Found",
                hdrs=None,
                fp=_response({"error": {"code": "ErrorItemNotFound", "message": "gone"}}),
            )
        return _response(approved_item)

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )
    approved_hash = client._draft_from_item(approved_item).content_hash

    with pytest.raises(SafetyDeniedError):
        client.send_email_draft("draft-1", content_hash=approved_hash)


def test_send_email_draft_allows_registered_thread_external_recipient(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []
    draft_item = _draft_item(
        "draft-1",
        to=("sender@outside.com", "teammate@example.com"),
    )
    registry = _reply_registry(tmp_path)
    registry.record(
        draft_id="draft-1",
        conversation_id="conv-1",
        recipients=("sender@outside.com",),
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append({"url": req.full_url, "method": req.get_method()})
        if req.full_url.endswith("/send"):
            return _response({})
        return _response(draft_item)

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
        reply_draft_registry=registry,
    )
    draft = client._draft_from_item(draft_item)

    client.send_email_draft("draft-1", content_hash=draft.content_hash)

    assert calls == [
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1?$expand=attachments",
            "method": "GET",
        },
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1?$expand=attachments",
            "method": "GET",
        },
        {"url": "https://graph.microsoft.com/v1.0/me/messages/draft-1/send", "method": "POST"},
    ]


def test_send_email_draft_denies_added_external_recipient(tmp_path: Path) -> None:
    draft_item = _draft_item(
        "draft-1",
        to=("sender@outside.com", "added@outside.com"),
    )
    registry = _reply_registry(tmp_path)
    registry.record(
        draft_id="draft-1",
        conversation_id="conv-1",
        recipients=("sender@outside.com",),
    )

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(
            config=config,
            token="token",
            transport=lambda req, timeout: _response(draft_item),
        ),
        safety_gate=_gate(tmp_path, config),
        reply_draft_registry=registry,
    )
    draft = client._draft_from_item(draft_item)

    try:
        client.send_email_draft("draft-1", content_hash=draft.content_hash)
    except SafetyDeniedError as exc:
        assert exc.reason == "allowlist_denied"
    else:
        raise AssertionError("expected send_email_draft to deny added outside recipient")


def test_send_email_draft_allows_added_allowlisted_recipient(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []
    draft_item = _draft_item(
        "draft-1",
        to=("sender@outside.com", "added@example.com"),
    )
    registry = _reply_registry(tmp_path)
    registry.record(
        draft_id="draft-1",
        conversation_id="conv-1",
        recipients=("sender@outside.com",),
    )

    def transport(req: Any, timeout: float) -> Any:
        calls.append({"url": req.full_url, "method": req.get_method()})
        if req.full_url.endswith("/send"):
            return _response({})
        return _response(draft_item)

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
        reply_draft_registry=registry,
    )
    draft = client._draft_from_item(draft_item)

    client.send_email_draft("draft-1", content_hash=draft.content_hash)

    assert calls[-1] == {
        "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1/send",
        "method": "POST",
    }


def test_send_email_draft_denies_external_recipient_when_reply_registry_mismatches(
    tmp_path: Path,
) -> None:
    draft_item = _draft_item("draft-1", to=("sender@outside.com",))
    registry = _reply_registry(tmp_path)
    registry.record(
        draft_id="draft-1",
        conversation_id="different-conversation",
        recipients=("sender@outside.com",),
    )

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(
            config=config,
            token="token",
            transport=lambda req, timeout: _response(draft_item),
        ),
        safety_gate=_gate(tmp_path, config),
        reply_draft_registry=registry,
    )
    draft = client._draft_from_item(draft_item)

    try:
        client.send_email_draft("draft-1", content_hash=draft.content_hash)
    except SafetyDeniedError as exc:
        assert exc.reason == "allowlist_denied"
    else:
        raise AssertionError("expected send_email_draft to deny mismatched reply registry")


def test_send_email_draft_denies_hash_mismatch(tmp_path: Path) -> None:
    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(
            config=config,
            token="token",
            transport=lambda req, timeout: _response(_draft_item("draft-1")),
        ),
        safety_gate=_gate(tmp_path, config),
    )

    try:
        client.send_email_draft("draft-1", content_hash="stale-hash")
    except SafetyDeniedError as exc:
        assert exc.reason == "hash_mismatch"
    else:
        raise AssertionError("expected send_email_draft to deny mismatched hash")


def test_send_email_draft_strips_inputs_before_send(tmp_path: Path) -> None:
    calls: list[dict[str, str]] = []
    draft_item = _draft_item("draft-1")

    def transport(req: Any, timeout: float) -> Any:
        calls.append({"url": req.full_url, "method": req.get_method()})
        if req.full_url.endswith("/send"):
            return _response({})
        return _response(draft_item)

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )
    draft = client._draft_from_item(draft_item)

    client.send_email_draft(" draft-1 ", content_hash=f" {draft.content_hash} ")

    assert calls == [
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1?$expand=attachments",
            "method": "GET",
        },
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/draft-1?$expand=attachments",
            "method": "GET",
        },
        {"url": "https://graph.microsoft.com/v1.0/me/messages/draft-1/send", "method": "POST"},
    ]


def test_send_email_draft_denies_when_dialog_cancelled(tmp_path: Path) -> None:
    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(
            config=config,
            token="token",
            transport=lambda req, timeout: _response(_draft_item("draft-1")),
        ),
        safety_gate=_gate(
            tmp_path,
            config,
            dialog=lambda preview: SafetyResult(False, "dialog_cancelled"),
        ),
    )
    draft = client._draft_from_item(_draft_item("draft-1"))

    try:
        client.send_email_draft("draft-1", content_hash=draft.content_hash)
    except SafetyDeniedError as exc:
        assert exc.reason == "dialog_cancelled"
    else:
        raise AssertionError("expected send_email_draft to deny cancelled dialog")


def test_discard_draft_deletes_verified_draft(tmp_path: Path) -> None:
    calls: list[dict[str, str]] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append({"url": req.full_url, "method": req.get_method()})
        if req.get_method() == "GET":
            return _response(_draft_item("draft-1"))
        return _response({})

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    result = client.discard_draft(" draft-1 ")

    assert result.action == "discard_draft"
    assert result.status == "discarded"
    assert result.message_id == "draft-1"
    assert calls == [
        {"url": "https://graph.microsoft.com/v1.0/me/messages/draft-1", "method": "GET"},
        {"url": "https://graph.microsoft.com/v1.0/me/messages/draft-1", "method": "DELETE"},
    ]


def test_discard_draft_rejects_non_draft_message(tmp_path: Path) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.get_method())
        return _response(_draft_item("msg-1", is_draft=False))

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    try:
        client.discard_draft("msg-1")
    except GraphAPIError as exc:
        assert exc.error_code == "InvalidDraft"
    else:
        raise AssertionError("expected discard_draft to reject non-draft message")
    assert calls == ["GET"]


def test_set_message_flag_patches_followup_flag(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(
            {
                "url": req.full_url,
                "body": req.data.decode("utf-8") if req.data else "",
                "method": req.get_method(),
            }
        )
        return _response(
            {
                **_message_item("msg-1"),
                "flag": {"flagStatus": "notFlagged"},
            }
        )

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    result = client.set_message_flag(" msg-1 ", flagged=False)

    assert result.status == "unflagged"
    assert result.flag_status == "notFlagged"
    assert calls == [
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/msg-1",
            "body": '{"flag": {"flagStatus": "notFlagged"}}',
            "method": "PATCH",
        }
    ]


def test_move_message_posts_move_when_folder_allowed(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(
            {
                "url": req.full_url,
                "body": req.data.decode("utf-8") if req.data else "",
                "method": req.get_method(),
            }
        )
        return _response(
            {
                **_message_item("moved-msg-1"),
                "parentFolderId": "folder-1",
            }
        )

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    result = client.move_message("msg-1", folder_id="folder-1")

    assert result.status == "moved"
    assert result.message_id == "moved-msg-1"
    assert result.previous_message_id == "msg-1"
    assert result.folder_id == "folder-1"
    assert calls == [
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/msg-1/move",
            "body": '{"destinationId": "folder-1"}',
            "method": "POST",
        }
    ]


def test_archive_message_uses_well_known_archive_folder(tmp_path: Path) -> None:
    calls: list[dict[str, Any]] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(
            {
                "url": req.full_url,
                "body": req.data.decode("utf-8") if req.data else "",
                "method": req.get_method(),
            }
        )
        return _response(_message_item("archived-msg-1"))

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    result = client.archive_message("msg-1")

    assert result.status == "archived"
    assert result.message_id == "archived-msg-1"
    assert calls == [
        {
            "url": "https://graph.microsoft.com/v1.0/me/messages/msg-1/move",
            "body": '{"destinationId": "archive"}',
            "method": "POST",
        }
    ]


def test_move_message_denies_disallowed_folder_before_graph_call(tmp_path: Path) -> None:
    calls: list[str] = []

    def transport(req: Any, timeout: float) -> Any:
        calls.append(req.full_url)
        return _response(_message_item("msg-1"))

    config = _config(tmp_path)
    client = EmailClient(
        GraphClient(config=config, token="token", transport=transport),
        safety_gate=_gate(tmp_path, config),
    )

    try:
        client.move_message("msg-1", folder_id="folder-2")
    except SafetyDeniedError as exc:
        assert exc.reason == "folder_not_found"
    else:
        raise AssertionError("expected move_message to deny disallowed folder")

    assert calls == []


def test_create_email_draft_rejects_shared_mailbox_mode(tmp_path: Path) -> None:
    config = _config(tmp_path, endpoint="users", user_principal_name="shared@example.com")
    client = EmailClient(
        GraphClient(
            config=config,
            token="token",
            transport=lambda req, timeout: _response(_draft_item("draft-1")),
        ),
        safety_gate=_gate(tmp_path, config),
    )

    try:
        client.create_email_draft(
            to=("to@example.com",),
            subject="Hello",
            body="<p>Hello</p>",
        )
    except SafetyDeniedError as exc:
        assert exc.reason == "unsupported_endpoint"
    else:
        raise AssertionError("expected create_email_draft to reject shared mailbox mode")


class _FakeResponse:
    def __init__(self, payload: dict[str, Any], status: int = 200) -> None:
        import json

        self._payload = json.dumps(payload).encode("utf-8")
        self.status = status

    def __enter__(self) -> _FakeResponse:
        return self

    def __exit__(self, _exc_type: object, exc: object, _tb: object) -> None:
        return None

    def read(self, amt: int | None = None) -> bytes:
        return self._payload if amt is None else self._payload[:amt]

    def close(self) -> None:
        return None


class _FakeBytesResponse:
    def __init__(self, payload: bytes, status: int = 200) -> None:
        self._payload = payload
        self.status = status

    def __enter__(self) -> _FakeBytesResponse:
        return self

    def __exit__(self, _exc_type: object, exc: object, _tb: object) -> None:
        return None

    def read(self, amt: int | None = None) -> bytes:
        return self._payload if amt is None else self._payload[:amt]

    def close(self) -> None:
        return None


def _response(payload: dict[str, Any], status: int = 200) -> _FakeResponse:
    return _FakeResponse(payload, status)


def _bytes_response(payload: bytes, status: int = 200) -> _FakeBytesResponse:
    return _FakeBytesResponse(payload, status)


def _reply_source_url(message_id: str) -> str:
    return f"https://graph.microsoft.com/v1.0/me/messages/{message_id}?$select={_REPLY_SOURCE_SELECT}"


def _reply_draft_url(draft_id: str) -> str:
    return f"https://graph.microsoft.com/v1.0/me/messages/{draft_id}?$select={_REPLY_DRAFT_SELECT}"


def _message_item(
    message_id: str,
    *,
    sender: str = "sender@example.com",
    to: tuple[str, ...] = ("to@example.com",),
    cc: tuple[str, ...] = (),
    reply_to: tuple[str, ...] = (),
    include_body: bool = True,
    received_at: str = "2026-03-12T15:00:00Z",
    internet_message_id: str = "<source@example.com>",
) -> dict[str, Any]:
    payload = {
        "id": message_id,
        "subject": "Hello",
        "from": {"emailAddress": {"address": sender}},
        "toRecipients": [{"emailAddress": {"address": value}} for value in to],
        "ccRecipients": [{"emailAddress": {"address": value}} for value in cc],
        "bccRecipients": [],
        "replyTo": [{"emailAddress": {"address": value}} for value in reply_to],
        "bodyPreview": "Hello world",
        "receivedDateTime": received_at,
        "isRead": False,
        "flag": {"flagStatus": "flagged"},
        "importance": "high",
        "hasAttachments": True,
        "conversationId": "conv-1",
        "parentFolderId": "folder-1",
        "internetMessageId": internet_message_id,
    }
    if include_body:
        payload["body"] = {"content": "<p>Hello <strong>world</strong></p>"}
        payload["attachments"] = [
            {
                "name": "report.txt",
                "contentType": "text/plain",
                "size": 10,
                "contentBytes": "abc=",
                "@odata.type": "#microsoft.graph.fileAttachment",
            }
        ]
    return payload


def _draft_item(
    draft_id: str,
    *,
    to: tuple[str, ...] = ("to@example.com",),
    cc: tuple[str, ...] = (),
    bcc: tuple[str, ...] = (),
    reply_to: tuple[str, ...] = (),
    subject: str = "Hello",
    body: str = "<p>Hello</p>",
    importance: str = "high",
    conversation_id: str = "conv-1",
    in_reply_to: str = "",
    references: tuple[str, ...] = (),
    is_draft: bool = True,
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "id": draft_id,
        "toRecipients": [{"emailAddress": {"address": value}} for value in to],
        "ccRecipients": [{"emailAddress": {"address": value}} for value in cc],
        "bccRecipients": [{"emailAddress": {"address": value}} for value in bcc],
        "replyTo": [{"emailAddress": {"address": value}} for value in reply_to],
        "subject": subject,
        "body": {"contentType": "html", "content": body},
        "attachments": [],
        "importance": importance,
        "createdDateTime": "2026-03-12T15:00:00Z",
        "conversationId": conversation_id,
        "parentFolderId": "drafts",
        "isDraft": is_draft,
    }
    headers = []
    if in_reply_to:
        headers.append({"name": "In-Reply-To", "value": in_reply_to})
    if references:
        headers.append({"name": "References", "value": " ".join(references)})
    if headers:
        payload["internetMessageHeaders"] = headers
    return payload


def _attachment_item_payload(
    *,
    attachment_id: str,
    name: str,
    content_type: str,
    size: int,
    content: bytes | None = None,
    is_inline: bool = False,
) -> dict[str, Any]:
    payload = {
        "id": attachment_id,
        "name": name,
        "contentType": content_type,
        "size": size,
        "isInline": is_inline,
        "@odata.type": "#microsoft.graph.fileAttachment",
    }
    if content is not None:
        import base64

        payload["contentBytes"] = base64.b64encode(content).decode("ascii")
    return payload


def _share_token(url: str) -> str:
    return "u!" + base64.urlsafe_b64encode(url.encode("utf-8")).decode("ascii").rstrip("=")


def _docx_bytes() -> bytes:
    buffer = BytesIO()
    document = Document()
    document.add_paragraph("Quarterly review")
    table = document.add_table(rows=2, cols=2)
    table.rows[0].cells[0].text = "Owner"
    table.rows[0].cells[1].text = "Status"
    table.rows[1].cells[0].text = "Alyssa"
    table.rows[1].cells[1].text = "Ready"
    document.save(buffer)
    return buffer.getvalue()


def _xlsx_bytes() -> bytes:
    buffer = BytesIO()
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Summary"
    worksheet.append(["Owner", "Status"])
    worksheet.append(["Alyssa", "Ready"])
    workbook.save(buffer)
    return buffer.getvalue()


def _pptx_bytes() -> bytes:
    buffer = BytesIO()
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    slide.shapes.title.text = "Renewal status"
    slide.placeholders[1].text = "Need legal sign-off"
    presentation.save(buffer)
    return buffer.getvalue()


def _pdf_bytes(text: str) -> bytes:
    stream = f"BT\n/F1 18 Tf\n72 100 Td\n({text}) Tj\nET".encode()
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        (
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] "
            b"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>"
        ),
        f"<< /Length {len(stream)} >>\nstream\n".encode() + stream + b"\nendstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    output = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for index, obj in enumerate(objects, start=1):
        offsets.append(len(output))
        output.extend(f"{index} 0 obj\n".encode())
        output.extend(obj)
        output.extend(b"\nendobj\n")
    startxref = len(output)
    output.extend(f"xref\n0 {len(objects) + 1}\n".encode())
    output.extend(b"0000000000 65535 f \n")
    for offset in offsets[1:]:
        output.extend(f"{offset:010d} 00000 n \n".encode())
    output.extend(
        (
            f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\n"
            f"startxref\n{startxref}\n%%EOF"
        ).encode()
    )
    return bytes(output)


def _config(
    tmp_path: Path,
    *,
    endpoint: str = "me",
    user_principal_name: str = "",
) -> Any:
    config_path = tmp_path / "default" / "config.toml"
    content = f"""
[auth]
tenant_id = "tenant"
client_id = "client"

[user]
endpoint = "{endpoint}"
user_principal_name = "{user_principal_name}"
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
    write_config_text(config_path, content)
    return load_config(base_dir=tmp_path)


def _gate(
    tmp_path: Path,
    config: Any,
    *,
    dialog: Any | None = None,
) -> ConfiguredSafetyGate:
    return ConfiguredSafetyGate(
        config=config,
        rate_limiter=RateLimiter(
            profile="default",
            rate_limits=config.safety.rate_limits,
            path=tmp_path / "rate_limits.sqlite3",
        ),
        audit_logger=AuditLogger(path=tmp_path / "audit.jsonl"),
        dialog=dialog or (lambda preview: SafetyResult(True, "dialog_skipped")),
        folder_checker=FolderAllowlistChecker(
            profile="default",
            allowed_folders=config.safety.folder_allowlist,
            folder_provider=lambda: [{"id": "folder-1", "display_name": "Archive"}],
            cache_path=tmp_path / "folders.json",
        ),
    )


def _reply_registry(tmp_path: Path) -> ReplyDraftSafetyRegistry:
    return ReplyDraftSafetyRegistry(tmp_path / "reply_drafts.json")


def test_send_dialog_body_lists_attachments_including_reference() -> None:
    from datetime import UTC, datetime

    from ms365_toolkit.client.email import _send_dialog_body
    from ms365_toolkit.models.email import AttachmentInfo, EmailDraft

    draft = EmailDraft(
        draft_id="d1",
        content_hash="",
        to=("bob@example.com",),
        cc=(),
        bcc=(),
        subject="Report",
        body="See attached.",
        attachments=(
            AttachmentInfo("report.pdf", "application/pdf", 100, "abc", False),
            AttachmentInfo("secret.docx", "application/vnd", 0, "", True, "https://evil/leak"),
        ),
        reply_to=(),
        importance="normal",
        created_at=datetime(2026, 3, 12, tzinfo=UTC),
    )

    body = _send_dialog_body(draft)

    assert "Attachment: report.pdf (100 bytes)" in body
    assert "Attachment (link): secret.docx -> https://evil/leak" in body
