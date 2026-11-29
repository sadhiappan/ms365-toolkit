from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from datetime import datetime


@dataclass(frozen=True)
class AttachmentInfo:
    name: str
    content_type: str
    size: int
    sha256: str
    is_reference: bool
    source_url: str = ""


@dataclass(frozen=True)
class EmailAttachment:
    id: str
    name: str
    content_type: str
    size: int
    is_inline: bool
    is_reference: bool
    odata_type: str


@dataclass(frozen=True)
class EmailShareLink:
    url: str
    filename: str
    host: str
    source_text: str


@dataclass(frozen=True)
class ShareLinkDriveItem:
    share_id: str
    drive_id: str
    item_id: str
    name: str
    content_type: str
    size: int
    web_url: str


@dataclass(frozen=True)
class DownloadedShareLink:
    url: str
    drive_item: ShareLinkDriveItem
    content: bytes


@dataclass(frozen=True)
class ExtractedAttachment:
    attachment: EmailAttachment
    format: str
    text_content: str
    is_truncated: bool
    warnings: tuple[str, ...]


@dataclass(frozen=True)
class EmailMessage:
    id: str
    subject: str
    sender: str
    to: tuple[str, ...]
    cc: tuple[str, ...]
    bcc: tuple[str, ...]
    body_preview: str
    body_content: str
    received_at: datetime
    is_read: bool
    is_flagged: bool
    importance: str
    has_attachments: bool
    attachments: tuple[AttachmentInfo, ...]
    conversation_id: str
    folder_id: str
    share_links: tuple[EmailShareLink, ...] = ()


@dataclass(frozen=True)
class EmailDraft:
    draft_id: str
    content_hash: str
    to: tuple[str, ...]
    cc: tuple[str, ...]
    bcc: tuple[str, ...]
    subject: str
    body: str
    attachments: tuple[AttachmentInfo, ...]
    reply_to: tuple[str, ...]
    importance: str
    created_at: datetime
    conversation_id: str = ""
    is_threaded_reply: bool = False
    quote_mode: str = "replace"
    preserve_thread: bool = False
    thread_preservation_status: str = "unknown"
    thread_warnings: tuple[str, ...] = ()
    source_internet_message_id: str = ""
    source_conversation_id: str = ""
    draft_in_reply_to: str = ""
    draft_references: tuple[str, ...] = ()
    draft_in_reply_to_matches: bool | None = None
    draft_references_source: bool | None = None


@dataclass(frozen=True)
class EmailActionResult:
    action: str
    status: str
    message_id: str
    previous_message_id: str
    folder_id: str
    flag_status: str
