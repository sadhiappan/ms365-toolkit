from __future__ import annotations

import base64
import hashlib
import html
import json
import re
from dataclasses import dataclass, replace
from datetime import UTC, datetime
from typing import TYPE_CHECKING, Any
from urllib.parse import quote

from ms365_toolkit.client.attachment_text import extract_attachment_text
from ms365_toolkit.client.exceptions import GraphAPIError, SafetyDeniedError
from ms365_toolkit.client.paging import GraphPage, graph_next_link
from ms365_toolkit.client.sanitize import sanitize_email_body
from ms365_toolkit.client.share_links import (
    extract_email_share_links,
    is_supported_share_host,
    normalize_share_url,
    share_token_from_url,
)
from ms365_toolkit.models.email import (
    AttachmentInfo,
    DownloadedShareLink,
    EmailActionResult,
    EmailAttachment,
    EmailDraft,
    EmailMessage,
    EmailShareLink,
    ExtractedAttachment,
    ShareLinkDriveItem,
)
from ms365_toolkit.safety import DialogPreview, WriteOperation, canonicalize_email, compute_hash
from ms365_toolkit.usage import add_usage_annotation

if TYPE_CHECKING:
    from ms365_toolkit.client.graph import GraphClient
    from ms365_toolkit.safety import ReplyDraftSafetyRegistry, SafetyGate


class EmailClient:
    def __init__(
        self,
        graph: GraphClient,
        *,
        safety_gate: SafetyGate | None = None,
        reply_draft_registry: ReplyDraftSafetyRegistry | None = None,
    ) -> None:
        self.graph = graph
        self.safety_gate = safety_gate
        self.reply_draft_registry = reply_draft_registry

    def list_inbox(
        self,
        *,
        mailbox_filter: str | None = None,
        top: int = 10,
        skip: int = 0,
        summary_only: bool = False,
    ) -> list[EmailMessage]:
        return self.list_inbox_page(
            mailbox_filter=mailbox_filter,
            top=top,
            skip=skip,
            summary_only=summary_only,
        ).items

    def list_inbox_page(
        self,
        *,
        mailbox_filter: str | None = None,
        top: int = 10,
        skip: int = 0,
        summary_only: bool = False,
        next_link: str | None = None,
    ) -> GraphPage[EmailMessage]:
        if next_link:
            response = self.graph.get(next_link, query=None)
            return self._messages_page_from_response(response)
        query = _list_messages_query(top=top, skip=skip, summary_only=summary_only)
        if mailbox_filter == "focused":
            query["$filter"] = "inferenceClassification eq 'focused'"
        try:
            response = self.graph.get("mailFolders/inbox/messages", query=query)
        except GraphAPIError as exc:
            if mailbox_filter == "focused" and _should_fallback_to_plain_inbox(exc):
                response = self.graph.get(
                    "mailFolders/inbox/messages",
                    query=_list_messages_query(top=top, skip=skip, summary_only=summary_only),
                )
                return self._messages_page_from_response(response)
            raise
        items = self._messages_from_response(response)
        if mailbox_filter == "focused" and not items:
            response = self.graph.get(
                "mailFolders/inbox/messages",
                query=_list_messages_query(top=top, skip=skip, summary_only=summary_only),
            )
            return self._messages_page_from_response(response)
        return GraphPage(items=items, next_link=graph_next_link(response))

    def read_email(self, message_id: str) -> EmailMessage:
        response = self.graph.get(_message_path(message_id))
        return self._message_from_item(response)

    def search_emails(
        self,
        query: str,
        mailbox_filter: str | None = None,
        *,
        top: int = 25,
        summary_only: bool = False,
    ) -> list[EmailMessage]:
        return self.search_emails_page(
            query,
            mailbox_filter=mailbox_filter,
            top=top,
            summary_only=summary_only,
        ).items

    def search_emails_page(
        self,
        query: str,
        mailbox_filter: str | None = None,
        *,
        top: int = 25,
        summary_only: bool = False,
        next_link: str | None = None,
    ) -> GraphPage[EmailMessage]:
        if next_link:
            response = self.graph.get(
                next_link,
                query=None,
                headers={"ConsistencyLevel": "eventual"},
            )
            return self._filtered_messages_page(response, mailbox_filter=mailbox_filter)
        raw_query = query.strip()
        normalized_query = _normalize_search_query(query)
        response = self._search_messages_response(
            normalized_query,
            raw_query=raw_query,
            top=top,
            summary_only=summary_only,
        )
        messages = self._messages_from_response(response)
        if mailbox_filter == "focused":
            messages = [message for message in messages if "[ext]" not in message.subject.lower()]
        return GraphPage(items=messages, next_link=graph_next_link(response))

    def read_conversation_thread(
        self,
        conversation_id: str,
        *,
        top: int = 100,
    ) -> list[EmailMessage]:
        normalized_conversation_id = conversation_id.strip()
        if not normalized_conversation_id:
            raise ValueError("conversation_id must be a non-empty string")
        response = self.graph.get(
            "messages",
            query={
                "$filter": (
                    f"conversationId eq '{_escape_odata_string(normalized_conversation_id)}'"
                ),
                "$select": _THREAD_SELECT_FIELDS,
                "$top": top,
            },
        )
        return sorted(self._messages_from_response(response), key=lambda item: item.received_at)

    def _search_messages_response(
        self,
        query: str,
        *,
        raw_query: str,
        top: int,
        summary_only: bool,
    ) -> dict[str, Any]:
        first_error: GraphAPIError | None = None
        rejected_candidates = 0
        for search_value in _search_value_candidates(query, raw_query=raw_query):
            try:
                if rejected_candidates:
                    # Distinguishes expected $search candidate-probe rejections
                    # from genuine tool errors in telemetry (these 400s were
                    # otherwise indistinguishable from real failures).
                    add_usage_annotation("search_rejected_candidates", rejected_candidates)
                return self.graph.get(
                    "messages",
                    query=_search_messages_query(
                        search=search_value,
                        top=top,
                        summary_only=summary_only,
                    ),
                    headers={"ConsistencyLevel": "eventual"},
                )
            except GraphAPIError as exc:
                first_error = first_error or exc
                rejected_candidates += 1
                if _should_fallback_to_subject_search(exc):
                    break
                if not _should_retry_search_candidate(exc):
                    raise
        try:
            add_usage_annotation("search_used_subject_fallback", True)
            add_usage_annotation("search_rejected_candidates", rejected_candidates)
            return self.graph.get(
                "messages",
                query=_subject_search_query(
                    query=query,
                    top=top,
                    summary_only=summary_only,
                ),
            )
        except GraphAPIError as exc:
            if _should_fallback_to_subject_search(exc):
                raise first_error or exc from exc
            raise

    def delta_sync(self, *, delta_link: str | None = None, top: int = 100) -> DeltaSyncResult:
        path = delta_link or "mailFolders/inbox/messages/delta"
        response = self.graph.get(
            path,
            query=None if delta_link else {"$top": top},
            headers={"ConsistencyLevel": "eventual"},
        )
        messages: list[EmailMessage] = []
        removed_ids: list[str] = []
        for item in response.get("value", []):
            if "@removed" in item:
                removed_ids.append(str(item.get("id", "")))
                continue
            messages.append(self._message_from_item(item))
        return DeltaSyncResult(
            messages=messages,
            removed_ids=removed_ids,
            next_link=_get_link(response, "@odata.nextLink"),
            delta_link=_get_link(response, "@odata.deltaLink"),
        )

    def list_folders(self) -> list[dict[str, str]]:
        response = self.graph.get("mailFolders", query={"$top": 100})
        return [
            {"id": item.get("id", ""), "display_name": item.get("displayName", "")}
            for item in response.get("value", [])
        ]

    def list_attachments(
        self,
        message_id: str,
        *,
        include_inline: bool = False,
    ) -> list[EmailAttachment]:
        response = self.graph.get(f"{_message_path(message_id)}/attachments", query={"$top": 100})
        attachments: list[EmailAttachment] = []
        for item in response.get("value", []):
            if not isinstance(item, dict):
                continue
            attachment = self._email_attachment_from_item(item)
            if attachment.odata_type != _FILE_ATTACHMENT_TYPE:
                continue
            if not include_inline and attachment.is_inline:
                continue
            attachments.append(attachment)
        return attachments

    def download_attachments(
        self,
        message_id: str,
        *,
        include_inline: bool = False,
    ) -> list[DownloadedAttachment]:
        return [
            self.download_attachment(message_id, attachment.id)
            for attachment in self.list_attachments(message_id, include_inline=include_inline)
        ]

    def download_attachment(self, message_id: str, attachment_id: str) -> DownloadedAttachment:
        item = self._attachment_item(message_id, attachment_id)
        return self._download_attachment_from_item(message_id, item)

    def read_attachment_text(
        self,
        message_id: str,
        attachment_id: str,
        *,
        max_chars: int = 50_000,
    ) -> ExtractedAttachment:
        item = self._attachment_item(message_id, attachment_id)
        attachment = self._require_file_attachment(item)
        downloaded = self._download_attachment_from_item(message_id, item)
        return extract_attachment_text(attachment, downloaded.content, max_chars=max_chars)

    def list_email_share_links(self, message_id: str) -> tuple[EmailShareLink, ...]:
        normalized_message_id = message_id.strip()
        if not normalized_message_id:
            raise ValueError("message_id must be a non-empty string")
        item = self.graph.get(
            _message_path(normalized_message_id),
            query={"$select": "body"},
        )
        return extract_email_share_links(_body_content(item))

    def resolve_share_link(self, url: str) -> ShareLinkDriveItem:
        normalized_url = normalize_share_url(url)
        if not normalized_url:
            raise ValueError("share URL must be a non-empty http(s) URL")
        # Choke point for every share-link fetch (MCP download_share_link tool
        # resolves here before downloading, as does the CLI). Restricting to
        # supported hosts here covers all callers, not just download_share_link().
        if not is_supported_share_host(normalized_url):
            raise ValueError("share URL host is not a supported OneDrive/SharePoint host")
        share_id = share_token_from_url(normalized_url)
        try:
            item = self.graph.get(f"shares/{share_id}/driveItem")
        except GraphAPIError as exc:
            raise _share_link_permission_error(exc) from exc
        return _share_link_drive_item_from_item(share_id, item)

    def download_share_link(self, url: str) -> DownloadedShareLink:
        normalized_url = normalize_share_url(url)
        if not normalized_url:
            raise ValueError("share URL must be a non-empty http(s) URL")
        # Host validation happens in resolve_share_link (the shared choke point).
        drive_item = self.resolve_share_link(normalized_url)
        return self.download_resolved_share_link(normalized_url, drive_item)

    def download_resolved_share_link(
        self,
        url: str,
        drive_item: ShareLinkDriveItem,
    ) -> DownloadedShareLink:
        normalized_url = normalize_share_url(url)
        if not normalized_url:
            raise ValueError("share URL must be a non-empty http(s) URL")
        try:
            content = self.graph.get_bytes(f"shares/{drive_item.share_id}/driveItem/content")
        except GraphAPIError as exc:
            raise _share_link_permission_error(exc) from exc
        return DownloadedShareLink(
            url=normalized_url,
            drive_item=drive_item,
            content=content,
        )

    def extract_downloaded_share_link_text(
        self,
        downloaded: DownloadedShareLink,
        *,
        max_chars: int = 50_000,
    ) -> ExtractedAttachment:
        return extract_attachment_text(
            _email_attachment_from_drive_item(downloaded.drive_item),
            downloaded.content,
            max_chars=max_chars,
        )

    def create_email_draft(
        self,
        *,
        to: tuple[str, ...],
        cc: tuple[str, ...] = (),
        bcc: tuple[str, ...] = (),
        subject: str,
        body: str,
        reply_to: tuple[str, ...] = (),
        importance: str = "normal",
    ) -> EmailDraft:
        normalized_to = _normalize_addresses(to)
        if not normalized_to:
            raise ValueError("to must contain at least one email address")
        normalized_cc = _normalize_addresses(cc)
        normalized_bcc = _normalize_addresses(bcc)
        normalized_reply_to = _normalize_addresses(reply_to)
        normalized_importance = _normalize_importance(importance)
        self._require_write_support("draft_email")
        operation_draft = self._operation_draft(
            to=normalized_to,
            cc=normalized_cc,
            bcc=normalized_bcc,
            subject=subject,
            body=body,
            reply_to=normalized_reply_to,
            importance=normalized_importance,
        )
        self._run_safety_check(
            WriteOperation(
                tool_name="draft_email",
                payload_hash=compute_hash(canonicalize_email(operation_draft)),
                canonical_payload=canonicalize_email(operation_draft),
                recipients=normalized_to + normalized_cc + normalized_bcc,
            )
        )
        item = self.graph.post(
            "messages",
            body=_draft_payload(
                to=normalized_to,
                cc=normalized_cc,
                bcc=normalized_bcc,
                subject=subject,
                body=body,
                reply_to=normalized_reply_to,
                importance=normalized_importance,
            ),
        )
        return self._draft_from_item(item)

    def create_reply_draft(
        self,
        message_id: str,
        *,
        body: str,
        importance: str | None = None,
        quote_mode: str = "preserve",
        preserve_thread: bool = True,
    ) -> EmailDraft:
        normalized_message_id = message_id.strip()
        if not normalized_message_id:
            raise ValueError("message_id must be a non-empty string")
        self._require_write_support("reply_email")
        normalized_quote_mode = _normalize_quote_mode(quote_mode)
        if normalized_quote_mode == "replace" and preserve_thread:
            raise ValueError("quote_mode=replace requires preserve_thread=false")
        source_item = self.graph.get(
            _message_path(normalized_message_id),
            query={"$select": _REPLY_SOURCE_SELECT},
        )
        recipients = _reply_recipients(source_item)
        if not recipients:
            raise GraphAPIError(
                0,
                "InvalidMessage",
                "source message does not contain reply recipients",
            )
        normalized_importance = _normalize_importance(
            importance if importance is not None else _string_value(source_item.get("importance"))
        )
        operation_draft = self._operation_draft(
            to=recipients,
            cc=(),
            bcc=(),
            subject=_reply_subject(_string_value(source_item.get("subject"))),
            body=body,
            reply_to=(),
            importance=normalized_importance,
        )
        self._run_safety_check(
            WriteOperation(
                tool_name="reply_email",
                payload_hash=compute_hash(canonicalize_email(operation_draft)),
                canonical_payload=canonicalize_email(operation_draft),
                recipients=recipients,
                domain_exempt_recipients=recipients,
                message_id=normalized_message_id,
            )
        )
        created = self.graph.post(f"{_message_path(normalized_message_id)}/createReply")
        draft_id = _string_value(created.get("id"))
        if not draft_id:
            raise GraphAPIError(0, "InvalidDraft", "reply draft did not return an id")
        generated_draft = self._threaded_draft_from_item(
            self.graph.get(_message_path(draft_id), query={"$select": _REPLY_DRAFT_SELECT}),
            source_item=source_item,
            action="reply",
            quote_mode=normalized_quote_mode,
            preserve_thread=preserve_thread,
        )
        patch_body: dict[str, Any] = {
            "body": {
                "contentType": "html",
                "content": _reply_body_content(
                    body,
                    generated_body=generated_draft.body,
                    quote_mode=normalized_quote_mode,
                ),
            },
        }
        if importance is not None:
            patch_body["importance"] = normalized_importance
        self.graph.patch(_message_path(draft_id), body=patch_body)
        draft = self._threaded_draft_from_item(
            self.graph.get(_message_path(draft_id), query={"$select": _REPLY_DRAFT_SELECT}),
            source_item=source_item,
            action="reply",
            quote_mode=normalized_quote_mode,
            preserve_thread=preserve_thread,
        )
        self._record_reply_draft_exemptions(draft, recipients)
        return draft

    def create_reply_all_draft(
        self,
        message_id: str,
        *,
        body: str,
        importance: str | None = None,
        quote_mode: str = "preserve",
        preserve_thread: bool = True,
    ) -> EmailDraft:
        normalized_message_id = message_id.strip()
        if not normalized_message_id:
            raise ValueError("message_id must be a non-empty string")
        self._require_write_support("reply_email")
        normalized_quote_mode = _normalize_quote_mode(quote_mode)
        if normalized_quote_mode == "replace" and preserve_thread:
            raise ValueError("quote_mode=replace requires preserve_thread=false")
        source_item = self.graph.get(
            _message_path(normalized_message_id),
            query={"$select": _REPLY_SOURCE_SELECT},
        )
        recipients = _reply_all_recipients(
            source_item,
            own_address=self.graph.config.user.user_principal_name,
        )
        if not recipients:
            raise GraphAPIError(
                0,
                "InvalidMessage",
                "source message does not contain reply-all recipients",
            )
        # Only the original sender / replyTo is exempt from the domain allowlist.
        # The To/Cc recipients are chosen by whoever sent the inbound mail, so
        # exempting the full reply-all set let an attacker-supplied Cc address on
        # a non-allowlisted domain receive the reply. Those must still be checked.
        exempt_recipients = _reply_recipients(source_item)
        normalized_importance = _normalize_importance(
            importance if importance is not None else _string_value(source_item.get("importance"))
        )
        operation_draft = self._operation_draft(
            to=recipients,
            cc=(),
            bcc=(),
            subject=_reply_subject(_string_value(source_item.get("subject"))),
            body=body,
            reply_to=(),
            importance=normalized_importance,
        )
        self._run_safety_check(
            WriteOperation(
                tool_name="reply_email",
                payload_hash=compute_hash(canonicalize_email(operation_draft)),
                canonical_payload=canonicalize_email(operation_draft),
                recipients=recipients,
                domain_exempt_recipients=exempt_recipients,
                message_id=normalized_message_id,
            )
        )
        created = self.graph.post(f"{_message_path(normalized_message_id)}/createReplyAll")
        draft_id = _string_value(created.get("id"))
        if not draft_id:
            raise GraphAPIError(0, "InvalidDraft", "reply-all draft did not return an id")
        generated_draft = self._threaded_draft_from_item(
            self.graph.get(_message_path(draft_id), query={"$select": _REPLY_DRAFT_SELECT}),
            source_item=source_item,
            action="reply-all",
            quote_mode=normalized_quote_mode,
            preserve_thread=preserve_thread,
        )
        patch_body: dict[str, Any] = {
            "body": {
                "contentType": "html",
                "content": _reply_body_content(
                    body,
                    generated_body=generated_draft.body,
                    quote_mode=normalized_quote_mode,
                ),
            },
        }
        if importance is not None:
            patch_body["importance"] = normalized_importance
        self.graph.patch(_message_path(draft_id), body=patch_body)
        draft = self._threaded_draft_from_item(
            self.graph.get(_message_path(draft_id), query={"$select": _REPLY_DRAFT_SELECT}),
            source_item=source_item,
            action="reply-all",
            quote_mode=normalized_quote_mode,
            preserve_thread=preserve_thread,
        )
        self._record_reply_draft_exemptions(draft, exempt_recipients)
        return draft

    def send_email_draft(
        self,
        draft_id: str,
        *,
        content_hash: str,
    ) -> None:
        normalized_draft_id = draft_id.strip()
        if not normalized_draft_id:
            raise ValueError("draft_id must be a non-empty string")
        normalized_hash = content_hash.strip()
        if not normalized_hash:
            raise ValueError("content_hash must be a non-empty string")
        self._require_write_support("send_email")
        # $expand=attachments so the send-time hash and confirmation dialog cover
        # attachments (including reference/link attachments). Without this the GET
        # omits them, leaving them unhashed and invisible to the approver.
        current_draft = self._draft_from_item(
            self.graph.get(
                _message_path(normalized_draft_id),
                query={"$expand": "attachments"},
            )
        )
        canonical = canonicalize_email(current_draft)
        recipients = current_draft.to + current_draft.cc + current_draft.bcc
        self._run_safety_check(
            WriteOperation(
                tool_name="send_email",
                payload_hash=normalized_hash,
                canonical_payload=canonical,
                recipients=recipients,
                domain_exempt_recipients=self._reply_draft_exemptions(
                    current_draft,
                    recipients=recipients,
                ),
                dialog_preview=DialogPreview(
                    title="Confirm Email Send",
                    body=_send_dialog_body(current_draft),
                ),
                draft_id=current_draft.draft_id,
                operation_id=current_draft.draft_id,
            )
        )
        # Re-fetch and re-hash immediately before /send. The approval dialog and
        # hash check ran against a snapshot taken before the (up-to-10s) dialog; a
        # concurrent writer could mutate the draft during that window. Aborting on
        # a mismatch shrinks the TOCTOU window between approval and transmission.
        try:
            resend_item = self.graph.get(
                _message_path(normalized_draft_id),
                query={"$expand": "attachments"},
            )
        except GraphAPIError as exc:
            # The draft vanished during the dialog window (deleted, or already
            # sent by another process). Fail closed with a clear denial rather
            # than surfacing a raw Graph error from the pre-send re-check.
            raise SafetyDeniedError(
                "hash_mismatch",
                "send_email",
                "draft no longer available at send time",
            ) from exc
        if canonicalize_email(self._draft_from_item(resend_item)) != canonical:
            raise SafetyDeniedError(
                "hash_mismatch",
                "send_email",
                "draft changed between approval and send",
            )
        self.graph.post(f"{_message_path(normalized_draft_id)}/send")

    def discard_draft(self, draft_id: str) -> EmailActionResult:
        normalized_draft_id = draft_id.strip()
        if not normalized_draft_id:
            raise ValueError("draft_id must be a non-empty string")
        self._require_write_support("discard_draft")
        item = self.graph.get(_message_path(normalized_draft_id))
        if item.get("isDraft") is not True:
            raise GraphAPIError(0, "InvalidDraft", "message is not a draft")
        canonical = _mailbox_action_payload(action="discard_draft", message_id=normalized_draft_id)
        self._run_safety_check(
            WriteOperation(
                tool_name="discard_draft",
                payload_hash=compute_hash(canonical),
                canonical_payload=canonical,
                draft_id=normalized_draft_id,
                operation_id=normalized_draft_id,
            )
        )
        self.graph.delete(_message_path(normalized_draft_id))
        return EmailActionResult(
            action="discard_draft",
            status="discarded",
            message_id=normalized_draft_id,
            previous_message_id=normalized_draft_id,
            folder_id=_string_value(item.get("parentFolderId")),
            flag_status="",
        )

    def set_message_flag(self, message_id: str, *, flagged: bool) -> EmailActionResult:
        normalized_message_id = message_id.strip()
        if not normalized_message_id:
            raise ValueError("message_id must be a non-empty string")
        self._require_write_support("flag_email")
        flag_status = "flagged" if flagged else "notFlagged"
        canonical = _mailbox_action_payload(
            action="flag_email",
            message_id=normalized_message_id,
            flag_status=flag_status,
        )
        self._run_safety_check(
            WriteOperation(
                tool_name="flag_email",
                payload_hash=compute_hash(canonical),
                canonical_payload=canonical,
                message_id=normalized_message_id,
            )
        )
        item = self.graph.patch(
            _message_path(normalized_message_id),
            body={"flag": {"flagStatus": flag_status}},
        )
        return _email_action_result(
            action="flag_email",
            status="flagged" if flagged else "unflagged",
            previous_message_id=normalized_message_id,
            item=item,
        )

    def move_message(self, message_id: str, *, folder_id: str) -> EmailActionResult:
        normalized_message_id = message_id.strip()
        if not normalized_message_id:
            raise ValueError("message_id must be a non-empty string")
        normalized_folder_id = folder_id.strip()
        if not normalized_folder_id:
            raise ValueError("folder_id must be a non-empty string")
        self._require_write_support("move_email")
        canonical = _mailbox_action_payload(
            action="move_email",
            message_id=normalized_message_id,
            folder_id=normalized_folder_id,
        )
        self._run_safety_check(
            WriteOperation(
                tool_name="move_email",
                payload_hash=compute_hash(canonical),
                canonical_payload=canonical,
                folder_id=normalized_folder_id,
                message_id=normalized_message_id,
            )
        )
        item = self.graph.post(
            f"{_message_path(normalized_message_id)}/move",
            body={"destinationId": normalized_folder_id},
        )
        return _email_action_result(
            action="move_email",
            status="moved",
            previous_message_id=normalized_message_id,
            item=item,
            fallback_folder_id=normalized_folder_id,
        )

    def archive_message(self, message_id: str) -> EmailActionResult:
        result = self.move_message(message_id, folder_id="archive")
        return EmailActionResult(
            action="archive_email",
            status="archived",
            message_id=result.message_id,
            previous_message_id=result.previous_message_id,
            folder_id=result.folder_id,
            flag_status=result.flag_status,
        )

    def _messages_from_response(self, response: dict[str, Any]) -> list[EmailMessage]:
        return [self._message_from_item(item) for item in response.get("value", [])]

    def _messages_page_from_response(self, response: dict[str, Any]) -> GraphPage[EmailMessage]:
        return GraphPage(
            items=self._messages_from_response(response),
            next_link=graph_next_link(response),
        )

    def _filtered_messages_page(
        self,
        response: dict[str, Any],
        *,
        mailbox_filter: str | None,
    ) -> GraphPage[EmailMessage]:
        messages = self._messages_from_response(response)
        if mailbox_filter == "focused":
            messages = [message for message in messages if "[ext]" not in message.subject.lower()]
        return GraphPage(items=messages, next_link=graph_next_link(response))

    def _message_from_item(self, item: dict[str, Any]) -> EmailMessage:
        attachments = tuple(
            self._attachment_from_item(attachment) for attachment in item.get("attachments", [])
        )
        sender = ((item.get("from") or {}).get("emailAddress") or {}).get("address", "")
        body_content = _body_content(item)
        return EmailMessage(
            id=item.get("id", ""),
            subject=item.get("subject", ""),
            sender=sender,
            to=_recipients(item.get("toRecipients")),
            cc=_recipients(item.get("ccRecipients")),
            bcc=_recipients(item.get("bccRecipients")),
            body_preview=item.get("bodyPreview", ""),
            body_content=sanitize_email_body(body_content) if body_content else "",
            received_at=_parse_graph_datetime(item.get("receivedDateTime")),
            is_read=bool(item.get("isRead", False)),
            is_flagged=(item.get("flag") or {}).get("flagStatus") == "flagged",
            importance=item.get("importance", "normal"),
            has_attachments=bool(item.get("hasAttachments", False)),
            attachments=attachments,
            conversation_id=item.get("conversationId", ""),
            folder_id=item.get("parentFolderId", ""),
            share_links=extract_email_share_links(body_content),
        )

    def _attachment_from_item(self, item: dict[str, Any]) -> AttachmentInfo:
        content_bytes = item.get("contentBytes", "")
        sha = ""
        if content_bytes:
            decoded = base64.b64decode(str(content_bytes))
            sha = hashlib.sha256(decoded).hexdigest()
        is_reference = item.get("@odata.type") == "#microsoft.graph.referenceAttachment"
        return AttachmentInfo(
            name=item.get("name", ""),
            content_type=item.get("contentType", ""),
            size=int(item.get("size", 0)),
            sha256=sha,
            is_reference=is_reference,
            source_url=str(item.get("sourceUrl", "")) if is_reference else "",
        )

    def _attachment_item(self, message_id: str, attachment_id: str) -> dict[str, Any]:
        item = self.graph.get(_attachment_path(message_id, attachment_id))
        if not isinstance(item, dict):
            raise GraphAPIError(
                0,
                "InvalidAttachment",
                "attachment lookup did not return an object",
            )
        return item

    def _email_attachment_from_item(self, item: dict[str, Any]) -> EmailAttachment:
        attachment_id = str(item.get("id", "")).strip()
        if not attachment_id:
            raise GraphAPIError(0, "InvalidAttachment", "attachment is missing id")
        odata_type = str(item.get("@odata.type", ""))
        return EmailAttachment(
            id=attachment_id,
            name=str(item.get("name", "")),
            content_type=str(item.get("contentType", "")),
            size=int(item.get("size", 0)),
            is_inline=bool(item.get("isInline", False)),
            is_reference=odata_type == _REFERENCE_ATTACHMENT_TYPE,
            odata_type=odata_type,
        )

    def _require_file_attachment(self, item: dict[str, Any]) -> EmailAttachment:
        attachment = self._email_attachment_from_item(item)
        if attachment.odata_type != _FILE_ATTACHMENT_TYPE:
            raise ValueError("only file attachments are supported")
        return attachment

    def _download_attachment_from_item(
        self,
        message_id: str,
        item: dict[str, Any],
    ) -> DownloadedAttachment:
        attachment = self._require_file_attachment(item)
        content = _attachment_content_bytes(item)
        if content is None:
            content = self.graph.get_bytes(
                f"{_attachment_path(message_id, attachment.id)}/$value"
            )
        return DownloadedAttachment(
            attachment_id=attachment.id,
            name=attachment.name,
            content_type=attachment.content_type,
            size=attachment.size,
            content=content,
            is_inline=attachment.is_inline,
        )

    def _draft_from_item(self, item: dict[str, Any]) -> EmailDraft:
        draft = EmailDraft(
            draft_id=_string_value(item.get("id")),
            content_hash="",
            to=_normalize_addresses(_recipients(item.get("toRecipients"))),
            cc=_normalize_addresses(_recipients(item.get("ccRecipients"))),
            bcc=_normalize_addresses(_recipients(item.get("bccRecipients"))),
            subject=_string_value(item.get("subject")),
            body=_body_content(item),
            attachments=tuple(
                self._attachment_from_item(attachment)
                for attachment in item.get("attachments", [])
                if isinstance(attachment, dict)
            ),
            reply_to=_normalize_addresses(_recipients(item.get("replyTo"))),
            importance=_normalize_importance(_string_value(item.get("importance"))),
            created_at=_parse_graph_datetime(item.get("createdDateTime")),
            conversation_id=_string_value(item.get("conversationId")),
        )
        return EmailDraft(
            draft_id=draft.draft_id,
            content_hash=compute_hash(canonicalize_email(draft)),
            to=draft.to,
            cc=draft.cc,
            bcc=draft.bcc,
            subject=draft.subject,
            body=draft.body,
            attachments=draft.attachments,
            reply_to=draft.reply_to,
            importance=draft.importance,
            created_at=draft.created_at,
            conversation_id=draft.conversation_id,
        )

    def _threaded_draft_from_item(
        self,
        item: dict[str, Any],
        *,
        source_item: dict[str, Any],
        action: str,
        quote_mode: str,
        preserve_thread: bool,
    ) -> EmailDraft:
        draft = self._draft_from_item(item)
        source_conversation_id = _string_value(source_item.get("conversationId"))
        if source_conversation_id and draft.conversation_id != source_conversation_id:
            raise GraphAPIError(
                0,
                "InvalidDraft",
                f"{action} draft was not linked to the source conversation",
            )
        source_internet_message_id = _string_value(source_item.get("internetMessageId"))
        draft_in_reply_to = _message_header(item, "In-Reply-To")
        draft_references = _message_references(item)
        in_reply_to_matches = (
            _message_id_matches(draft_in_reply_to, source_internet_message_id)
            if source_internet_message_id and draft_in_reply_to
            else None
        )
        references_source = (
            any(
                _message_id_matches(value, source_internet_message_id)
                for value in draft_references
            )
            if source_internet_message_id and draft_references
            else None
        )
        # Exchange/Outlook thread by conversation, not by SMTP headers. createReply/
        # createReplyAll link the draft to the source conversation (validated above),
        # so a matching conversationId IS genuine threading. The In-Reply-To /
        # References headers are only materialized by Exchange at send time (they are
        # absent on the draft), so requiring them here previously reported a real,
        # correctly-threaded reply as "unknown"/not-threaded. Treat conversation
        # linkage as authoritative, with the SMTP headers as extra confirmation.
        conversation_linked = bool(source_conversation_id) and (
            draft.conversation_id == source_conversation_id
        )
        if not preserve_thread:
            status = "not_preserved"
        elif conversation_linked or in_reply_to_matches is True or references_source is True:
            status = "preserved"
        elif in_reply_to_matches is False or references_source is False:
            status = "not_preserved"
        else:
            status = "unknown"
        warnings = _thread_warnings(draft.subject, status=status)
        return replace(
            draft,
            conversation_id=draft.conversation_id or source_conversation_id,
            is_threaded_reply=status == "preserved",
            quote_mode=quote_mode,
            preserve_thread=status == "preserved",
            thread_preservation_status=status,
            thread_warnings=warnings,
            source_internet_message_id=source_internet_message_id,
            source_conversation_id=source_conversation_id,
            draft_in_reply_to=draft_in_reply_to,
            draft_references=draft_references,
            draft_in_reply_to_matches=in_reply_to_matches,
            draft_references_source=references_source,
        )

    def _operation_draft(
        self,
        *,
        to: tuple[str, ...],
        cc: tuple[str, ...],
        bcc: tuple[str, ...],
        subject: str,
        body: str,
        reply_to: tuple[str, ...],
        importance: str,
    ) -> EmailDraft:
        return EmailDraft(
            draft_id="",
            content_hash="",
            to=to,
            cc=cc,
            bcc=bcc,
            subject=subject,
            body=body,
            attachments=(),
            reply_to=reply_to,
            importance=importance,
            created_at=datetime.fromtimestamp(0, tz=UTC),
        )

    def _require_write_support(self, tool_name: str) -> None:
        if self.safety_gate is None:
            raise SafetyDeniedError(
                "safety_gate_unavailable",
                tool_name,
                "configured safety gate required for write operations",
            )
        if self.graph.config.user.endpoint != "me":
            raise SafetyDeniedError(
                "unsupported_endpoint",
                tool_name,
                "write operations require user.endpoint='me'",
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

    def _record_reply_draft_exemptions(
        self,
        draft: EmailDraft,
        recipients: tuple[str, ...],
    ) -> None:
        if self.reply_draft_registry is None:
            return
        self.reply_draft_registry.record(
            draft_id=draft.draft_id,
            conversation_id=draft.conversation_id,
            recipients=recipients,
        )

    def _reply_draft_exemptions(
        self,
        draft: EmailDraft,
        *,
        recipients: tuple[str, ...],
    ) -> tuple[str, ...]:
        if self.reply_draft_registry is None:
            return ()
        return self.reply_draft_registry.matching_exempt_recipients(
            draft_id=draft.draft_id,
            conversation_id=draft.conversation_id,
            recipients=recipients,
        )


def _recipients(items: Any) -> tuple[str, ...]:
    if not isinstance(items, list):
        return ()
    return tuple(
        (item.get("emailAddress") or {}).get("address", "")
        for item in items
        if isinstance(item, dict)
    )


def _normalize_addresses(addresses: tuple[str, ...]) -> tuple[str, ...]:
    return tuple(address.strip() for address in addresses if address.strip())


_SUMMARY_MESSAGE_SELECT = ",".join(
    (
        "id",
        "subject",
        "from",
        "bodyPreview",
        "receivedDateTime",
        "isRead",
        "importance",
        "hasAttachments",
    )
)

_REPLY_SOURCE_SELECT = ",".join(
    (
        "id",
        "subject",
        "from",
        "toRecipients",
        "ccRecipients",
        "replyTo",
        "importance",
        "conversationId",
        "internetMessageId",
    )
)

_REPLY_DRAFT_SELECT = ",".join(
    (
        "id",
        "toRecipients",
        "ccRecipients",
        "bccRecipients",
        "replyTo",
        "subject",
        "body",
        "attachments",
        "importance",
        "createdDateTime",
        "conversationId",
        "parentFolderId",
        "isDraft",
        "internetMessageHeaders",
    )
)

# Fields for conversation-thread reads. `uniqueBody` (content unique to each
# message, without the quoted reply chain) is requested here; the parser prefers
# it over `body`, which is retained as a fallback for messages with an empty
# uniqueBody. Requesting uniqueBody requires an explicit $select.
_THREAD_SELECT_FIELDS = ",".join(
    (
        "id",
        "subject",
        "from",
        "toRecipients",
        "ccRecipients",
        "bccRecipients",
        "bodyPreview",
        "uniqueBody",
        "body",
        "receivedDateTime",
        "isRead",
        "flag",
        "importance",
        "hasAttachments",
        "conversationId",
        "parentFolderId",
    )
)


def _list_messages_query(*, top: int, skip: int, summary_only: bool) -> dict[str, Any]:
    query: dict[str, Any] = {
        "$top": top,
        "$skip": skip,
        "$orderby": "receivedDateTime desc",
    }
    if summary_only:
        query["$select"] = _SUMMARY_MESSAGE_SELECT
    return query


def _search_messages_query(*, search: str, top: int, summary_only: bool) -> dict[str, Any]:
    query: dict[str, Any] = {"$search": search, "$top": top}
    if summary_only:
        query["$select"] = _SUMMARY_MESSAGE_SELECT
    return query


def _search_value_candidates(query: str, *, raw_query: str = "") -> tuple[str, ...]:
    if _looks_like_advanced_search(query):
        return _unique_values((query, _strip_surrounding_quotes(query), f"\"{query}\""))
    stripped = _strip_surrounding_quotes(query)
    if _is_explicitly_quoted(raw_query):
        if _looks_like_colon_subject(stripped):
            return _unique_values((stripped, f"\"{stripped}\""))
        return _unique_values((f"\"{stripped}\"", stripped))
    return _unique_values((stripped, f"\"{stripped}\""))


def _subject_search_query(*, query: str, top: int, summary_only: bool) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "$filter": f"contains(subject,'{_escape_odata_string(query)}')",
        "$top": top,
    }
    if summary_only:
        payload["$select"] = _SUMMARY_MESSAGE_SELECT
    return payload


def _normalize_importance(value: str | None) -> str:
    normalized = (value or "normal").strip().lower()
    if normalized not in {"low", "normal", "high"}:
        raise ValueError("importance must be one of: low, normal, high")
    return normalized


def _normalize_quote_mode(value: str) -> str:
    normalized = value.strip().lower()
    if normalized not in {"preserve", "replace"}:
        raise ValueError("quote_mode must be one of: preserve, replace")
    return normalized


def _reply_body_content(body: str, *, generated_body: str, quote_mode: str) -> str:
    response_html = _response_body_html(body)
    if quote_mode == "replace":
        return response_html
    return f"{response_html}{generated_body}"


def _response_body_html(body: str) -> str:
    # Bodies that already contain HTML are passed through untouched. Otherwise the
    # body is treated as Markdown (which is what LLM agents emit) and rendered to
    # HTML so bold/italic, lists, headings, links and — critically — line breaks
    # survive Outlook's HTML rendering instead of collapsing into one paragraph.
    if _looks_like_html(body):
        return body
    return _markdown_to_html(body)


_UNORDERED_ITEM_RE = re.compile(r"^\s*[-*+]\s+(.*)$")
_ORDERED_ITEM_RE = re.compile(r"^\s*\d+[.)]\s+(.*)$")
_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")

# Inline block styling. A reply/reply-all draft concatenates our rendered body
# with the quoted original, whose Outlook-generated markup carries a document
# level `p { margin-top:0; margin-bottom:0 }` rule. In Outlook that rule cascades
# onto OUR paragraphs and collapses the intended spacing. Inline styles have
# higher specificity than a stylesheet element rule, so explicit inline margins
# survive the cascade and paragraphs, lists, headings, and signature blocks keep
# their spacing. Do NOT move these to a <style> block — the whole point is to beat
# one.
#
# The font is pinned for the same reason: Outlook renders HTML that specifies no
# font in Times New Roman, which clashes with the font the surrounding message and
# quoted original use, so our reply text looked like the wrong font. Lead with
# Aptos (the current Microsoft 365 default compose font), fall back to Calibri for
# older clients, then generic sans-serif — at 11pt, the standard body size. Set on
# every block and on a wrapping div so our content matches instead of falling back.
_FONT = "font-family:Aptos,Calibri,'Segoe UI',Arial,sans-serif; font-size:11pt;"
_BODY_WRAPPER_STYLE = _FONT
_PARAGRAPH_STYLE = f"margin:0 0 1em 0; {_FONT}"
_HEADING_STYLE = f"margin:0 0 0.35em 0; font-weight:bold; {_FONT}"
_LIST_STYLE = f"margin:0 0 1em 1.5em; padding:0; {_FONT}"
_LIST_ITEM_STYLE = f"margin:0 0 0.25em 0; {_FONT}"


def _markdown_to_html(body: str) -> str:
    lines = body.strip("\n").split("\n")
    parts: list[str] = []
    paragraph: list[str] = []

    def flush_paragraph() -> None:
        if paragraph:
            rendered = "<br>".join(_render_inline_markdown(line) for line in paragraph)
            parts.append(f'<p style="{_PARAGRAPH_STYLE}">{rendered}</p>')
            paragraph.clear()

    index = 0
    total = len(lines)
    while index < total:
        line = lines[index]
        if not line.strip():
            flush_paragraph()
            index += 1
            continue
        heading = _HEADING_RE.match(line.strip())
        if heading:
            flush_paragraph()
            level = len(heading.group(1))
            rendered_heading = _render_inline_markdown(heading.group(2).strip())
            parts.append(
                f'<h{level} style="{_HEADING_STYLE}">{rendered_heading}</h{level}>'
            )
            index += 1
            continue
        if _UNORDERED_ITEM_RE.match(line):
            flush_paragraph()
            items: list[str] = []
            while index < total and (match := _UNORDERED_ITEM_RE.match(lines[index])):
                items.append(_list_item(match.group(1)))
                index += 1
            parts.append(f'<ul style="{_LIST_STYLE}">' + "".join(items) + "</ul>")
            continue
        if _ORDERED_ITEM_RE.match(line):
            flush_paragraph()
            ordered_items: list[str] = []
            while index < total and (match := _ORDERED_ITEM_RE.match(lines[index])):
                ordered_items.append(_list_item(match.group(1)))
                index += 1
            parts.append(f'<ol style="{_LIST_STYLE}">' + "".join(ordered_items) + "</ol>")
            continue
        paragraph.append(line.strip())
        index += 1
    flush_paragraph()
    if not parts:
        return ""
    # Wrap in a font-scoped div so any inline/child content also inherits the
    # correct font, and so the reply body is a single self-contained block above
    # the quoted original.
    return f'<div style="{_BODY_WRAPPER_STYLE}">' + "".join(parts) + "</div>"


def _list_item(text: str) -> str:
    return f'<li style="{_LIST_ITEM_STYLE}">{_render_inline_markdown(text.strip())}</li>'


def _render_inline_markdown(text: str) -> str:
    # Protect inline code spans, then HTML-escape everything, then apply inline
    # formatting on the escaped text (the markdown delimiters *, [, ], (, ) and `
    # are not altered by html.escape, so patterns still match).
    code_spans: list[str] = []

    def _stash_code(match: re.Match[str]) -> str:
        code_spans.append(html.escape(match.group(1)))
        return f"\x00{len(code_spans) - 1}\x00"

    text = re.sub(r"`([^`]+)`", _stash_code, text)
    text = html.escape(text)

    def _link(match: re.Match[str]) -> str:
        return f'<a href="{match.group(2)}">{match.group(1)}</a>'

    text = re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)", _link, text)
    text = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", text)
    # Italic: single * around non-space content, not adjacent to another * (which
    # would be a bold marker). Underscores are intentionally NOT treated as italic
    # because snake_case identifiers and email locals are common in real bodies.
    text = re.sub(r"(?<!\*)\*(?!\s)([^*]+?)(?<!\s)\*(?!\*)", r"<em>\1</em>", text)

    def _unstash(match: re.Match[str]) -> str:
        return f"<code>{code_spans[int(match.group(1))]}</code>"

    return re.sub(r"\x00(\d+)\x00", _unstash, text)


def _looks_like_html(value: str) -> bool:
    html_tags = (
        "a",
        "blockquote",
        "br",
        "div",
        "em",
        "font",
        "h1",
        "h2",
        "h3",
        "li",
        "ol",
        "p",
        "span",
        "strong",
        "table",
        "tbody",
        "td",
        "th",
        "thead",
        "tr",
        "ul",
    )
    return bool(re.search(rf"</?(?:{'|'.join(html_tags)})(?:\s[^>]*)?>", value, re.I))


def _draft_payload(
    *,
    to: tuple[str, ...],
    cc: tuple[str, ...],
    bcc: tuple[str, ...],
    subject: str,
    body: str,
    reply_to: tuple[str, ...],
    importance: str,
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "subject": subject,
        "importance": importance,
        "body": {
            "contentType": "html",
            # Render the body the same way reply drafts do, so a plain-text or
            # Markdown body from an agent formats correctly instead of collapsing
            # into a single HTML paragraph. HTML bodies pass through untouched.
            "content": _response_body_html(body),
        },
        "toRecipients": _recipient_payload(to),
    }
    if cc:
        payload["ccRecipients"] = _recipient_payload(cc)
    if bcc:
        payload["bccRecipients"] = _recipient_payload(bcc)
    if reply_to:
        payload["replyTo"] = _recipient_payload(reply_to)
    return payload


def _recipient_payload(recipients: tuple[str, ...]) -> list[dict[str, dict[str, str]]]:
    return [{"emailAddress": {"address": recipient}} for recipient in recipients]


def _reply_recipients(item: dict[str, Any]) -> tuple[str, ...]:
    reply_to = _normalize_addresses(_recipients(item.get("replyTo")))
    if reply_to:
        return reply_to
    sender = _string_value(
        ((item.get("from") or {}).get("emailAddress") or {}).get("address", "")
    )
    if not sender:
        return ()
    return (sender,)


def _reply_all_recipients(item: dict[str, Any], *, own_address: str = "") -> tuple[str, ...]:
    return _dedupe_addresses(
        (
            *_reply_recipients(item),
            *_recipients(item.get("toRecipients")),
            *_recipients(item.get("ccRecipients")),
        ),
        exclude=own_address,
    )


def _dedupe_addresses(addresses: tuple[str, ...], *, exclude: str = "") -> tuple[str, ...]:
    excluded = exclude.strip().lower()
    seen: set[str] = set()
    result: list[str] = []
    for address in addresses:
        normalized = address.strip()
        key = normalized.lower()
        if not key or key == excluded or key in seen:
            continue
        seen.add(key)
        result.append(normalized)
    return tuple(result)


def _reply_subject(subject: str) -> str:
    normalized = subject.strip()
    if normalized.lower().startswith("re:"):
        return normalized
    if not normalized:
        return "RE:"
    return f"RE: {normalized}"


def _body_content(item: dict[str, Any]) -> str:
    # Prefer Graph's uniqueBody (the content unique to this message, with the
    # quoted reply chain stripped) when it was requested and is non-empty. Only
    # thread reads select uniqueBody, so other flows fall through to `body`
    # unchanged. This removes the ~N-fold duplicated quoted history that made
    # read_conversation_thread the largest single token consumer.
    unique = item.get("uniqueBody")
    if isinstance(unique, dict):
        unique_content = _string_value(unique.get("content"))
        if unique_content:
            return unique_content
    body = item.get("body", {})
    if not isinstance(body, dict):
        return ""
    return _string_value(body.get("content"))


def _message_header(item: dict[str, Any], name: str) -> str:
    headers = item.get("internetMessageHeaders")
    if not isinstance(headers, list):
        return ""
    normalized_name = name.lower()
    for header in headers:
        if not isinstance(header, dict):
            continue
        if _string_value(header.get("name")).lower() == normalized_name:
            return _string_value(header.get("value")).strip()
    return ""


def _message_references(item: dict[str, Any]) -> tuple[str, ...]:
    references = _message_header(item, "References")
    if not references:
        return ()
    return tuple(value for value in references.split() if value)


def _message_id_matches(value: str, expected: str) -> bool:
    return _normalize_message_id(value) == _normalize_message_id(expected)


def _normalize_message_id(value: str) -> str:
    return value.strip().strip("<>").lower()


def _thread_warnings(subject: str, *, status: str) -> tuple[str, ...]:
    if status == "not_preserved" and subject.strip().lower().startswith("re:"):
        return (
            "subject starts with RE: but thread is not preserved; this draft may look like a reply "
            "without sending in the original thread",
        )
    return ()


def _string_value(value: Any) -> str:
    return value if isinstance(value, str) else ""


def _send_dialog_body(draft: EmailDraft) -> str:
    parts = [
        f"To: {', '.join(draft.to) or '(none)'}",
    ]
    if draft.cc:
        parts.append(f"Cc: {', '.join(draft.cc)}")
    if draft.bcc:
        parts.append(f"Bcc: {', '.join(draft.bcc)}")
    parts.append(f"Subject: {draft.subject or '(no subject)'}")
    for line in _attachment_dialog_lines(draft.attachments):
        parts.append(line)
    parts.append("")
    parts.append(draft.body or "(empty body)")
    return "\n".join(parts)


def _attachment_dialog_lines(attachments: tuple[AttachmentInfo, ...]) -> list[str]:
    # Attachments were never shown to the human approver, so a reference (cloud
    # link) attachment could ship invisibly. List each one, flagging links.
    lines: list[str] = []
    for attachment in attachments:
        name = attachment.name or "(unnamed)"
        if attachment.is_reference:
            target = attachment.source_url or "unknown target"
            lines.append(f"Attachment (link): {name} -> {target}")
        else:
            lines.append(f"Attachment: {name} ({attachment.size} bytes)")
    return lines


def _mailbox_action_payload(
    *,
    action: str,
    message_id: str,
    folder_id: str = "",
    flag_status: str = "",
) -> str:
    return json.dumps(
        {
            "action": action,
            "message_id": message_id,
            "folder_id": folder_id,
            "flag_status": flag_status,
        },
        sort_keys=True,
        separators=(",", ":"),
    )


def _email_action_result(
    *,
    action: str,
    status: str,
    previous_message_id: str,
    item: dict[str, Any],
    fallback_folder_id: str = "",
) -> EmailActionResult:
    flag = item.get("flag")
    flag_status = _string_value(flag.get("flagStatus")) if isinstance(flag, dict) else ""
    return EmailActionResult(
        action=action,
        status=status,
        message_id=_string_value(item.get("id")) or previous_message_id,
        previous_message_id=previous_message_id,
        folder_id=_string_value(item.get("parentFolderId")) or fallback_folder_id,
        flag_status=flag_status,
    )


def _safety_denial_details(reason: str) -> str | None:
    mapping = {
        "allowlist_denied": "recipient outside domain allowlist",
        "rate_limit_exceeded": "rate limit exceeded",
        "rate_limit_unavailable": "rate limiter unavailable",
        "dialog_cancelled": "send cancelled at confirmation dialog",
        "hash_mismatch": "draft contents changed since the content hash was issued",
    }
    return mapping.get(reason)


def _parse_graph_datetime(value: Any) -> datetime:
    if not isinstance(value, str) or not value:
        return datetime.fromtimestamp(0, tz=UTC)
    return datetime.fromisoformat(value.replace("Z", "+00:00")).astimezone(UTC)


def _should_fallback_to_plain_inbox(error: GraphAPIError) -> bool:
    normalized_message = error.message.lower()
    normalized_code = error.error_code.lower()
    return error.status_code == 400 and (
        "too complex" in normalized_message
        or "inefficientfilter" in normalized_message
        or normalized_code == "inefficientfilter"
    )


def _should_fallback_to_subject_search(error: GraphAPIError) -> bool:
    normalized_message = error.message.lower()
    return error.status_code == 400 and "does not support filtering" in normalized_message


def _should_retry_search_candidate(error: GraphAPIError) -> bool:
    normalized_message = error.message.lower()
    return (
        error.status_code == 400
        and (
            error.error_code.lower() == "badrequest"
            or "an identifier was expected" in normalized_message
            or "search" in normalized_message
            or "parse" in normalized_message
            or "syntax" in normalized_message
        )
    )


def _strip_surrounding_quotes(value: str) -> str:
    stripped = value.strip()
    if len(stripped) >= 2 and stripped[0] == stripped[-1] == '"':
        return stripped[1:-1].strip()
    return stripped


def _is_explicitly_quoted(value: str) -> bool:
    stripped = value.strip()
    return len(stripped) >= 2 and stripped[0] == stripped[-1] == '"'


def _looks_like_advanced_search(value: str) -> bool:
    lowered = value.lower()
    return any(
        token in lowered
        for token in (
            "from:",
            "to:",
            "cc:",
            "bcc:",
            "subject:",
            "hasattachments:",
            "kind:",
            "received:",
            "sent:",
        )
    ) or any(operator in value for operator in (" AND ", " OR ", " NOT "))


def _starts_with_email_subject_prefix(value: str) -> bool:
    normalized = value.strip().lower()
    return (
        normalized.startswith("re:")
        or normalized.startswith("fw:")
        or normalized.startswith("fwd:")
    )


def _looks_like_colon_subject(value: str) -> bool:
    if _starts_with_email_subject_prefix(value):
        return True
    if re.match(r"^[a-z][a-z0-9+.-]*://", value, re.I):
        return False
    if re.search(r"\b\d{1,2}:\d{2}\b", value):
        return False
    return ":" in value


def _unique_values(values: tuple[str, ...]) -> tuple[str, ...]:
    result: list[str] = []
    for value in values:
        if value and value not in result:
            result.append(value)
    return tuple(result)


def _get_link(response: dict[str, Any], key: str) -> str | None:
    value = response.get(key)
    if isinstance(value, str) and value:
        return value
    return None


def _escape_odata_string(value: str) -> str:
    return value.replace("'", "''")


def _message_path(message_id: str) -> str:
    return f"messages/{_path_segment(message_id)}"


def _attachment_path(message_id: str, attachment_id: str) -> str:
    return f"{_message_path(message_id)}/attachments/{_path_segment(attachment_id)}"


def _path_segment(value: str) -> str:
    return quote(value.strip(), safe="")


def _normalize_search_query(value: str) -> str:
    normalized = value.strip().replace('\\"', '"').replace("\\'", "'")
    while len(normalized) >= 2 and normalized[0] == normalized[-1] and normalized[0] in {"'", '"'}:
        normalized = normalized[1:-1].strip()
    return normalized


def _share_link_drive_item_from_item(share_id: str, item: dict[str, Any]) -> ShareLinkDriveItem:
    if not isinstance(item, dict):
        raise GraphAPIError(0, "InvalidDriveItem", "share link lookup did not return an object")
    item_id = _string_value(item.get("id"))
    if not item_id:
        raise GraphAPIError(0, "InvalidDriveItem", "share link lookup did not return an item id")
    parent_reference = item.get("parentReference")
    drive_id = ""
    if isinstance(parent_reference, dict):
        drive_id = _string_value(parent_reference.get("driveId"))
    return ShareLinkDriveItem(
        share_id=share_id,
        drive_id=drive_id,
        item_id=item_id,
        name=_string_value(item.get("name")),
        content_type=_drive_item_content_type(item),
        size=int(item.get("size", 0) or 0),
        web_url=_string_value(item.get("webUrl")),
    )


def _email_attachment_from_drive_item(item: ShareLinkDriveItem) -> EmailAttachment:
    return EmailAttachment(
        id=item.item_id or item.share_id,
        name=item.name,
        content_type=item.content_type,
        size=item.size,
        is_inline=False,
        is_reference=True,
        odata_type="#microsoft.graph.driveItem",
    )


def _drive_item_content_type(item: dict[str, Any]) -> str:
    file_value = item.get("file")
    if not isinstance(file_value, dict):
        return ""
    return _string_value(file_value.get("mimeType"))


def _share_link_permission_error(error: GraphAPIError) -> GraphAPIError:
    if error.status_code != 403:
        return error
    return GraphAPIError(
        403,
        error.error_code,
        (
            "SharePoint/OneDrive share-link reads require Files.Read.All/Sites.Read.All "
            "consent and access to the underlying file; run auth login --share-links"
        ),
    )


@dataclass(frozen=True)
class DeltaSyncResult:
    messages: list[EmailMessage]
    removed_ids: list[str]
    next_link: str | None
    delta_link: str | None


@dataclass(frozen=True)
class DownloadedAttachment:
    attachment_id: str
    name: str
    content_type: str
    size: int
    content: bytes
    is_inline: bool


_FILE_ATTACHMENT_TYPE = "#microsoft.graph.fileAttachment"
_REFERENCE_ATTACHMENT_TYPE = "#microsoft.graph.referenceAttachment"


def _attachment_content_bytes(item: dict[str, Any]) -> bytes | None:
    content_bytes = item.get("contentBytes")
    if not isinstance(content_bytes, str) or not content_bytes:
        return None
    return base64.b64decode(content_bytes)
