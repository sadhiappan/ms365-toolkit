from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import UTC, datetime, timedelta
from pathlib import Path
from typing import TYPE_CHECKING

from ms365_toolkit.cli.read_common import (
    build_mailbox_index,
    build_read_clients,
    build_read_graph_client,
)
from ms365_toolkit.client.calendar import CalendarClient
from ms365_toolkit.client.directory import DirectoryClient
from ms365_toolkit.client.email import EmailClient
from ms365_toolkit.client.teams import TeamsClient
from ms365_toolkit.intelligence.email_triage import TriageResult, triage_email
from ms365_toolkit.intelligence.labels import default_labels_path, read_label_records
from ms365_toolkit.intelligence.morning_brief import morning_brief
from ms365_toolkit.intelligence.thread_classifier import ThreadClassifier, train_thread_classifier
from ms365_toolkit.safety.domains import email_matches_domain_patterns

if TYPE_CHECKING:
    from argparse import Namespace
    from collections.abc import Mapping

    from ms365_toolkit.client.mail_index import IndexedThread
    from ms365_toolkit.config.loader import ToolkitConfig
    from ms365_toolkit.intelligence.labels import ThreadLabelRecord
    from ms365_toolkit.models.calendar import (
        ExtractedMeetingTranscript,
        MeetingAiInsight,
        MeetingNotePoint,
        MeetingTranscript,
    )
    from ms365_toolkit.models.directory import DirectoryPerson, OrgReportNode, OrgTree
    from ms365_toolkit.models.email import (
        DownloadedShareLink,
        EmailAttachment,
        EmailMessage,
        EmailShareLink,
        ExtractedAttachment,
    )
    from ms365_toolkit.models.teams import (
        ExtractedTeamsFile,
        TeamsChat,
        TeamsMessage,
        TeamsMessageAttachment,
        TeamsMessageSearchHit,
        TeamsParticipant,
        TeamsReplyPage,
    )

from ms365_toolkit.models.enums import (
    CHANNEL_MESSAGE_READ_SCOPES,
    DIRECTORY_READ_SCOPES,
    MEETING_AI_INSIGHT_READ_SCOPES,
    MEETING_TRANSCRIPT_READ_SCOPES,
    SHARE_LINK_READ_SCOPES,
    TEAMS_FILE_READ_SCOPES,
)


def read_email_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, _ = build_read_clients(config, args.profile)
    message = email_client.read_email(args.message_id)
    print(f"Subject: {message.subject}")
    print(f"From: {message.sender}")
    print(f"Received: {message.received_at.isoformat()}")
    print(f"Preview: {message.body_preview}")
    print(message.body_content)
    return 0


def list_events_command(args: Namespace, config: ToolkitConfig) -> int:
    _, calendar_client = build_read_clients(config, args.profile)
    start = datetime.now(UTC)
    end = start + timedelta(hours=args.hours)
    events = calendar_client.list_events(start=start, end=end)
    if not events:
        print("No events found.")
        return 0
    for event in events:
        print(f"{event.start.isoformat()} {event.subject} @ {event.location}")
    return 0


def morning_brief_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, calendar_client = build_read_clients(config, args.profile)
    now = datetime.now(UTC)
    emails = email_client.list_inbox(mailbox_filter=None, top=args.top, skip=0)
    events = calendar_client.list_events(start=now, end=now + timedelta(hours=8))
    brief = morning_brief(emails, events, config)
    print(f"Action required: {len(brief.action_required)}")
    print(f"Priority: {len(brief.priority)}")
    print(f"VIP: {len(brief.vip)}")
    print(f"Flagged: {len(brief.flagged)}")
    print(f"FYI: {len(brief.fyi)}")
    print(f"Upcoming events: {len(brief.upcoming_events)}")
    for item in brief.action_required[:3]:
        print(f"ACTION {item.email.sender} {item.email.subject}")
    for item in brief.priority[:3]:
        print(f"PRIORITY {item.email.sender} {item.email.subject}")
    for scored_event in brief.upcoming_events[:3]:
        print(
            f"EVENT {scored_event.event.start.isoformat()} "
            f"{scored_event.event.subject} [{scored_event.score}]"
        )
    return 0


def list_chats_command(args: Namespace, config: ToolkitConfig) -> int:
    chats = _teams_client(config, args.profile).list_chats(top=args.top)
    if not chats:
        print("No chats found.")
        return 0
    for chat in chats:
        _print_chat_summary(chat)
    return 0


def list_chat_messages_command(args: Namespace, config: ToolkitConfig) -> int:
    messages = _teams_client(config, args.profile).list_chat_messages(args.chat_id, top=args.top)
    if not messages:
        print("No messages found.")
        return 0
    for message in messages:
        _print_teams_message(message)
        print("")
    return 0


def read_chat_message_command(args: Namespace, config: ToolkitConfig) -> int:
    message = _teams_client(config, args.profile).get_chat_message(args.chat_id, args.message_id)
    _print_teams_message(message)
    return 0


def search_chat_messages_command(args: Namespace, config: ToolkitConfig) -> int:
    messages = _teams_client(config, args.profile).search_chat_messages(
        args.chat_id,
        args.query,
        top=args.top,
    )
    if not messages:
        print("No messages found.")
        return 0
    for message in messages:
        _print_teams_message(message)
        print("")
    return 0


def search_teams_messages_command(args: Namespace, config: ToolkitConfig) -> int:
    messages = _teams_client(
        config,
        args.profile,
        include_channel_messages=True,
    ).search_teams_messages(
        args.query,
        top=args.top,
    )
    if not messages:
        print("No messages found.")
        return 0
    for message in messages:
        _print_teams_search_hit(message)
        print("")
    return 0


def org_tree_command(args: Namespace, config: ToolkitConfig) -> int:
    tree = _directory_client(config, args.profile).get_org_tree(
        args.query,
        report_depth=args.report_depth,
        max_nodes=args.max_nodes,
    )
    _print_org_tree(tree)
    return 0


def search_chats_command(args: Namespace, config: ToolkitConfig) -> int:
    chats = _teams_client(config, args.profile).search_chats(args.query, top=args.top)
    if not chats:
        print("No chats found.")
        return 0
    for chat in chats:
        _print_chat_summary(chat)
    return 0


def list_teams_command(args: Namespace, config: ToolkitConfig) -> int:
    teams = _teams_client(config, args.profile).list_teams()
    if not teams:
        print("No teams found.")
        return 0
    for team in teams:
        print(f"Team ID: {team.id}")
        print(f"Name: {team.display_name}")
        print("")
    return 0


def list_channels_command(args: Namespace, config: ToolkitConfig) -> int:
    channels = _teams_client(config, args.profile).list_channels(args.team_id)
    if not channels:
        print("No channels found.")
        return 0
    for channel in channels:
        print(f"Channel ID: {channel.id}")
        print(f"Type: {channel.membership_type}")
        print(f"Name: {channel.display_name}")
        print("")
    return 0


def list_channel_messages_command(args: Namespace, config: ToolkitConfig) -> int:
    messages = _teams_client(
        config,
        args.profile,
        include_channel_messages=True,
    ).list_channel_messages(
        args.team_id,
        args.channel_id,
        top=args.top,
    )
    if not messages:
        print("No messages found.")
        return 0
    for message in messages:
        _print_teams_message(message)
        print("")
    return 0


def search_channel_messages_command(args: Namespace, config: ToolkitConfig) -> int:
    messages = _teams_client(
        config,
        args.profile,
        include_channel_messages=True,
    ).search_channel_messages(
        args.team_id,
        args.channel_id,
        args.query,
        top=args.top,
    )
    if not messages:
        print("No messages found.")
        return 0
    for message in messages:
        _print_teams_message(message)
        print("")
    return 0


def read_channel_message_command(args: Namespace, config: ToolkitConfig) -> int:
    message = _teams_client(
        config,
        args.profile,
        include_channel_messages=True,
    ).get_channel_message(
        args.team_id,
        args.channel_id,
        args.message_id,
    )
    _print_teams_message(message)
    return 0


def list_channel_replies_command(args: Namespace, config: ToolkitConfig) -> int:
    reply_page = _teams_client(
        config,
        args.profile,
        include_channel_messages=True,
    ).list_channel_replies(
        args.team_id,
        args.channel_id,
        args.message_id,
        top=args.top,
    )
    if not reply_page.replies:
        print("No replies found.")
        return 0
    _print_reply_page(reply_page)
    return 0


def read_channel_thread_command(args: Namespace, config: ToolkitConfig) -> int:
    thread = _teams_client(
        config,
        args.profile,
        include_channel_messages=True,
    ).read_channel_thread(
        args.team_id,
        args.channel_id,
        args.message_id,
        replies_top=args.top,
    )
    _print_teams_message(thread.root_message)
    print("")
    print("Replies:")
    if not thread.replies:
        print("No replies found.")
    else:
        _print_reply_messages(thread.replies)
    if thread.has_more_replies:
        print("")
        print("More replies available.")
    return 0


def search_emails_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, _ = build_read_clients(config, args.profile)
    mailbox_filter = None if args.filter == "all" else args.filter
    messages = email_client.search_emails(
        args.query,
        mailbox_filter=mailbox_filter,
        top=args.top,
        summary_only=True,
    )
    if not messages:
        print("No messages found.")
        return 0
    for message in messages:
        print(
            f"{message.received_at.isoformat()} {message.id} "
            f"{message.conversation_id} {message.sender} {message.subject}"
        )
    return 0


def list_email_attachments_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, _ = build_read_clients(config, args.profile)
    attachments = email_client.list_attachments(
        args.message_id,
        include_inline=args.include_inline,
    )
    if not attachments:
        print("No downloadable attachments found.")
        return 0
    for index, attachment in enumerate(attachments):
        if index:
            print("")
        _print_email_attachment(attachment)
    return 0


def read_email_attachment_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, _ = build_read_clients(config, args.profile)
    extracted = email_client.read_attachment_text(
        args.message_id,
        args.attachment_id,
        max_chars=args.max_chars,
    )
    _print_extracted_attachment(extracted)
    return 0


def list_email_share_links_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, _ = build_read_clients(config, args.profile)
    links = email_client.list_email_share_links(args.message_id)
    if not links:
        print("No SharePoint/OneDrive share links found.")
        return 0
    for index, link in enumerate(links):
        if index:
            print("")
        _print_email_share_link(link)
    return 0


def download_share_link_command(args: Namespace, config: ToolkitConfig) -> int:
    client = _share_link_client(config, args.profile)
    downloaded = client.download_share_link(args.url)
    output_path = _share_download_path(
        dest_path=_namespace_value(args, "dest_path"),
        output_dir=Path(args.output_dir),
        name=downloaded.drive_item.name,
        share_id=downloaded.drive_item.item_id or downloaded.drive_item.share_id,
    )
    output_path.write_bytes(downloaded.content)
    print(f"Saved {downloaded.drive_item.name or downloaded.drive_item.item_id} -> {output_path}")
    text_path, warning = _write_share_link_text(
        client,
        downloaded,
        output_path,
        max_chars=args.max_chars,
    )
    if text_path is not None:
        print(f"Extracted text -> {text_path}")
    if warning is not None:
        print(f"Text extraction skipped: {warning}")
    return 0


def download_email_share_links_command(args: Namespace, config: ToolkitConfig) -> int:
    client = _share_link_client(config, args.profile)
    links = client.list_email_share_links(args.message_id)
    if not links:
        print("No SharePoint/OneDrive share links found.")
        return 0
    output_dir = Path(args.output_dir)
    seen_items: set[str] = set()
    skipped_duplicates = 0
    saved_count = 0
    for link in links:
        drive_item = client.resolve_share_link(link.url)
        item_key = drive_item.item_id or drive_item.share_id
        if item_key in seen_items:
            skipped_duplicates += 1
            continue
        seen_items.add(item_key)
        downloaded = client.download_resolved_share_link(link.url, drive_item)
        output_path = _share_download_path(
            dest_path=None,
            output_dir=output_dir,
            name=downloaded.drive_item.name or link.filename,
            share_id=item_key,
        )
        output_path.write_bytes(downloaded.content)
        saved_count += 1
        print(f"Saved {downloaded.drive_item.name or link.filename} -> {output_path}")
        text_path, warning = _write_share_link_text(
            client,
            downloaded,
            output_path,
            max_chars=args.max_chars,
        )
        if text_path is not None:
            print(f"Extracted text -> {text_path}")
        if warning is not None:
            print(f"Text extraction skipped: {warning}")
    print(f"Downloaded: {saved_count}")
    print(f"Skipped duplicates: {skipped_duplicates}")
    return 0


def list_teams_message_files_command(args: Namespace, config: ToolkitConfig) -> int:
    attachments = _teams_client(
        config,
        args.profile,
        include_channel_messages=bool(args.team_id),
    ).list_message_attachments(
        message_id=args.message_id,
        **_teams_message_locator(args),
    )
    if not attachments:
        print("No downloadable Teams files found.")
        return 0
    for index, attachment in enumerate(attachments):
        if index:
            print("")
        _print_teams_attachment(attachment)
    return 0


def read_teams_message_file_command(args: Namespace, config: ToolkitConfig) -> int:
    extracted = _teams_client(
        config,
        args.profile,
        include_channel_messages=bool(args.team_id),
        include_files=True,
    ).read_message_attachment_text(
        message_id=args.message_id,
        attachment_id=args.attachment_id,
        max_chars=args.max_chars,
        **_teams_message_locator(args),
    )
    _print_extracted_teams_file(extracted)
    return 0


def download_teams_message_files_command(args: Namespace, config: ToolkitConfig) -> int:
    client = _teams_client(
        config,
        args.profile,
        include_channel_messages=bool(args.team_id),
        include_files=True,
    )
    selected_ids = {item.strip() for item in args.attachment_id or [] if item.strip()}
    selected_extensions = _normalized_extensions(args.extensions or [])
    attachments = client.list_message_attachments(
        message_id=args.message_id,
        **_teams_message_locator(args),
    )
    attachments = [
        attachment
        for attachment in attachments
        if _downloaded_attachment_matches(
            attachment.name,
            attachment.id,
            selected_ids=selected_ids,
            selected_extensions=selected_extensions,
        )
    ]
    if not attachments:
        print("No downloadable Teams files found.")
        return 0
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    for attachment in attachments:
        downloaded = client.download_message_attachment(
            message_id=args.message_id,
            attachment_id=attachment.id,
            **_teams_message_locator(args),
        )
        output_path = _unique_attachment_path(output_dir, downloaded.name, downloaded.attachment_id)
        output_path.write_bytes(downloaded.content)
        print(f"Saved {downloaded.name or downloaded.attachment_id} -> {output_path}")
    return 0


def list_meeting_transcripts_command(args: Namespace, config: ToolkitConfig) -> int:
    transcripts = _calendar_client(
        config,
        args.profile,
        include_meeting_transcripts=True,
    ).list_meeting_transcripts(
        event_id=_namespace_value(args, "event_id"),
        join_web_url=_namespace_value(args, "join_web_url"),
        online_meeting_id=_namespace_value(args, "online_meeting_id"),
        top=args.top,
    )
    if not transcripts:
        print("No meeting transcripts found.")
        return 0
    for index, transcript in enumerate(transcripts):
        if index:
            print("")
        _print_meeting_transcript(transcript)
    return 0


def read_meeting_transcript_command(args: Namespace, config: ToolkitConfig) -> int:
    extracted = _calendar_client(
        config,
        args.profile,
        include_meeting_transcripts=True,
    ).read_meeting_transcript(
        event_id=_namespace_value(args, "event_id"),
        join_web_url=_namespace_value(args, "join_web_url"),
        online_meeting_id=_namespace_value(args, "online_meeting_id"),
        transcript_id=_namespace_value(args, "transcript_id"),
        max_chars=args.max_chars,
    )
    _print_extracted_meeting_transcript(extracted)
    return 0


def read_meeting_notes_command(args: Namespace, config: ToolkitConfig) -> int:
    insight = _calendar_client(
        config,
        args.profile,
        include_meeting_notes=True,
    ).read_meeting_ai_insight(
        event_id=_namespace_value(args, "event_id"),
        join_web_url=_namespace_value(args, "join_web_url"),
        online_meeting_id=_namespace_value(args, "online_meeting_id"),
        ai_insight_id=_namespace_value(args, "ai_insight_id"),
    )
    _print_meeting_ai_insight(insight)
    return 0


def download_email_attachments_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, _ = build_read_clients(config, args.profile)
    selected_ids = {item.strip() for item in args.attachment_id or [] if item.strip()}
    selected_extensions = _normalized_extensions(args.extensions or [])
    attachments = email_client.download_attachments(
        args.message_id,
        include_inline=args.include_inline,
    )
    attachments = [
        attachment
        for attachment in attachments
        if _downloaded_attachment_matches(
            attachment.name,
            attachment.attachment_id,
            selected_ids=selected_ids,
            selected_extensions=selected_extensions,
        )
    ]
    if not attachments:
        print("No downloadable attachments found.")
        return 0
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    for attachment in attachments:
        output_path = _unique_attachment_path(output_dir, attachment.name, attachment.attachment_id)
        output_path.write_bytes(attachment.content)
        print(f"Saved {attachment.name or attachment.attachment_id} -> {output_path}")
    return 0


def sync_mail_index_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, _ = build_read_clients(config, args.profile)
    index = build_mailbox_index(args.profile)
    changed_count = index.sync(email_client, batch_size=args.batch_size, max_pages=args.max_pages)
    print(f"Indexed {changed_count} message changes into {index.path}")
    return 0


def search_local_mail_index_command(args: Namespace, config: ToolkitConfig) -> int:
    index = build_mailbox_index(args.profile)
    results = index.search(args.query, limit=args.top)
    if not results:
        print("No indexed messages found.")
        return 0
    for item in results:
        print(
            f"{item.received_at} {item.message_id} "
            f"{item.conversation_id} {item.sender} {item.subject}"
        )
    return 0


def triage_inbox_command(args: Namespace, config: ToolkitConfig) -> int:
    email_client, _ = build_read_clients(config, args.profile)
    index = build_mailbox_index(args.profile)
    if args.sync_index:
        index.sync(email_client, batch_size=args.top, max_pages=args.max_pages)
    threads = index.recent_threads(limit=args.top)
    triaged_threads = _triage_threads(threads, email_client, config, args.profile)
    if not triaged_threads:
        print("No messages found.")
        return 0
    for rank, item in enumerate(triaged_threads[: args.limit], start=1):
        triage = item.triage
        print(f"{rank}. {triage.email.subject}")
        print(f"   From: {triage.email.sender}")
        print(f"   Received: {triage.email.received_at.isoformat()}")
        print(f"   Message ID: {triage.email.id}")
        print(f"   Conversation ID: {triage.email.conversation_id}")
        print(f"   Sender type: {item.sender_type}")
        print(
            "   Classification: "
            f"{item.thread_class} ({item.prediction_source}, {item.prediction_confidence:.2f})"
        )
        if item.cluster_size > 1:
            print(f"   Similar threads: {item.cluster_size}")
        print(f"   Why it matters: {_why_it_matters(item)}")
        print(f"   Likely action: {_likely_action(item)}")
        print(f"   Preview: {_preview(triage.email.body_content)}")
    return 0


def _triage_threads(
    threads: list[IndexedThread],
    email_client: EmailClient,
    config: ToolkitConfig,
    profile: str,
) -> list[ThreadTriage]:
    labels_path = default_labels_path(profile)
    labeled_records = read_label_records(labels_path)
    classifier = train_thread_classifier(labeled_records)
    labels_by_thread = {
        record.thread_id: record
        for record in labeled_records
        if record.labels is not None
    }
    triaged: list[ThreadTriage] = []
    for thread in threads:
        full_message = email_client.read_email(thread.latest_message_id)
        triage = triage_email(full_message, config)
        sender_type = _sender_type(full_message.sender, config)
        thread_class, prediction_confidence, prediction_source = _classify_labeled_thread(
            thread_id=thread.conversation_id,
            triage=triage,
            sender_type=sender_type,
            labels_by_thread=labels_by_thread,
            classifier=classifier,
        )
        triaged.append(
            ThreadTriage(
                triage=triage,
                sender_type=sender_type,
                cluster_key=_cluster_key(full_message),
                cluster_size=1,
                thread_class=thread_class,
                prediction_confidence=prediction_confidence,
                prediction_source=prediction_source,
            )
        )
    clustered = _cluster_threads(triaged)
    clustered.sort(key=_triage_sort_key, reverse=True)
    return clustered


def _teams_client(
    config: ToolkitConfig,
    profile: str,
    *,
    include_channel_messages: bool = False,
    include_files: bool = False,
) -> TeamsClient:
    graph = build_read_graph_client(config, profile)
    if not include_channel_messages:
        files_graph = (
            build_read_graph_client(config, profile, extra_scopes=TEAMS_FILE_READ_SCOPES)
            if include_files
            else graph
        )
        return TeamsClient(graph, files_graph=files_graph)
    channel_graph = build_read_graph_client(
        config,
        profile,
        extra_scopes=CHANNEL_MESSAGE_READ_SCOPES,
    )
    files_graph = (
        build_read_graph_client(config, profile, extra_scopes=TEAMS_FILE_READ_SCOPES)
        if include_files
        else graph
    )
    return TeamsClient(graph, channel_graph=channel_graph, files_graph=files_graph)


def _share_link_client(config: ToolkitConfig, profile: str) -> EmailClient:
    return EmailClient(
        build_read_graph_client(config, profile, extra_scopes=SHARE_LINK_READ_SCOPES)
    )


def _directory_client(config: ToolkitConfig, profile: str) -> DirectoryClient:
    return DirectoryClient(
        build_read_graph_client(config, profile, extra_scopes=DIRECTORY_READ_SCOPES)
    )


def _calendar_client(
    config: ToolkitConfig,
    profile: str,
    *,
    include_meeting_transcripts: bool = False,
    include_meeting_notes: bool = False,
) -> CalendarClient:
    online_meeting_graph = None
    if include_meeting_transcripts:
        online_meeting_graph = build_read_graph_client(
            config,
            profile,
            extra_scopes=MEETING_TRANSCRIPT_READ_SCOPES,
        )
    elif include_meeting_notes:
        online_meeting_graph = build_read_graph_client(
            config,
            profile,
            extra_scopes=MEETING_AI_INSIGHT_READ_SCOPES,
        )
    ai_insights_graph = (
        build_read_graph_client(
            config,
            profile,
            extra_scopes=MEETING_AI_INSIGHT_READ_SCOPES,
        )
        if include_meeting_notes
        else None
    )
    return CalendarClient(
        build_read_graph_client(config, profile),
        online_meeting_graph=online_meeting_graph,
        transcript_graph=online_meeting_graph,
        ai_insights_graph=ai_insights_graph,
    )


def _teams_message_locator(args: Namespace) -> dict[str, str]:
    chat_id = _namespace_value(args, "chat_id")
    team_id = _namespace_value(args, "team_id")
    channel_id = _namespace_value(args, "channel_id")
    if chat_id is not None:
        if team_id is not None or channel_id is not None:
            raise ValueError("provide --chat-id or both --team-id and --channel-id, not both")
        return {"chat_id": chat_id}
    if team_id is None or channel_id is None:
        raise ValueError("provide --chat-id or both --team-id and --channel-id")
    return {"team_id": team_id, "channel_id": channel_id}


def _namespace_value(args: Namespace, name: str) -> str | None:
    value = getattr(args, name, None)
    if not isinstance(value, str):
        return None
    normalized = value.strip()
    return normalized or None


def _print_teams_message(message: TeamsMessage) -> None:
    print(f"ID: {message.id}")
    print(f"Created: {_format_datetime(message.created_at)}")
    print(f"From: {_teams_sender_label(message)}")
    if message.chat_id:
        print(f"Chat ID: {message.chat_id}")
    if message.team_id:
        print(f"Team ID: {message.team_id}")
    if message.channel_id:
        print(f"Channel ID: {message.channel_id}")
    if message.summary:
        print(f"Summary: {message.summary}")
    if message.message_type:
        print(f"Type: {message.message_type}")
    if message.importance:
        print(f"Importance: {message.importance}")
    if message.reply_count:
        print(f"Replies: {message.reply_count}")
    if message.attachments:
        print("Attachments:")
        for attachment in message.attachments:
            print(f" - {attachment.name or attachment.id} [{attachment.content_type or 'unknown'}]")
    body = message.body_content or "(no message body)"
    print("Body:")
    print(body)


def _print_teams_search_hit(hit: TeamsMessageSearchHit) -> None:
    print(f"ID: {hit.id}")
    print(f"Source: {hit.location_kind}")
    print(f"Created: {_format_datetime(hit.created_at)}")
    print(f"From: {_teams_search_sender_label(hit)}")
    if hit.chat_id:
        print(f"Chat ID: {hit.chat_id}")
    if hit.team_id:
        print(f"Team ID: {hit.team_id}")
    if hit.channel_id:
        print(f"Channel ID: {hit.channel_id}")
    print(f"Summary: {hit.summary or '(no summary)'}")
    if hit.web_url:
        print(f"Web URL: {hit.web_url}")


def _teams_sender_label(message: TeamsMessage) -> str:
    sender = message.sender.display_name or message.sender.email
    if sender:
        return sender
    if message.sender.kind and message.sender.kind != "unknown":
        return f"(system: {message.sender.kind})"
    return "(system)"


def _teams_search_sender_label(hit: TeamsMessageSearchHit) -> str:
    return hit.sender_name or hit.sender_email or "(unknown)"


def _format_datetime(value: datetime | None) -> str:
    if value is None:
        return "(unknown)"
    return value.isoformat()


def _print_chat_summary(chat: TeamsChat) -> None:
    print(f"Chat ID: {chat.id}")
    print(f"Type: {chat.chat_type}")
    print(f"Label: {chat.display_label}")
    if chat.topic:
        print(f"Topic: {chat.topic}")
    if chat.chat_type == "oneOnOne" and chat.other_participants:
        participants = ", ".join(_participant_line(item) for item in chat.other_participants)
        print(f"Participants: {participants}")
    print(f"Last Updated: {_format_datetime(chat.last_updated_at)}")
    print("")


def _participant_line(participant: TeamsParticipant) -> str:
    if participant.display_name and participant.email:
        return f"{participant.display_name} <{participant.email}>"
    return (
        participant.display_name
        or participant.email
        or participant.user_id
        or "(unknown participant)"
    )


def _print_reply_page(page: TeamsReplyPage, *, include_heading: bool = False) -> None:
    if include_heading:
        print("Replies:")
    _print_reply_messages(page.replies)
    if page.has_more_replies:
        print("")
        print("More replies available.")


def _print_reply_messages(replies: tuple[TeamsMessage, ...]) -> None:
    for index, reply in enumerate(replies):
        if index:
            print("")
        _print_teams_message(reply)


def _print_email_attachment(attachment: EmailAttachment) -> None:
    print(f"Attachment ID: {attachment.id}")
    print(f"Name: {attachment.name or '(unnamed attachment)'}")
    print(f"Content Type: {attachment.content_type or '(unknown)'}")
    print(f"Size: {attachment.size}")
    print(f"Inline: {'yes' if attachment.is_inline else 'no'}")


def _print_extracted_attachment(result: ExtractedAttachment) -> None:
    _print_email_attachment(result.attachment)
    print(f"Format: {result.format}")
    if result.is_truncated:
        print("Truncated: yes")
    for warning in result.warnings:
        print(f"Warning: {warning}")
    print("Text:")
    print(result.text_content or "(no extractable text)")


def _print_email_share_link(link: EmailShareLink) -> None:
    print(f"Name: {link.filename or '(unknown filename)'}")
    print(f"Host: {link.host}")
    if link.source_text:
        print(f"Source Text: {link.source_text}")
    print(f"URL: {link.url}")


def _print_teams_attachment(attachment: TeamsMessageAttachment) -> None:
    print(f"Attachment ID: {attachment.id}")
    print(f"Name: {attachment.name or '(unnamed attachment)'}")
    print(f"Content Type: {attachment.content_type or '(unknown)'}")
    if attachment.content_url:
        print(f"Content URL: {attachment.content_url}")


def _print_extracted_teams_file(result: ExtractedTeamsFile) -> None:
    _print_teams_attachment(result.attachment)
    print(f"Format: {result.format}")
    if result.is_truncated:
        print("Truncated: yes")
    for warning in result.warnings:
        print(f"Warning: {warning}")
    print("Text:")
    print(result.text_content or "(no extractable text)")


def _print_meeting_transcript(transcript: MeetingTranscript) -> None:
    print(f"Transcript ID: {transcript.id}")
    print(f"Meeting ID: {transcript.meeting_id}")
    print(f"Created: {transcript.created_at.isoformat()}")
    print(f"Ended: {transcript.end_at.isoformat()}")
    if transcript.organizer_display_name or transcript.organizer_user_id:
        organizer = transcript.organizer_display_name or transcript.organizer_user_id
        print(f"Organizer: {organizer}")


def _print_extracted_meeting_transcript(result: ExtractedMeetingTranscript) -> None:
    _print_meeting_transcript(result.transcript)
    print(f"Format: {result.format}")
    if result.is_truncated:
        print("Truncated: yes")
    for warning in result.warnings:
        print(f"Warning: {warning}")
    print("Transcript:")
    if result.segments:
        for index, segment in enumerate(result.segments):
            if index:
                print()
            speaker = segment.speaker or "Unknown speaker"
            print(f"**{speaker}** [{segment.start}]")
            print(segment.text)
        return
    print(result.text_content or "(no extractable transcript text)")


def _print_org_tree(tree: OrgTree) -> None:
    if tree.ambiguous_candidates:
        print("Ambiguous directory query. Candidates:")
        for candidate in tree.ambiguous_candidates:
            _print_directory_person(candidate, prefix="- ")
        return
    if tree.person is None:
        print("No directory person found.")
        return
    print("Person:")
    _print_directory_person(tree.person)
    if tree.managers:
        print("")
        print("Managers:")
        for index, manager in enumerate(tree.managers, start=1):
            _print_directory_person(manager, prefix=f"{index}. ")
    if tree.direct_reports:
        print("")
        print("Direct reports:")
        for report in tree.direct_reports:
            _print_org_report_node(report, indent=0)
    for warning in tree.warnings:
        print(f"Warning: {warning}")


def _print_org_report_node(node: OrgReportNode, *, indent: int) -> None:
    _print_directory_person(node.person, prefix=f"{'  ' * indent}- ")
    for child in node.direct_reports:
        _print_org_report_node(child, indent=indent + 1)


def _print_directory_person(person: DirectoryPerson, *, prefix: str = "") -> None:
    identity = person.mail or person.user_principal_name or person.id
    title = f" - {person.job_title}" if person.job_title else ""
    department = f", {person.department}" if person.department else ""
    print(f"{prefix}{person.display_name or identity} <{identity}>{title}{department}")


def _print_meeting_ai_insight(insight: MeetingAiInsight) -> None:
    print(f"Insight ID: {insight.id}")
    print(f"Created: {insight.created_at.isoformat()}")
    if insight.meeting_notes:
        print("Meeting Notes:")
        for note in insight.meeting_notes:
            _print_meeting_note(note, indent="  ")
    if insight.action_items:
        print("Action Items:")
        for action in insight.action_items:
            owner = f" ({action.owner_display_name})" if action.owner_display_name else ""
            print(f"  - {action.title or action.text}{owner}")
            if action.title and action.text:
                print(f"    {action.text}")
    if insight.mention_events:
        print("Mentions:")
        for event in insight.mention_events:
            speaker = event.speaker_name or event.speaker_user_id or "(unknown)"
            print(f"  - {event.event_at.isoformat()} {speaker}: {event.transcript_utterance}")


def _print_meeting_note(note: MeetingNotePoint, *, indent: str) -> None:
    title = note.title or "(untitled)"
    print(f"{indent}- {title}")
    if note.text:
        print(f"{indent}  {note.text}")
    for subpoint in note.subpoints:
        _print_meeting_note(subpoint, indent=f"{indent}  ")


def _triage_sort_key(result: ThreadTriage) -> tuple[int, int, float, int, int, int, float]:
    triage = result.triage
    class_weight = {
        "approval_request": 5,
        "decision_request": 4,
        "incident_or_risk": 4,
        "contract_or_renewal": 3,
        "strategic_update": 2,
        "status_update": 1,
        "fyi_noise": 0,
    }[result.thread_class]
    importance_weight = {"high": 2, "normal": 1, "low": 0}.get(triage.email.importance, 1)
    sender_weight = _sender_weight(result.sender_type)
    source_weight = {"manual": 2, "model": 1, "heuristic": 0}[result.prediction_source]
    cluster_weight = min(result.cluster_size, 3)
    timestamp = triage.email.received_at.timestamp()
    return (
        class_weight,
        source_weight,
        result.prediction_confidence,
        sender_weight,
        importance_weight,
        cluster_weight,
        timestamp,
    )


def _sender_weight(sender_type: str) -> int:
    if sender_type == "human_internal":
        return 2
    if sender_type == "human_external":
        return 1
    if sender_type == "automated_internal":
        return -1
    if sender_type == "automated_external":
        return -1
    return 0


def _why_it_matters(result: ThreadTriage) -> str:
    triage = result.triage
    reasons = {
        "approval_request": "explicit ask for approval or action",
        "decision_request": "needs direction or decision from stakeholders",
        "incident_or_risk": "active issue, escalation, or business risk signal",
        "contract_or_renewal": "commercial or renewal-related thread",
        "strategic_update": "strategic/internal update worth reading",
        "status_update": "internal status update for awareness",
        "fyi_noise": "likely informational or automated noise",
    }
    extra: list[str] = []
    if result.sender_type == "human_internal":
        extra.append("internal human sender")
    if result.sender_type.startswith("automated") and result.cluster_size > 1:
        extra.append("repeated automated issue cluster")
    if triage.email.is_flagged:
        extra.append("flagged")
    return "; ".join([reasons[result.thread_class], *extra])


def _likely_action(result: ThreadTriage) -> str:
    actions = {
        "approval_request": "Review and approve or reassign the request",
        "decision_request": "Reply with a decision, direction, or next step",
        "incident_or_risk": "Assess urgency and determine whether intervention is needed",
        "contract_or_renewal": "Decide on renewal timing, owner, and budget",
        "strategic_update": "Read and decide whether a response or follow-up is needed",
        "status_update": "Read for situational awareness only",
        "fyi_noise": "Monitor only unless it becomes persistent or business-impacting",
    }
    return actions[result.thread_class]


def _preview(body_content: str) -> str:
    plain = re.sub(r"</?untrusted-email-content>", "", body_content)
    normalized = " ".join(plain.split())
    return normalized[:180]


def _sender_type(sender: str, config: ToolkitConfig) -> str:
    normalized = sender.lower()
    automated_markers = ("no-reply", "noreply", "alerts@", "automatic", "digest", "bot")
    if _is_internal_sender(normalized, config):
        if any(marker in normalized for marker in automated_markers):
            return "automated_internal"
        return "human_internal"
    if any(marker in normalized for marker in automated_markers):
        return "automated_external"
    return "human_external"


def _is_internal_sender(sender: str, config: ToolkitConfig) -> bool:
    if "@" not in sender:
        return False
    sender_domain = sender.rsplit("@", 1)[1]
    if config.user.user_principal_name and "@" in config.user.user_principal_name:
        own_domain = config.user.user_principal_name.strip().lower().rsplit("@", 1)[1]
        if sender_domain == own_domain:
            return True
    return email_matches_domain_patterns(sender, config.safety.domain_allowlist)


def _cluster_key(email: EmailMessage) -> str:
    text = f"{email.subject}\n{email.body_content}".lower()
    if "invoice" in text and "approval" in text:
        return "invoice-approval"
    if "payment authorization failures" in text:
        return "payment-authorization-failures"
    subject = re.sub(r"^(re|fw|fwd):\s*", "", email.subject.lower()).strip()
    subject = re.sub(r"\b\d+\b", "", subject)
    subject = re.sub(r"\s+", " ", subject)
    return subject


def _cluster_threads(items: list[ThreadTriage]) -> list[ThreadTriage]:
    clusters: dict[str, list[ThreadTriage]] = {}
    for item in items:
        clusters.setdefault(item.cluster_key, []).append(item)

    clustered: list[ThreadTriage] = []
    for values in clusters.values():
        values.sort(key=lambda item: item.triage.email.received_at, reverse=True)
        head = values[0]
        clustered.append(
            ThreadTriage(
                triage=head.triage,
                sender_type=head.sender_type,
                cluster_key=head.cluster_key,
                cluster_size=len(values),
                thread_class=head.thread_class,
                prediction_confidence=head.prediction_confidence,
                prediction_source=head.prediction_source,
            )
        )
    return clustered


def _classify_labeled_thread(
    *,
    thread_id: str,
    triage: TriageResult,
    sender_type: str,
    labels_by_thread: Mapping[str, ThreadLabelRecord],
    classifier: ThreadClassifier | None,
) -> tuple[str, float, str]:
    labeled_record = labels_by_thread.get(thread_id)
    if labeled_record is not None:
        labels = labeled_record.labels
        if labels is not None:
            return labels.thread_class, 1.0, "manual"
    if classifier is not None:
        prediction = classifier.predict(
            subject=triage.email.subject,
            sender=triage.email.sender,
            sender_type=sender_type,
            body_preview=triage.email.body_preview,
            body_content=triage.email.body_content,
        )
        adjusted_class = _adjust_model_prediction(triage, prediction.thread_class)
        adjusted_confidence = prediction.confidence
        if adjusted_class != prediction.thread_class:
            adjusted_confidence = min(adjusted_confidence, 0.49)
        if adjusted_confidence >= 0.45:
            return adjusted_class, adjusted_confidence, "model"
    return _classify_thread(triage, sender_type), 0.5, "heuristic"


def _adjust_model_prediction(triage: TriageResult, predicted_class: str) -> str:
    if predicted_class != "approval_request":
        return predicted_class
    text = (
        f"{triage.email.subject}\n"
        f"{triage.email.body_preview}\n"
        f"{triage.email.body_content}"
    ).lower()
    if any(
        pattern in text
        for pattern in (
            "shared with you",
            "invited you to edit",
            "messages in quarantine",
            "review these messages",
        )
    ):
        return "status_update"
    if any(
        pattern in text
        for pattern in (
            "subscription will renew",
            "will automatically renew",
            "renew soon",
        )
    ):
        return "contract_or_renewal"
    return predicted_class


def _classify_thread(triage: TriageResult, sender_type: str) -> str:
    text = f"{triage.email.subject}\n{triage.email.body_content}".lower()
    subject = triage.email.subject.lower()

    if any(keyword in text for keyword in ("approve", "approval pending", "approval needed")):
        return "approval_request"
    if "$ request" in text or "please share your thoughts" in text:
        return "decision_request"
    if any(keyword in text for keyword in ("urgent", "incident", "escalation", "failure", "alert")):
        return "incident_or_risk"
    if any(keyword in text for keyword in ("renew", "subscription", "contract", "agreement")):
        return "contract_or_renewal"
    if any(
        keyword in subject
        for keyword in ("update", "report", "digest", "reminder", "automatic reply")
    ):
        return "status_update"
    if any(keyword in text for keyword in ("strategic", "operating model", "data separation")):
        return "strategic_update"
    if sender_type.startswith("automated"):
        return "fyi_noise"
    return "status_update"


def _unique_attachment_path(output_dir: Path, name: str, attachment_id: str) -> Path:
    candidate = output_dir / _safe_attachment_name(name, attachment_id)
    return _unique_file_path(candidate)


def _unique_file_path(candidate: Path) -> Path:
    if not candidate.exists():
        return candidate
    stem = candidate.stem
    suffix = candidate.suffix
    index = 1
    while True:
        deduped = candidate.with_name(f"{stem}-{index}{suffix}")
        if not deduped.exists():
            return deduped
        index += 1


def _safe_attachment_name(name: str, attachment_id: str) -> str:
    filename = Path(name).name
    if filename in {"", ".", ".."}:
        return f"attachment-{attachment_id}"
    return filename


def _normalized_extensions(values: list[str]) -> set[str]:
    normalized: set[str] = set()
    for value in values:
        raw = value.strip().lower()
        if not raw:
            continue
        normalized.add(raw.lstrip("."))
    return normalized


def _downloaded_attachment_matches(
    name: str,
    attachment_id: str,
    *,
    selected_ids: set[str],
    selected_extensions: set[str],
) -> bool:
    if selected_ids and attachment_id not in selected_ids:
        return False
    if not selected_extensions:
        return True
    suffix = Path(name).suffix.lower().lstrip(".")
    return suffix in selected_extensions


def _share_download_path(
    *,
    dest_path: str | None,
    output_dir: Path,
    name: str,
    share_id: str,
) -> Path:
    if dest_path is None:
        output_dir.mkdir(parents=True, exist_ok=True)
        return _unique_attachment_path(output_dir, name, share_id)
    target = Path(dest_path).expanduser()
    if target.exists() and target.is_dir():
        return _unique_attachment_path(target, name, share_id)
    if target.suffix:
        target.parent.mkdir(parents=True, exist_ok=True)
        return _unique_file_path(target)
    target.mkdir(parents=True, exist_ok=True)
    return _unique_attachment_path(target, name, share_id)


def _write_share_link_text(
    client: EmailClient,
    downloaded: DownloadedShareLink,
    output_path: Path,
    *,
    max_chars: int,
) -> tuple[Path | None, str | None]:
    try:
        extracted = client.extract_downloaded_share_link_text(
            downloaded,
            max_chars=max_chars,
        )
    except ValueError as exc:
        return None, str(exc)
    text_path = _unique_file_path(output_path.with_name(f"{output_path.name}.txt"))
    text_path.write_text(extracted.text_content, encoding="utf-8")
    return text_path, None


@dataclass(frozen=True)
class ThreadTriage:
    triage: TriageResult
    sender_type: str
    cluster_key: str
    cluster_size: int
    thread_class: str
    prediction_confidence: float = 0.0
    prediction_source: str = "heuristic"
