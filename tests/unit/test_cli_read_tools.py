from __future__ import annotations

from argparse import Namespace
from datetime import UTC, datetime
from typing import TYPE_CHECKING

from ms365_toolkit.cli.read_tools import (
    ThreadTriage,
    _adjust_model_prediction,
    _classify_labeled_thread,
    _classify_thread,
    _cluster_threads,
    _likely_action,
    _sender_type,
    download_email_attachments_command,
    download_email_share_links_command,
    download_share_link_command,
    download_teams_message_files_command,
    list_channel_messages_command,
    list_channel_replies_command,
    list_channels_command,
    list_chat_messages_command,
    list_chats_command,
    list_email_attachments_command,
    list_email_share_links_command,
    list_events_command,
    list_meeting_transcripts_command,
    list_teams_command,
    list_teams_message_files_command,
    morning_brief_command,
    org_tree_command,
    read_channel_message_command,
    read_channel_thread_command,
    read_chat_message_command,
    read_email_attachment_command,
    read_email_command,
    read_meeting_notes_command,
    read_meeting_transcript_command,
    read_teams_message_file_command,
    search_channel_messages_command,
    search_chat_messages_command,
    search_chats_command,
    search_emails_command,
    search_teams_messages_command,
    triage_inbox_command,
)
from ms365_toolkit.intelligence.calendar_scoring import ScoredEvent
from ms365_toolkit.intelligence.email_triage import TriageResult
from ms365_toolkit.intelligence.labels import ThreadLabelRecord, ThreadLabels
from ms365_toolkit.intelligence.morning_brief import BriefResult
from ms365_toolkit.intelligence.thread_classifier import train_thread_classifier
from ms365_toolkit.models.calendar import (
    Attendee,
    CalendarEvent,
    ExtractedMeetingTranscript,
    MeetingActionItem,
    MeetingAiInsight,
    MeetingMentionEvent,
    MeetingNotePoint,
    MeetingTranscript,
    TranscriptSegment,
)
from ms365_toolkit.models.directory import DirectoryPerson, OrgReportNode, OrgTree
from ms365_toolkit.models.email import (
    DownloadedShareLink,
    EmailAttachment,
    EmailMessage,
    EmailShareLink,
    ExtractedAttachment,
    ShareLinkDriveItem,
)
from ms365_toolkit.models.enums import Badge
from ms365_toolkit.models.teams import (
    ChannelSummary,
    DownloadedTeamsFile,
    ExtractedTeamsFile,
    TeamsChat,
    TeamsMessage,
    TeamsMessageAttachment,
    TeamsMessageSearchHit,
    TeamsParticipant,
    TeamsReplyPage,
    TeamsSender,
    TeamsThread,
    TeamSummary,
)

if TYPE_CHECKING:
    import pytest


def test_read_email_command_prints_message(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeEmailClient(), _FakeCalendarClient()),
    )

    exit_code = read_email_command(Namespace(profile="default", message_id="msg-1"), _config())

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Subject: Hello" in output
    assert "sender@example.com" in output


def test_list_events_command_prints_events(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeEmailClient(), _FakeCalendarClient()),
    )

    exit_code = list_events_command(Namespace(profile="default", hours=8), _config())

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Planning" in output


def test_morning_brief_command_prints_summary(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeEmailClient(), _FakeCalendarClient()),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.morning_brief",
        lambda emails, events, config: BriefResult(
            action_required=(TriageResult(_email(), Badge.PRIORITY, True, "summary"),),
            priority=(),
            vip=(),
            flagged=(),
            fyi=(),
            upcoming_events=(ScoredEvent(_event(), 88, "critical"),),
        ),
    )

    exit_code = morning_brief_command(Namespace(profile="default", top=5), _config())

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Action required: 1" in output
    assert "EVENT" in output


def test_list_chats_command_prints_chat_ids(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = list_chats_command(Namespace(profile="default", top=10), _config())

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Chat ID: chat-1" in output
    assert "Label: Madeline" in output
    assert "Topic: Madeline" in output
    assert "Participants: Madeline <madeline@example.com>" in output


def test_search_chats_command_prints_matching_chat(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = search_chats_command(
        Namespace(profile="default", query="madeline", top=10),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Chat ID: chat-1" in output
    assert "Label: Madeline" in output


def test_list_chat_messages_command_prints_body(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = list_chat_messages_command(
        Namespace(profile="default", chat_id="chat-1", top=10),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Body:" in output
    assert "Hello from Teams" in output


def test_search_chat_messages_command_prints_matching_message(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = search_chat_messages_command(
        Namespace(profile="default", chat_id="chat-1", query="reply", top=10),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "ID: reply-1" in output
    assert "Reply body" in output


def test_search_teams_messages_command_prints_search_hit(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = search_teams_messages_command(
        Namespace(profile="default", query="budget owner", top=10),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "ID: search-hit-1" in output
    assert "Source: channel" in output
    assert "Team ID: team-1" in output
    assert "Channel ID: channel-1" in output
    assert "Summary: ...budget owner..." in output
    assert "Web URL: https://teams.microsoft.com/l/message/1" in output


def test_list_teams_command_prints_team_name(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = list_teams_command(Namespace(profile="default"), _config())

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Team ID: team-1" in output
    assert "Name: Ops" in output


def test_list_channels_command_prints_channel_name(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = list_channels_command(Namespace(profile="default", team_id="team-1"), _config())

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Channel ID: channel-1" in output
    assert "Name: General" in output


def test_list_channel_messages_command_prints_reply_count(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = list_channel_messages_command(
        Namespace(profile="default", team_id="team-1", channel_id="channel-1", top=10),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Replies: 2" in output
    assert "Body:" in output
    assert "Hello from Teams" in output


def test_search_channel_messages_command_prints_matching_message(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = search_channel_messages_command(
        Namespace(
            profile="default",
            team_id="team-1",
            channel_id="channel-1",
            query="hello",
            top=10,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "ID: msg-1" in output
    assert "Hello from Teams" in output


def test_read_chat_message_command_prints_message(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = read_chat_message_command(
        Namespace(profile="default", chat_id="chat-1", message_id="msg-1"),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "ID: msg-1" in output
    assert "Chat ID: chat-1" in output
    assert "Body:" in output


def test_read_channel_message_command_prints_message(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = read_channel_message_command(
        Namespace(
            profile="default",
            team_id="team-1",
            channel_id="channel-1",
            message_id="msg-1",
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "ID: msg-1" in output
    assert "Team ID: team-1" in output
    assert "Channel ID: channel-1" in output
    assert "Replies: 2" in output


def test_list_channel_replies_command_prints_replies(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = list_channel_replies_command(
        Namespace(
            profile="default",
            team_id="team-1",
            channel_id="channel-1",
            message_id="root-1",
            top=10,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "ID: reply-1" in output
    assert "From: Responder" in output
    assert "More replies available." in output


def test_read_channel_thread_command_prints_root_and_replies(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = read_channel_thread_command(
        Namespace(
            profile="default",
            team_id="team-1",
            channel_id="channel-1",
            message_id="root-1",
            top=10,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "ID: msg-1" in output
    assert "Replies:" in output
    assert "ID: reply-1" in output
    assert "More replies available." in output


def test_search_emails_command_prints_message_ids(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeSearchEmailClient(), _FakeCalendarClient()),
    )

    exit_code = search_emails_command(
        Namespace(profile="default", query="invoice", filter="all", top=5),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "msg-1" in output
    assert "conv" in output


def test_download_email_attachments_command_writes_files(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path,
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeAttachmentEmailClient(), _FakeCalendarClient()),
    )

    exit_code = download_email_attachments_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            output_dir=str(tmp_path),
            include_inline=False,
            attachment_id=None,
            extensions=None,
        ),
        _config(),
    )

    assert exit_code == 0
    assert (tmp_path / "report.txt").read_bytes() == b"hello"
    output = capsys.readouterr().out
    assert "report.txt" in output


def test_list_email_attachments_command_prints_metadata(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeAttachmentEmailClient(), _FakeCalendarClient()),
    )

    exit_code = list_email_attachments_command(
        Namespace(profile="default", message_id="msg-1", include_inline=False),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Attachment ID: att-1" in output
    assert "Name: report.txt" in output
    assert "Inline: no" in output


def test_read_email_attachment_command_prints_extracted_text(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeAttachmentEmailClient(), _FakeCalendarClient()),
    )

    exit_code = read_email_attachment_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            attachment_id="att-1",
            max_chars=50_000,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Format: docx" in output
    assert "Quarterly review" in output


def test_list_email_share_links_command_prints_links(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeShareLinkEmailClient(), _FakeCalendarClient()),
    )

    exit_code = list_email_share_links_command(
        Namespace(profile="default", message_id="msg-1"),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Name: Planning Brief.docx" in output
    assert "Host: contoso.sharepoint.com" in output
    assert "URL: https://contoso.sharepoint.com/sites/Finance/Planning%20Brief.docx" in output


def test_download_share_link_command_writes_file_and_text(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path,
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools._share_link_client",
        lambda config, profile: _FakeShareLinkEmailClient(),
    )

    exit_code = download_share_link_command(
        Namespace(
            profile="default",
            url="https://contoso.sharepoint.com/sites/Finance/Planning%20Brief.docx",
            output_dir=str(tmp_path),
            dest_path=None,
            max_chars=50_000,
        ),
        _config(),
    )

    assert exit_code == 0
    assert (tmp_path / "Planning Brief.docx").read_bytes() == b"docx-bytes"
    assert (tmp_path / "Planning Brief.docx.txt").read_text(encoding="utf-8") == (
        "Quarterly review"
    )
    output = capsys.readouterr().out
    assert "Saved Planning Brief.docx" in output
    assert "Extracted text" in output


def test_download_email_share_links_command_dedupes_resolved_items(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path,
) -> None:
    client = _FakeShareLinkEmailClient()
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools._share_link_client",
        lambda config, profile: client,
    )

    exit_code = download_email_share_links_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            output_dir=str(tmp_path),
            max_chars=20_000,
        ),
        _config(),
    )

    assert exit_code == 0
    assert client.download_count == 1
    assert (tmp_path / "Planning Brief.docx").read_bytes() == b"docx-bytes"
    assert (tmp_path / "Planning Brief.docx.txt").read_text(encoding="utf-8") == (
        "Quarterly review"
    )
    output = capsys.readouterr().out
    assert "Downloaded: 1" in output
    assert "Skipped duplicates: 1" in output


def test_list_teams_message_files_command_prints_metadata(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = list_teams_message_files_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            chat_id="chat-1",
            team_id=None,
            channel_id=None,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Attachment ID: teams-att-1" in output
    assert "brief.docx" in output


def test_read_teams_message_file_command_prints_text(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = read_teams_message_file_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            attachment_id="teams-att-1",
            chat_id="chat-1",
            team_id=None,
            channel_id=None,
            max_chars=50_000,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Format: docx" in output
    assert "Quarterly review" in output


def test_download_teams_message_files_command_writes_files(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path,
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.TeamsClient",
        lambda *args, **kwargs: _FakeTeamsClient(),
    )

    exit_code = download_teams_message_files_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            chat_id="chat-1",
            team_id=None,
            channel_id=None,
            output_dir=str(tmp_path),
            attachment_id=None,
            extensions=None,
        ),
        _config(),
    )

    assert exit_code == 0
    assert (tmp_path / "brief.docx").read_bytes() == b"docx"
    output = capsys.readouterr().out
    assert "brief.docx" in output


def test_list_meeting_transcripts_command_prints_transcript_metadata(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.CalendarClient",
        lambda *args, **kwargs: _FakeCalendarClient(),
    )

    exit_code = list_meeting_transcripts_command(
        Namespace(
            profile="default",
            event_id="event-1",
            join_web_url=None,
            online_meeting_id=None,
            top=10,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Transcript ID: transcript-1" in output
    assert "Meeting ID: meeting-1" in output


def test_read_meeting_transcript_command_prints_text(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.CalendarClient",
        lambda *args, **kwargs: _FakeCalendarClient(),
    )

    exit_code = read_meeting_transcript_command(
        Namespace(
            profile="default",
            event_id="event-1",
            join_web_url=None,
            online_meeting_id=None,
            transcript_id=None,
            max_chars=50_000,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Transcript:" in output
    assert "**Speaker One** [00:00:00.000]" in output
    assert "Hello team" in output


def test_org_tree_command_prints_managers_and_reports(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.DirectoryClient",
        lambda graph: _FakeDirectoryClient(),
    )

    exit_code = org_tree_command(
        Namespace(profile="default", query="owner@example.com", report_depth=1, max_nodes=100),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Person:" in output
    assert "Owner <owner@example.com> - Director, Operations" in output
    assert "Managers:" in output
    assert "1. Manager <manager@example.com> - VP, Operations" in output
    assert "Direct reports:" in output
    assert "- Report One <report1@example.com> - Manager, Operations" in output


def test_org_tree_command_prints_ambiguous_candidates(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.DirectoryClient",
        lambda graph: _AmbiguousDirectoryClient(),
    )

    exit_code = org_tree_command(
        Namespace(profile="default", query="Alex", report_depth=1, max_nodes=100),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Ambiguous directory query. Candidates:" in output
    assert "- Alex One <alex1@example.com>" in output


def test_read_meeting_notes_command_prints_notes_and_actions(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_graph_client",
        lambda *args, **kwargs: object(),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.CalendarClient",
        lambda *args, **kwargs: _FakeCalendarClient(),
    )

    exit_code = read_meeting_notes_command(
        Namespace(
            profile="default",
            event_id="event-1",
            join_web_url=None,
            online_meeting_id=None,
            ai_insight_id=None,
        ),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Meeting Notes:" in output
    assert "Launch planning" in output
    assert "Action Items:" in output


def test_download_email_attachments_command_filters_by_id_and_extension(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path,
) -> None:
    class FilteredAttachmentClient(_FakeEmailClient):
        def download_attachments(self, message_id: str, *, include_inline: bool = False):
            from ms365_toolkit.client.email import DownloadedAttachment

            return (
                DownloadedAttachment(
                    attachment_id="att-1",
                    name="brief.docx",
                    content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    size=5,
                    content=b"docx",
                    is_inline=False,
                ),
                DownloadedAttachment(
                    attachment_id="att-2",
                    name="notes.pdf",
                    content_type="application/pdf",
                    size=4,
                    content=b"pdf",
                    is_inline=False,
                ),
            )

    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (FilteredAttachmentClient(), _FakeCalendarClient()),
    )

    exit_code = download_email_attachments_command(
        Namespace(
            profile="default",
            message_id="msg-1",
            output_dir=str(tmp_path),
            include_inline=False,
            attachment_id=["att-2"],
            extensions=["pdf"],
        ),
        _config(),
    )

    assert exit_code == 0
    assert not (tmp_path / "brief.docx").exists()
    assert (tmp_path / "notes.pdf").read_bytes() == b"pdf"
    output = capsys.readouterr().out
    assert "notes.pdf" in output


def test_triage_inbox_command_deduplicates_threads_and_prints_why(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    index = _FakeMailboxIndex()
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_read_clients",
        lambda config, profile: (_FakeTriageEmailClient(), _FakeCalendarClient()),
    )
    monkeypatch.setattr(
        "ms365_toolkit.cli.read_tools.build_mailbox_index",
        lambda profile: index,
    )

    exit_code = triage_inbox_command(
        Namespace(profile="default", top=10, limit=3, sync_index=False, max_pages=5),
        _config(),
    )

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Why it matters:" in output
    assert "Likely action:" in output
    assert output.count("Conversation ID:") == 2
    assert "Classification:" in output


def test_cluster_threads_merges_similar_invoice_alerts() -> None:
    first = ThreadTriage(
        TriageResult(_email(), Badge.EXTERNAL, True, "summary"),
        "automated_external",
        "invoice-approval",
        1,
        "approval_request",
    )
    second_email = EmailMessage(
        **{
            **_email().__dict__,
            "id": "msg-2",
            "conversation_id": "conv-2",
            "subject": (
                "[EXT]Escalation Notice to InvoiceWorks Administrator: "
                "Invoice Approval Needed - 15 Day Alert"
            ),
        }
    )
    second = ThreadTriage(
        TriageResult(second_email, Badge.EXTERNAL, True, "summary"),
        "automated_external",
        "invoice-approval",
        1,
        "approval_request",
    )

    clustered = _cluster_threads([first, second])

    assert len(clustered) == 1
    assert clustered[0].cluster_size == 2


def test_likely_action_downgrades_status_updates() -> None:
    email = EmailMessage(
        **{
            **_email().__dict__,
            "subject": "D&T Strategic Program Update -3/13",
            "body_content": (
                "<untrusted-email-content>Status update with no ask"
                "</untrusted-email-content>"
            ),
        }
    )
    triage = ThreadTriage(
        TriageResult(email, Badge.NONE, False, "summary"),
        "human_internal",
        "d&t strategic program update",
        1,
        "status_update",
    )

    assert _likely_action(triage) == "Read for situational awareness only"


def test_classify_thread_distinguishes_status_update_from_decision_request() -> None:
    status_email = EmailMessage(
        **{
            **_email().__dict__,
            "subject": "D&T Strategic Program Update -3/13",
            "body_content": "<untrusted-email-content>Weekly update only</untrusted-email-content>",
        }
    )
    decision_email = EmailMessage(
        **{
            **_email().__dict__,
            "subject": "Strategic update to the state of the ExampleCo data structure",
            "body_content": (
                "<untrusted-email-content>Please share your thoughts on the future-state "
                "operating model</untrusted-email-content>"
            ),
        }
    )

    assert (
        _classify_thread(TriageResult(status_email, Badge.NONE, False, "summary"), "human_internal")
        == "status_update"
    )
    assert (
        _classify_thread(
            TriageResult(decision_email, Badge.NONE, False, "summary"),
            "human_internal",
        )
        == "decision_request"
    )


def test_sender_type_uses_config_domains() -> None:
    assert _sender_type("teammate@example.com", _config()) == "human_internal"
    assert _sender_type("teammate@alerts.example.com", _config()) == "human_internal"
    assert _sender_type("vendor@outside.com", _config()) == "human_external"


def test_classify_labeled_thread_prefers_manual_label() -> None:
    triage = TriageResult(_email(), Badge.NONE, False, "summary")
    record = ThreadLabelRecord(
        thread_id="conv",
        message_id="msg-1",
        subject="Hello",
        sender="sender@example.com",
        sender_type="human_internal",
        received_at="2026-03-12T00:00:00+00:00",
        body_preview="Preview",
        body_content="Body",
        thread_size=1,
        cluster_size=1,
        labels=ThreadLabels(
            thread_class="decision_request",
            action_needed="yes",
            urgency="high",
            acted_by_you="replied",
            confidence=0.9,
        ),
        notes="",
    )

    result = _classify_labeled_thread(
        thread_id="conv",
        triage=triage,
        sender_type="human_internal",
        labels_by_thread={"conv": record},
        classifier=None,
    )

    assert result == ("decision_request", 1.0, "manual")


def test_classify_labeled_thread_uses_model_when_confident() -> None:
    record = ThreadLabelRecord(
        thread_id="conv-1",
        message_id="msg-1",
        subject="Please approve contract renewal",
        sender="owner@example.com",
        sender_type="human_internal",
        received_at="2026-03-12T00:00:00+00:00",
        body_preview="Approve renewal",
        body_content="Please approve the contract renewal",
        thread_size=1,
        cluster_size=1,
        labels=ThreadLabels(
            thread_class="approval_request",
            action_needed="yes",
            urgency="high",
            acted_by_you="replied",
            confidence=0.9,
        ),
        notes="",
    )
    noise = ThreadLabelRecord(
        thread_id="conv-2",
        message_id="msg-2",
        subject="Daily sales report",
        sender="alerts@example.com",
        sender_type="automated_internal",
        received_at="2026-03-12T00:00:00+00:00",
        body_preview="report",
        body_content="daily report",
        thread_size=1,
        cluster_size=1,
        labels=ThreadLabels(
            thread_class="status_update",
            action_needed="no",
            urgency="low",
            acted_by_you="ignored",
            confidence=0.9,
        ),
        notes="",
    )
    decision = ThreadLabelRecord(
        thread_id="conv-3",
        message_id="msg-3",
        subject="Please share your thoughts",
        sender="peer@example.com",
        sender_type="human_internal",
        received_at="2026-03-12T00:00:00+00:00",
        body_preview="thoughts",
        body_content="Please share your thoughts on this plan",
        thread_size=1,
        cluster_size=1,
        labels=ThreadLabels(
            thread_class="decision_request",
            action_needed="yes",
            urgency="medium",
            acted_by_you="replied",
            confidence=0.9,
        ),
        notes="",
    )
    classifier = train_thread_classifier(
        [record, noise, decision, record, noise, decision, record, noise]
    )
    assert classifier is not None

    email = EmailMessage(
        **{
            **_email().__dict__,
            "conversation_id": "fresh",
            "subject": "Approve vendor contract renewal",
            "body_preview": "Please approve",
            "body_content": "Please approve the vendor contract renewal this week",
        }
    )
    result = _classify_labeled_thread(
        thread_id="fresh",
        triage=TriageResult(email, Badge.NONE, False, "summary"),
        sender_type="human_internal",
        labels_by_thread={},
        classifier=classifier,
    )

    assert result[0] == "approval_request"
    assert result[2] == "model"


def test_adjust_model_prediction_downgrades_shared_file_false_positive() -> None:
    email = EmailMessage(
        **{
            **_email().__dict__,
            "subject": "Avery shared a file with you",
            "body_preview": "invited you to edit a file",
            "body_content": "Avery invited you to edit a file and shared it with you",
        }
    )

    adjusted = _adjust_model_prediction(
        TriageResult(email, Badge.NONE, False, "summary"),
        "approval_request",
    )

    assert adjusted == "status_update"


def test_adjust_model_prediction_maps_renewal_reminder_to_contract() -> None:
    email = EmailMessage(
        **{
            **_email().__dict__,
            "subject": "Your subscription will renew soon",
            "body_preview": "will automatically renew",
            "body_content": "This is a reminder that your subscription will automatically renew",
        }
    )

    adjusted = _adjust_model_prediction(
        TriageResult(email, Badge.NONE, False, "summary"),
        "approval_request",
    )

    assert adjusted == "contract_or_renewal"


class _FakeEmailClient:
    def list_inbox(
        self,
        *,
        mailbox_filter: str | None,
        top: int,
        skip: int,
        summary_only: bool = False,
    ) -> list[EmailMessage]:
        return [_email()]

    def read_email(self, message_id: str) -> EmailMessage:
        return _email()


class _FakeSearchEmailClient(_FakeEmailClient):
    def search_emails(
        self,
        query: str,
        mailbox_filter: str | None = None,
        *,
        top: int = 25,
        summary_only: bool = False,
    ) -> list[EmailMessage]:
        return [_email()]


class _FakeTriageEmailClient(_FakeEmailClient):
    def read_email(self, message_id: str) -> EmailMessage:
        if message_id == "msg-3":
            return EmailMessage(
                **{
                    **_email().__dict__,
                    "id": "msg-3",
                    "conversation_id": "conv-2",
                    "subject": "Contract renewal approval",
                    "body_content": (
                        "<untrusted-email-content>Please approve renewal"
                        "</untrusted-email-content>"
                    ),
                }
            )
        return _email()


class _FakeAttachmentEmailClient(_FakeEmailClient):
    def list_attachments(self, message_id: str, *, include_inline: bool = False):
        return (
            EmailAttachment(
                id="att-1",
                name="report.txt",
                content_type="text/plain",
                size=5,
                is_inline=False,
                is_reference=False,
                odata_type="#microsoft.graph.fileAttachment",
            ),
        )

    def read_attachment_text(
        self,
        message_id: str,
        attachment_id: str,
        *,
        max_chars: int = 50_000,
    ) -> ExtractedAttachment:
        return ExtractedAttachment(
            attachment=EmailAttachment(
                id="att-1",
                name="report.docx",
                content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                size=25,
                is_inline=False,
                is_reference=False,
                odata_type="#microsoft.graph.fileAttachment",
            ),
            format="docx",
            text_content="Quarterly review",
            is_truncated=False,
            warnings=(),
        )

    def download_attachments(self, message_id: str, *, include_inline: bool = False):
        from ms365_toolkit.client.email import DownloadedAttachment

        return (
            DownloadedAttachment(
                attachment_id="att-1",
                name="report.txt",
                content_type="text/plain",
                size=5,
                content=b"hello",
                is_inline=False,
            ),
        )


class _FakeShareLinkEmailClient(_FakeEmailClient):
    url = "https://contoso.sharepoint.com/sites/Finance/Planning%20Brief.docx"

    def __init__(self) -> None:
        self.download_count = 0

    def list_email_share_links(self, message_id: str) -> tuple[EmailShareLink, ...]:
        return (
            EmailShareLink(
                url=self.url,
                filename="Planning Brief.docx",
                host="contoso.sharepoint.com",
                source_text="Planning Brief.docx",
            ),
            EmailShareLink(
                url=f"{self.url}?web=1",
                filename="Planning Brief.docx",
                host="contoso.sharepoint.com",
                source_text="Planning Brief.docx",
            ),
        )

    def resolve_share_link(self, url: str) -> ShareLinkDriveItem:
        return ShareLinkDriveItem(
            share_id="share-1",
            drive_id="drive-1",
            item_id="item-1",
            name="Planning Brief.docx",
            content_type=(
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            ),
            size=9,
            web_url=url,
        )

    def download_share_link(self, url: str) -> DownloadedShareLink:
        return self.download_resolved_share_link(url, self.resolve_share_link(url))

    def download_resolved_share_link(
        self,
        url: str,
        drive_item: ShareLinkDriveItem,
    ) -> DownloadedShareLink:
        self.download_count += 1
        return DownloadedShareLink(
            url=url,
            drive_item=drive_item,
            content=b"docx-bytes",
        )

    def extract_downloaded_share_link_text(
        self,
        downloaded: DownloadedShareLink,
        *,
        max_chars: int = 50_000,
    ) -> ExtractedAttachment:
        return ExtractedAttachment(
            attachment=EmailAttachment(
                id=downloaded.drive_item.item_id,
                name=downloaded.drive_item.name,
                content_type=downloaded.drive_item.content_type,
                size=downloaded.drive_item.size,
                is_inline=False,
                is_reference=True,
                odata_type="#microsoft.graph.driveItem",
            ),
            format="docx",
            text_content="Quarterly review",
            is_truncated=False,
            warnings=(),
        )


class _FakeMailboxIndex:
    def sync(self, email_client: object, *, batch_size: int = 100, max_pages: int = 10) -> int:
        return 0

    def recent_threads(self, *, limit: int = 20) -> list[object]:
        class Thread:
            def __init__(self, conversation_id: str, latest_message_id: str) -> None:
                self.conversation_id = conversation_id
                self.latest_message_id = latest_message_id

        return [Thread("conv", "msg-1"), Thread("conv-2", "msg-3")]


class _FakeDirectoryClient:
    def get_org_tree(
        self,
        query: str,
        *,
        report_depth: int = 1,
        max_nodes: int = 100,
    ) -> OrgTree:
        return OrgTree(
            person=_directory_person(
                "owner-1",
                "Owner",
                "owner@example.com",
                job_title="Director",
            ),
            managers=(
                _directory_person(
                    "manager-1",
                    "Manager",
                    "manager@example.com",
                    job_title="VP",
                ),
            ),
            direct_reports=(
                OrgReportNode(
                    person=_directory_person(
                        "report-1",
                        "Report One",
                        "report1@example.com",
                        job_title="Manager",
                    )
                ),
            ),
        )


class _AmbiguousDirectoryClient:
    def get_org_tree(
        self,
        query: str,
        *,
        report_depth: int = 1,
        max_nodes: int = 100,
    ) -> OrgTree:
        return OrgTree(
            person=None,
            ambiguous_candidates=(
                _directory_person("alex-1", "Alex One", "alex1@example.com"),
                _directory_person("alex-2", "Alex Two", "alex2@example.com"),
            ),
        )


class _FakeCalendarClient:
    def list_events(self, *, start: datetime, end: datetime) -> list[CalendarEvent]:
        return [_event()]

    def list_meeting_transcripts(
        self,
        *,
        event_id: str | None = None,
        join_web_url: str | None = None,
        online_meeting_id: str | None = None,
        top: int = 25,
    ) -> list[MeetingTranscript]:
        return [_meeting_transcript()]

    def read_meeting_transcript(
        self,
        *,
        event_id: str | None = None,
        join_web_url: str | None = None,
        online_meeting_id: str | None = None,
        transcript_id: str | None = None,
        max_chars: int = 50_000,
    ) -> ExtractedMeetingTranscript:
        return ExtractedMeetingTranscript(
            transcript=_meeting_transcript(),
            format="vtt",
            text_content="Speaker One: Hello team",
            is_truncated=False,
            warnings=(),
            segments=(
                TranscriptSegment(
                    start="00:00:00.000",
                    end="00:00:02.000",
                    speaker="Speaker One",
                    text="Hello team",
                ),
            ),
        )

    def read_meeting_ai_insight(
        self,
        *,
        event_id: str | None = None,
        join_web_url: str | None = None,
        online_meeting_id: str | None = None,
        ai_insight_id: str | None = None,
    ) -> MeetingAiInsight:
        return _meeting_ai_insight()


class _FakeTeamsClient:
    def list_chats(self, *, top: int = 25) -> list[TeamsChat]:
        return [_teams_chat()]

    def search_chats(self, query: str, *, top: int = 10) -> list[TeamsChat]:
        return [_teams_chat()]

    def list_chat_messages(self, chat_id: str, *, top: int = 25) -> list[TeamsMessage]:
        return [_teams_message()]

    def search_chat_messages(
        self,
        chat_id: str,
        query: str,
        *,
        top: int = 10,
    ) -> list[TeamsMessage]:
        return [_teams_reply()]

    def search_teams_messages(
        self,
        query: str,
        *,
        top: int = 10,
    ) -> list[TeamsMessageSearchHit]:
        return [_teams_search_hit()]

    def get_chat_message(self, chat_id: str, message_id: str) -> TeamsMessage:
        return _teams_message()

    def list_message_attachments(
        self,
        *,
        message_id: str,
        chat_id: str | None = None,
        team_id: str | None = None,
        channel_id: str | None = None,
    ) -> list[TeamsMessageAttachment]:
        return [_teams_attachment()]

    def read_message_attachment_text(
        self,
        *,
        message_id: str,
        attachment_id: str,
        chat_id: str | None = None,
        team_id: str | None = None,
        channel_id: str | None = None,
        max_chars: int = 50_000,
    ) -> ExtractedTeamsFile:
        return ExtractedTeamsFile(
            attachment=_teams_attachment(),
            format="docx",
            text_content="Quarterly review",
            is_truncated=False,
            warnings=(),
        )

    def download_message_attachment(
        self,
        *,
        message_id: str,
        attachment_id: str,
        chat_id: str | None = None,
        team_id: str | None = None,
        channel_id: str | None = None,
    ) -> DownloadedTeamsFile:
        return DownloadedTeamsFile(
            attachment_id="teams-att-1",
            name="brief.docx",
            content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            content_url="https://contoso.sharepoint.com/:w:/r/brief.docx",
            content=b"docx",
        )

    def list_teams(self) -> list[TeamSummary]:
        return [TeamSummary("team-1", "Ops", "", False, "tenant-1")]

    def list_channels(self, team_id: str) -> list[ChannelSummary]:
        return [ChannelSummary("channel-1", "General", "", "standard", "")]

    def list_channel_messages(
        self,
        team_id: str,
        channel_id: str,
        *,
        top: int = 25,
    ) -> list[TeamsMessage]:
        return [_teams_message()]

    def search_channel_messages(
        self,
        team_id: str,
        channel_id: str,
        query: str,
        *,
        top: int = 10,
    ) -> list[TeamsMessage]:
        return [_teams_message()]

    def list_channel_replies(
        self,
        team_id: str,
        channel_id: str,
        message_id: str,
        *,
        top: int = 25,
    ) -> TeamsReplyPage:
        return TeamsReplyPage(replies=(_teams_reply(),), has_more_replies=True)

    def get_channel_message(self, team_id: str, channel_id: str, message_id: str) -> TeamsMessage:
        return _teams_message()

    def read_channel_thread(
        self,
        team_id: str,
        channel_id: str,
        message_id: str,
        *,
        replies_top: int = 25,
    ) -> TeamsThread:
        return TeamsThread(
            root_message=_teams_message(),
            replies=(_teams_reply(),),
            has_more_replies=True,
        )


def _email() -> EmailMessage:
    return EmailMessage(
        id="msg-1",
        subject="Hello",
        sender="sender@example.com",
        to=("to@example.com",),
        cc=(),
        bcc=(),
        body_preview="Preview",
        body_content="<untrusted-email-content>Body</untrusted-email-content>",
        received_at=datetime(2026, 3, 12, tzinfo=UTC),
        is_read=False,
        is_flagged=False,
        importance="normal",
        has_attachments=False,
        attachments=(),
        conversation_id="conv",
        folder_id="folder",
    )


def _event() -> CalendarEvent:
    return CalendarEvent(
        id="event-1",
        subject="Planning",
        start=datetime(2026, 3, 12, 15, tzinfo=UTC),
        end=datetime(2026, 3, 12, 16, tzinfo=UTC),
        timezone="UTC",
        location="Room A",
        body_content="Agenda",
        attendees=(Attendee("a@example.com", "A", "accepted", "required"),),
        is_online_meeting=False,
        is_cancelled=False,
        importance="high",
        categories=("Work",),
        recurrence=None,
        organizer="owner@example.com",
        response_status="accepted",
        calendar_id="calendar-1",
        join_url="https://teams.microsoft.com/l/meetup-join/meeting-1",
        ical_uid="ical-1",
    )


def _teams_chat() -> TeamsChat:
    return TeamsChat(
        id="chat-1",
        topic="Madeline",
        display_label="Madeline",
        chat_type="oneOnOne",
        created_at=datetime(2026, 4, 3, 12, 0, tzinfo=UTC),
        last_updated_at=datetime(2026, 4, 3, 12, 5, tzinfo=UTC),
        last_message_read_at=datetime(2026, 4, 3, 12, 6, tzinfo=UTC),
        web_url="",
        is_hidden=False,
        is_hidden_for_all_members=False,
        other_participants=(
            TeamsParticipant(
                display_name="Madeline",
                email="madeline@example.com",
                user_id="user-2",
            ),
        ),
    )


def _teams_message() -> TeamsMessage:
    return TeamsMessage(
        id="msg-1",
        body_content="Hello from Teams",
        content_type="text",
        created_at=datetime(2026, 4, 3, 12, 7, tzinfo=UTC),
        last_modified_at=datetime(2026, 4, 3, 12, 7, tzinfo=UTC),
        last_edited_at=datetime(2026, 4, 3, 12, 8, tzinfo=UTC),
        deleted_at=datetime.fromtimestamp(0, tz=UTC),
        subject="",
        summary="Hello from Teams",
        importance="normal",
        message_type="message",
        reply_to_id="",
        reply_count=2,
        web_url="",
        chat_id="chat-1",
        team_id="team-1",
        channel_id="channel-1",
        sender=TeamsSender(
            display_name="Sender",
            email="sender@example.com",
            user_id="user-1",
            kind="user",
        ),
        attachments=(_teams_attachment(),),
    )


def _teams_reply() -> TeamsMessage:
    return TeamsMessage(
        id="reply-1",
        body_content="Reply body",
        content_type="text",
        created_at=datetime(2026, 4, 3, 12, 6, tzinfo=UTC),
        last_modified_at=datetime(2026, 4, 3, 12, 6, tzinfo=UTC),
        last_edited_at=None,
        deleted_at=None,
        subject="",
        summary="Reply body",
        importance="normal",
        message_type="message",
        reply_to_id="root-1",
        reply_count=0,
        web_url="",
        chat_id="",
        team_id="team-1",
        channel_id="channel-1",
        sender=TeamsSender(
            display_name="Responder",
            email="responder@example.com",
            user_id="user-2",
            kind="user",
        ),
    )


def _teams_attachment() -> TeamsMessageAttachment:
    return TeamsMessageAttachment(
        id="teams-att-1",
        name="brief.docx",
        content_type="reference",
        content_url="https://contoso.sharepoint.com/:w:/r/brief.docx",
        thumbnail_url="",
        teams_app_id="",
    )


def _meeting_transcript() -> MeetingTranscript:
    return MeetingTranscript(
        id="transcript-1",
        meeting_id="meeting-1",
        call_id="call-1",
        created_at=datetime(2026, 4, 3, 12, 0, tzinfo=UTC),
        end_at=datetime(2026, 4, 3, 12, 30, tzinfo=UTC),
        content_correlation_id="corr-1",
        transcript_content_url="https://graph.microsoft.com/v1.0/transcripts/1/content",
        organizer_user_id="user-1",
        organizer_display_name="Owner",
        organizer_tenant_id="tenant-1",
    )


def _directory_person(
    person_id: str,
    display_name: str,
    mail: str,
    *,
    job_title: str = "",
) -> DirectoryPerson:
    return DirectoryPerson(
        id=person_id,
        display_name=display_name,
        mail=mail,
        user_principal_name=mail,
        job_title=job_title,
        department="Operations",
        office_location="HQ",
        mobile_phone="",
        type="user",
    )


def _meeting_ai_insight() -> MeetingAiInsight:
    return MeetingAiInsight(
        id="insight-1",
        call_id="call-1",
        content_correlation_id="corr-1",
        created_at=datetime(2026, 4, 3, 12, 31, tzinfo=UTC),
        end_at=datetime(2026, 4, 3, 12, 30, tzinfo=UTC),
        meeting_notes=(
            MeetingNotePoint(
                title="Launch planning",
                text="Reviewed the launch checklist.",
                subpoints=(MeetingNotePoint(title="Dependencies", text="Finalize legal review."),),
            ),
        ),
        action_items=(
            MeetingActionItem(
                title="Finalize timeline",
                text="Lock the ship date.",
                owner_display_name="Bella Smith",
            ),
        ),
        mention_events=(
            MeetingMentionEvent(
                event_at=datetime(2026, 4, 3, 12, 15, tzinfo=UTC),
                speaker_name="John Smith",
                speaker_user_id="user-2",
                transcript_utterance="John Smith owns the launch deck.",
            ),
        ),
    )


def _teams_search_hit() -> TeamsMessageSearchHit:
    return TeamsMessageSearchHit(
        id="search-hit-1",
        summary="...budget owner...",
        created_at=datetime(2026, 4, 3, 12, 9, tzinfo=UTC),
        last_modified_at=datetime(2026, 4, 3, 12, 10, tzinfo=UTC),
        subject="",
        importance="normal",
        web_url="https://teams.microsoft.com/l/message/1",
        chat_id="",
        team_id="team-1",
        channel_id="channel-1",
        sender_name="Rivera, Alex",
        sender_email="sara@example.com",
        location_kind="channel",
    )


def _config():
    class StubAuth:
        tenant_id = "tenant"
        client_id = "client"

    class StubUser:
        endpoint = "me"
        user_principal_name = "owner@example.com"
        timezone = "UTC"

    class StubSafety:
        domain_allowlist = (".example.com",)

    class StubVip:
        emails = ()
        domains = ()

    class StubIntelligence:
        critical_keywords = ()
        noise_keywords = ()
        action_keywords = ()

    class StubConfig:
        profile = "default"
        auth = StubAuth()
        user = StubUser()
        safety = StubSafety()
        vip = StubVip()
        intelligence = StubIntelligence()
        config_hash = "hash"
        config_mtime = 0.0
        config_path = None

    return StubConfig()
