from __future__ import annotations

from enum import StrEnum


class Scope(StrEnum):
    MAIL_READ = "Mail.Read"
    CALENDARS_READ = "Calendars.Read"
    CHAT_READ = "Chat.Read"
    FILES_READ_WRITE_ALL = "Files.ReadWrite.All"
    FILES_READ = "Files.Read"
    FILES_READ_ALL = "Files.Read.All"
    SITES_READ_ALL = "Sites.Read.All"
    TEAM_READ_BASIC_ALL = "Team.ReadBasic.All"
    CHANNEL_READ_BASIC_ALL = "Channel.ReadBasic.All"
    CHANNEL_MESSAGE_READ_ALL = "ChannelMessage.Read.All"
    ONLINE_MEETINGS_READ = "OnlineMeetings.Read"
    ONLINE_MEETING_TRANSCRIPT_READ_ALL = "OnlineMeetingTranscript.Read.All"
    ONLINE_MEETING_AI_INSIGHT_READ_ALL = "OnlineMeetingAiInsight.Read.All"
    USER_READ_ALL = "User.Read.All"
    MAIL_READ_WRITE = "Mail.ReadWrite"
    MAIL_SEND = "Mail.Send"
    CALENDARS_READ_WRITE = "Calendars.ReadWrite"
    MAIL_READ_SHARED = "Mail.Read.Shared"
    CALENDARS_READ_SHARED = "Calendars.Read.Shared"
    MAIL_READ_WRITE_SHARED = "Mail.ReadWrite.Shared"
    MAIL_SEND_SHARED = "Mail.Send.Shared"
    CALENDARS_READ_WRITE_SHARED = "Calendars.ReadWrite.Shared"
    MAILBOX_SETTINGS_READ = "MailboxSettings.Read"
    MAILBOX_SETTINGS_READ_WRITE = "MailboxSettings.ReadWrite"


TEAMS_READ_SCOPES = frozenset(
    {
        Scope.CHAT_READ.value,
        Scope.TEAM_READ_BASIC_ALL.value,
        Scope.CHANNEL_READ_BASIC_ALL.value,
    }
)
CHANNEL_MESSAGE_READ_SCOPES = frozenset({Scope.CHANNEL_MESSAGE_READ_ALL.value})
FILE_WRITE_SCOPES = frozenset({Scope.FILES_READ_WRITE_ALL.value})
TEAMS_FILE_READ_SCOPES = frozenset({Scope.FILES_READ.value})
SHARE_LINK_READ_SCOPES = frozenset(
    {
        Scope.FILES_READ_ALL.value,
        Scope.SITES_READ_ALL.value,
    }
)
MEETING_TRANSCRIPT_READ_SCOPES = frozenset(
    {
        Scope.ONLINE_MEETINGS_READ.value,
        Scope.ONLINE_MEETING_TRANSCRIPT_READ_ALL.value,
    }
)
MEETING_AI_INSIGHT_READ_SCOPES = frozenset(
    {
        Scope.ONLINE_MEETINGS_READ.value,
        Scope.ONLINE_MEETING_AI_INSIGHT_READ_ALL.value,
    }
)
DIRECTORY_READ_SCOPES = frozenset({Scope.USER_READ_ALL.value})
READ_SCOPES = frozenset(
    {
        Scope.MAIL_READ.value,
        Scope.CALENDARS_READ.value,
        Scope.MAILBOX_SETTINGS_READ.value,
    }
) | TEAMS_READ_SCOPES
WRITE_SCOPES = frozenset(
    {
        Scope.MAIL_READ_WRITE.value,
        Scope.MAIL_SEND.value,
        Scope.CALENDARS_READ_WRITE.value,
        Scope.MAILBOX_SETTINGS_READ_WRITE.value,
    }
)
DELEGATED_READ_SCOPES = frozenset(
    {Scope.MAIL_READ_SHARED.value, Scope.CALENDARS_READ_SHARED.value}
)
DELEGATED_WRITE_SCOPES = frozenset(
    {
        Scope.MAIL_READ_WRITE_SHARED.value,
        Scope.MAIL_SEND_SHARED.value,
        Scope.CALENDARS_READ_WRITE_SHARED.value,
    }
)

# Maps each optional capability scope set to the `ms365 auth login` flag that
# consents it. Used to turn a missing-scope failure into an actionable
# remediation message for the operator/agent.
CAPABILITY_LOGIN_FLAGS: tuple[tuple[frozenset[str], str], ...] = (
    (CHANNEL_MESSAGE_READ_SCOPES, "--teams-channel-messages"),
    (TEAMS_FILE_READ_SCOPES, "--teams-files"),
    (SHARE_LINK_READ_SCOPES, "--share-links"),
    (FILE_WRITE_SCOPES, "--files-write"),
    (MEETING_TRANSCRIPT_READ_SCOPES, "--meeting-transcripts"),
    (MEETING_AI_INSIGHT_READ_SCOPES, "--meeting-notes"),
    (DIRECTORY_READ_SCOPES, "--directory"),
)


def login_flags_for_scopes(scopes: frozenset[str]) -> list[str]:
    """Return the login flags needed to consent the capability scopes in `scopes`."""
    lowered = {scope.lower() for scope in scopes}
    flags: list[str] = []
    for scope_set, flag in CAPABILITY_LOGIN_FLAGS:
        if {scope.lower() for scope in scope_set} & lowered:
            flags.append(flag)
    return flags


class Badge(StrEnum):
    PRIORITY = "PRIORITY"
    FLAGGED = "FLAGGED"
    VIP = "VIP"
    EXTERNAL = "EXTERNAL"
    NONE = ""
