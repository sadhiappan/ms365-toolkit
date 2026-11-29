from __future__ import annotations

from dataclasses import dataclass, field
from datetime import UTC, datetime, timedelta
from time import monotonic
from typing import TYPE_CHECKING, Any, TypeAlias

from ms365_toolkit.auth.credentials import CredentialStore
from ms365_toolkit.auth.tokens import TokenBundle, TokenManager
from ms365_toolkit.cli.auth import build_public_client_application
from ms365_toolkit.client.calendar import CalendarClient
from ms365_toolkit.client.directory import DirectoryClient
from ms365_toolkit.client.drive import DriveClient
from ms365_toolkit.client.email import EmailClient
from ms365_toolkit.client.exceptions import AuthenticationError, InsufficientScopesError
from ms365_toolkit.client.graph import GraphClient
from ms365_toolkit.client.teams import TeamsClient
from ms365_toolkit.config.loader import (
    ToolkitConfig,
    get_profile_dir,
    load_config,
    migrate_profile_permissions,
)
from ms365_toolkit.mcp.email_refs import EmailRefStore
from ms365_toolkit.models.enums import (
    CHANNEL_MESSAGE_READ_SCOPES,
    DIRECTORY_READ_SCOPES,
    FILE_WRITE_SCOPES,
    MEETING_AI_INSIGHT_READ_SCOPES,
    MEETING_TRANSCRIPT_READ_SCOPES,
    READ_SCOPES,
    SHARE_LINK_READ_SCOPES,
    TEAMS_FILE_READ_SCOPES,
)
from ms365_toolkit.safety.audit import AuditLogger
from ms365_toolkit.safety.dialog import show_confirmation_dialog
from ms365_toolkit.safety.folder_allowlist import FolderAllowlistChecker
from ms365_toolkit.safety.gate import ConfiguredSafetyGate, DialogPreview, SafetyResult
from ms365_toolkit.safety.rate_limiter import RateLimiter
from ms365_toolkit.safety.reply_registry import ReplyDraftSafetyRegistry

if TYPE_CHECKING:
    from ms365_toolkit.models.email import EmailMessage

_EMAIL_CACHE_TTL_SECONDS = 300.0
_EMAIL_CACHE_MAX_ENTRIES = 128
_VALUE_CACHE_TTL_SECONDS = 120.0
_VALUE_CACHE_MAX_ENTRIES = 64
_TOKEN_CACHE_GRACE = timedelta(minutes=5)

_TokenCacheKey: TypeAlias = tuple[bool, tuple[str, ...]]


@dataclass(frozen=True)
class ReadRuntime:
    profile: str
    config: ToolkitConfig
    email_refs: EmailRefStore = field(default_factory=EmailRefStore)
    _token_cache: dict[_TokenCacheKey, TokenBundle] = field(default_factory=dict)
    _email_cache: dict[str, tuple[float, EmailMessage]] = field(default_factory=dict)
    _value_cache: dict[str, tuple[float, Any]] = field(default_factory=dict)

    @classmethod
    def load(cls, profile: str = "default") -> ReadRuntime:
        config = load_config(profile=profile)
        # One-time hardening of pre-existing installs: tighten the profile tree
        # (email content, index, downloads) to 0700 dirs / 0600 files. Idempotent
        # and best-effort, so it is safe to run on every startup.
        migrate_profile_permissions(get_profile_dir(profile))
        return cls(profile=profile, config=config)

    def graph_client(
        self,
        *,
        write: bool = False,
        extra_scopes: frozenset[str] | None = None,
    ) -> GraphClient:
        bundle = self._token_bundle(write=write, extra_scopes=extra_scopes)
        return GraphClient(config=self.config, token=bundle.access_token)

    def _token_bundle(
        self,
        *,
        write: bool = False,
        extra_scopes: frozenset[str] | None = None,
    ) -> TokenBundle:
        key = (write, tuple(sorted(scope.lower() for scope in (extra_scopes or frozenset()))))
        cached = self._token_cache.get(key)
        if cached is not None and cached.expires_at > datetime.now(UTC) + _TOKEN_CACHE_GRACE:
            return cached
        store = CredentialStore(profile=self.profile)
        manager = TokenManager(
            config=self.config,
            credential_store=store,
            app_factory=lambda cache: build_public_client_application(self.config, cache),
        )
        bundle = manager.get_access_token(write=write, extra_scopes=extra_scopes)
        self._token_cache[key] = bundle
        return bundle

    def cached_email(self, message_id: str) -> EmailMessage | None:
        normalized_id = message_id.strip()
        if not normalized_id:
            return None
        self._prune_email_cache()
        cached = self._email_cache.get(normalized_id)
        return None if cached is None else cached[1]

    def remember_email(self, message: EmailMessage) -> None:
        normalized_id = message.id.strip()
        if not normalized_id:
            return
        self._prune_email_cache()
        self._email_cache[normalized_id] = (monotonic(), message)
        while len(self._email_cache) > _EMAIL_CACHE_MAX_ENTRIES:
            oldest_key = min(self._email_cache, key=lambda key: self._email_cache[key][0])
            self._email_cache.pop(oldest_key, None)

    def invalidate_email(self, *message_ids: str) -> None:
        for message_id in message_ids:
            normalized_id = message_id.strip()
            if normalized_id:
                self._email_cache.pop(normalized_id, None)

    def cached_value(self, key: str) -> Any | None:
        normalized_key = key.strip()
        if not normalized_key:
            return None
        self._prune_value_cache()
        cached = self._value_cache.get(normalized_key)
        return None if cached is None else cached[1]

    def remember_value(self, key: str, value: Any) -> None:
        normalized_key = key.strip()
        if not normalized_key:
            return
        self._prune_value_cache()
        self._value_cache[normalized_key] = (monotonic(), value)
        while len(self._value_cache) > _VALUE_CACHE_MAX_ENTRIES:
            oldest_key = min(self._value_cache, key=lambda key: self._value_cache[key][0])
            self._value_cache.pop(oldest_key, None)

    def _prune_email_cache(self) -> None:
        expires_before = monotonic() - _EMAIL_CACHE_TTL_SECONDS
        for message_id, (cached_at, _) in list(self._email_cache.items()):
            if cached_at < expires_before:
                self._email_cache.pop(message_id, None)

    def _prune_value_cache(self) -> None:
        expires_before = monotonic() - _VALUE_CACHE_TTL_SECONDS
        for key, (cached_at, _) in list(self._value_cache.items()):
            if cached_at < expires_before:
                self._value_cache.pop(key, None)

    def capability_statuses(self) -> dict[str, dict[str, Any]]:
        return {
            "base_read": self._scope_status(READ_SCOPES),
            "share_links": self._scope_status(SHARE_LINK_READ_SCOPES),
            "file_write": self._scope_status(FILE_WRITE_SCOPES, write=True),
            "teams_files": self._scope_status(TEAMS_FILE_READ_SCOPES),
            "channel_messages": self._scope_status(CHANNEL_MESSAGE_READ_SCOPES),
            "meeting_transcripts": self._meeting_scope_status(MEETING_TRANSCRIPT_READ_SCOPES),
            "meeting_notes": self._meeting_scope_status(MEETING_AI_INSIGHT_READ_SCOPES),
            "directory": self._scope_status(DIRECTORY_READ_SCOPES),
        }

    def _meeting_scope_status(self, scopes: frozenset[str]) -> dict[str, Any]:
        if self.config.user.endpoint != "me":
            return {
                "status": "unsupported",
                "reason": "requires user.endpoint='me'",
                "required_scopes": sorted(scopes),
            }
        return self._scope_status(scopes)

    def _scope_status(
        self, scopes: frozenset[str], *, write: bool = False,
    ) -> dict[str, Any]:
        try:
            bundle = self._token_bundle(write=write, extra_scopes=scopes)
        except InsufficientScopesError as exc:
            return {
                "status": "forbidden",
                "reason": str(exc),
                "required_scopes": sorted(scopes),
            }
        except AuthenticationError as exc:
            return {
                "status": "auth_required",
                "reason": str(exc),
                "required_scopes": sorted(scopes),
            }
        return {
            "status": "available",
            "expires_at": bundle.expires_at.astimezone(UTC).isoformat().replace("+00:00", "Z"),
            "required_scopes": sorted(scopes),
        }

    def email_client(
        self,
        *,
        write: bool = False,
        include_share_links: bool = False,
    ) -> EmailClient:
        safety_dir = get_profile_dir(self.profile) / "safety"
        return EmailClient(
            self.graph_client(
                write=write,
                extra_scopes=SHARE_LINK_READ_SCOPES if include_share_links else None,
            ),
            safety_gate=self.safety_gate() if write else None,
            reply_draft_registry=(
                ReplyDraftSafetyRegistry(safety_dir / "reply_drafts.json") if write else None
            ),
        )

    def calendar_client(
        self,
        *,
        write: bool = False,
        include_meeting_transcripts: bool = False,
        include_meeting_notes: bool = False,
    ) -> CalendarClient:
        online_meeting_graph = None
        if include_meeting_transcripts:
            online_meeting_graph = self.graph_client(extra_scopes=MEETING_TRANSCRIPT_READ_SCOPES)
        elif include_meeting_notes:
            online_meeting_graph = self.graph_client(extra_scopes=MEETING_AI_INSIGHT_READ_SCOPES)
        ai_insights_graph = (
            self.graph_client(extra_scopes=MEETING_AI_INSIGHT_READ_SCOPES)
            if include_meeting_notes
            else None
        )
        return CalendarClient(
            self.graph_client(write=write),
            online_meeting_graph=online_meeting_graph,
            transcript_graph=online_meeting_graph,
            ai_insights_graph=ai_insights_graph,
            safety_gate=self.safety_gate() if write else None,
        )

    def teams_client(
        self,
        *,
        include_channel_messages: bool = False,
        include_files: bool = False,
    ) -> TeamsClient:
        graph = self.graph_client()
        channel_graph = (
            self.graph_client(extra_scopes=CHANNEL_MESSAGE_READ_SCOPES)
            if include_channel_messages
            else graph
        )
        files_graph = (
            self.graph_client(extra_scopes=TEAMS_FILE_READ_SCOPES) if include_files else graph
        )
        return TeamsClient(graph, channel_graph=channel_graph, files_graph=files_graph)

    def drive_client(self, *, write: bool = False) -> DriveClient:
        return DriveClient(
            self.graph_client(write=write, extra_scopes=(
                FILE_WRITE_SCOPES if write else SHARE_LINK_READ_SCOPES
            )),
            safety_gate=self.safety_gate() if write else None,
            upload_dirs=self.config.safety.upload_dirs,
        )

    def directory_client(self) -> DirectoryClient:
        return DirectoryClient(self.graph_client(extra_scopes=DIRECTORY_READ_SCOPES))

    def safety_gate(self) -> ConfiguredSafetyGate:
        safety_dir = get_profile_dir(self.profile) / "safety"
        return ConfiguredSafetyGate(
            config=self.config,
            rate_limiter=RateLimiter(
                profile=self.profile,
                rate_limits=self.config.safety.rate_limits,
                path=safety_dir / "rate_limits.sqlite3",
            ),
            audit_logger=AuditLogger(path=safety_dir / "audit.jsonl"),
            dialog=_confirmation_dialog,
            folder_checker=FolderAllowlistChecker(
                profile=self.profile,
                allowed_folders=self.config.safety.folder_allowlist,
                folder_provider=lambda: self.email_client().list_folders(),
                cache_path=safety_dir / "folders.json",
            ),
        )


def _confirmation_dialog(preview: DialogPreview) -> SafetyResult:
    # Fail CLOSED: when the OS confirmation dialog cannot be shown (non-macOS,
    # headless/SSH session, or osascript smoke-test failure) the human-in-the-loop
    # control is absent, so the write must be denied. Previously this rewrote the
    # denial into an approval, which auto-approved every guarded send when the MCP
    # server ran headless.
    return show_confirmation_dialog(preview)
