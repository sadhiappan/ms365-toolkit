from __future__ import annotations

from typing import TYPE_CHECKING

from ms365_toolkit.auth.credentials import CredentialStore
from ms365_toolkit.auth.tokens import TokenManager
from ms365_toolkit.cli.auth import build_public_client_application
from ms365_toolkit.client.calendar import CalendarClient
from ms365_toolkit.client.email import EmailClient
from ms365_toolkit.client.graph import GraphClient
from ms365_toolkit.client.mail_index import MailboxIndex
from ms365_toolkit.config.loader import get_profile_dir
from ms365_toolkit.safety.audit import AuditLogger
from ms365_toolkit.safety.dialog import show_confirmation_dialog
from ms365_toolkit.safety.folder_allowlist import FolderAllowlistChecker
from ms365_toolkit.safety.gate import ConfiguredSafetyGate, DialogPreview, SafetyResult
from ms365_toolkit.safety.rate_limiter import RateLimiter
from ms365_toolkit.safety.reply_registry import ReplyDraftSafetyRegistry

if TYPE_CHECKING:
    from ms365_toolkit.config.loader import ToolkitConfig


def build_read_clients(config: ToolkitConfig, profile: str) -> tuple[EmailClient, CalendarClient]:
    graph = build_read_graph_client(config, profile)
    return EmailClient(graph), CalendarClient(graph)


def build_read_graph_client(
    config: ToolkitConfig,
    profile: str,
    *,
    extra_scopes: frozenset[str] | None = None,
) -> GraphClient:
    store = CredentialStore(profile=profile)
    manager = TokenManager(
        config=config,
        credential_store=store,
        app_factory=lambda cache: build_public_client_application(config, cache),
    )
    bundle = manager.get_access_token(write=False, extra_scopes=extra_scopes)
    return GraphClient(config=config, token=bundle.access_token)


def build_write_graph_client(
    config: ToolkitConfig,
    profile: str,
) -> GraphClient:
    store = CredentialStore(profile=profile)
    manager = TokenManager(
        config=config,
        credential_store=store,
        app_factory=lambda cache: build_public_client_application(config, cache),
    )
    bundle = manager.get_access_token(write=True)
    return GraphClient(config=config, token=bundle.access_token)


def build_write_email_client(config: ToolkitConfig, profile: str) -> EmailClient:
    safety_dir = get_profile_dir(profile) / "safety"
    return EmailClient(
        build_write_graph_client(config, profile),
        safety_gate=build_safety_gate(config, profile),
        reply_draft_registry=ReplyDraftSafetyRegistry(safety_dir / "reply_drafts.json"),
    )


def build_write_calendar_client(config: ToolkitConfig, profile: str) -> CalendarClient:
    return CalendarClient(
        build_write_graph_client(config, profile),
        safety_gate=build_safety_gate(config, profile),
    )


def build_mailbox_index(profile: str) -> MailboxIndex:
    return MailboxIndex(get_profile_dir(profile) / "mail_index.db")


def build_safety_gate(config: ToolkitConfig, profile: str) -> ConfiguredSafetyGate:
    profile_dir = get_profile_dir(profile)
    safety_dir = profile_dir / "safety"
    return ConfiguredSafetyGate(
        config=config,
        rate_limiter=RateLimiter(
            profile=profile,
            rate_limits=config.safety.rate_limits,
            path=safety_dir / "rate_limits.sqlite3",
        ),
        audit_logger=AuditLogger(path=safety_dir / "audit.jsonl"),
        dialog=_confirmation_dialog,
        folder_checker=FolderAllowlistChecker(
            profile=profile,
            allowed_folders=config.safety.folder_allowlist,
            folder_provider=lambda: EmailClient(
                build_read_graph_client(config, profile)
            ).list_folders(),
            cache_path=safety_dir / "folders.json",
        ),
    )


def _confirmation_dialog(preview: DialogPreview) -> SafetyResult:
    # Fail CLOSED when the OS confirmation dialog cannot be shown (see the matching
    # note in mcp/runtime.py). A missing dialog means no human approval, so the
    # write is denied rather than silently allowed.
    return show_confirmation_dialog(preview)
