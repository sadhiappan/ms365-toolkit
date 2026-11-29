from __future__ import annotations

from typing import TYPE_CHECKING, Any, cast

from ms365_toolkit.client.exceptions import AuthenticationError

if TYPE_CHECKING:
    from collections.abc import Callable

    import msal  # type: ignore[import-untyped]

    from ms365_toolkit.auth.credentials import CredentialStore
    from ms365_toolkit.config.loader import ToolkitConfig


def authenticate_interactive_browser(
    *,
    config: ToolkitConfig,
    credential_store: CredentialStore,
    write: bool,
    extra_scopes: frozenset[str] | None = None,
    app_factory: Callable[[msal.SerializableTokenCache], Any],
    allow_env_write: bool = False,
) -> dict[str, Any]:
    cache = credential_store.load_cache(kind="write" if write else "read", allow_env=not write)
    scopes = credential_store.scopes_for(config, write=write, extra_scopes=extra_scopes)
    app = app_factory(cache)
    result = app.acquire_token_interactive(
        scopes=list(scopes),
        prompt="select_account",
    )
    access_token = result.get("access_token") if isinstance(result, dict) else None
    if not isinstance(access_token, str) or not access_token:
        raise AuthenticationError(_authentication_error(result))
    credential_store.save_cache(
        kind="write" if write else "read",
        cache=cache,
        allow_env_write=allow_env_write,
    )
    return cast("dict[str, Any]", result)


def _authentication_error(result: object) -> str:
    if not isinstance(result, dict):
        return "interactive browser authentication failed"
    description = result.get("error_description") or result.get("error")
    correlation_id = result.get("correlation_id")
    parts = ["interactive browser authentication failed"]
    if isinstance(description, str) and description:
        parts.append(description)
    if isinstance(correlation_id, str) and correlation_id:
        parts.append(f"correlation_id={correlation_id}")
    return ": ".join(parts)
