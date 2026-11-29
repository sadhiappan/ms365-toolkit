from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from collections.abc import Sequence

    from ms365_toolkit.safety.gate import SafetyResult


def check_recipients(recipients: Sequence[str], allowlist: Sequence[str]) -> SafetyResult:
    from ms365_toolkit.safety.gate import SafetyResult

    if not recipients:
        return SafetyResult(True, "allowlist_ok")
    normalized_addresses = {
        normalized
        for pattern in allowlist
        if "@" in pattern
        if (normalized := _normalize_email(pattern)) is not None
    }
    normalized_domains = [
        normalized
        for pattern in allowlist
        if "@" not in pattern
        if pattern.strip()
        if (normalized := _normalize_pattern(pattern)) is not None
    ]
    if not normalized_addresses and not normalized_domains:
        return SafetyResult(False, "allowlist_denied")
    for recipient in recipients:
        address = _normalize_email(recipient)
        if address is None:
            return SafetyResult(False, "allowlist_denied")
        if address in normalized_addresses:
            continue
        domain = _email_domain(recipient)
        if domain is None:
            return SafetyResult(False, "allowlist_denied")
        if not any(_domain_matches_pattern(domain, pattern) for pattern in normalized_domains):
            return SafetyResult(False, "allowlist_denied")
    return SafetyResult(True, "allowlist_ok")


def _email_domain(email: str) -> str | None:
    normalized = email.strip()
    if "@" not in normalized:
        return None
    # A malformed domain (e.g. a label longer than 63 chars) makes idna encoding
    # raise UnicodeError. Returning None routes it through the audited
    # allowlist_denied path instead of escaping as an unhandled exception.
    return _normalize_domain(normalized.rsplit("@", 1)[1])


def _normalize_email(email: str) -> str | None:
    normalized = email.strip()
    if normalized.count("@") != 1:
        return None
    local, domain = normalized.rsplit("@", 1)
    normalized_domain = _normalize_domain(domain)
    if not local or normalized_domain is None:
        return None
    return f"{local.lower()}@{normalized_domain}"


def _normalize_pattern(pattern: str) -> str | None:
    normalized = pattern.strip().lower()
    if normalized.startswith("."):
        inner = _normalize_domain(normalized[1:])
        return None if inner is None else f".{inner}"
    return _normalize_domain(normalized)


def _normalize_domain(value: str) -> str | None:
    normalized = value.strip().lower().strip(".")
    try:
        return normalized.encode("idna").decode("ascii")
    except UnicodeError:
        return None


def _domain_matches_pattern(domain: str, pattern: str) -> bool:
    if pattern.startswith("."):
        suffix = pattern[1:]
        return domain == suffix or domain.endswith(f".{suffix}")
    return domain == pattern
