from __future__ import annotations

from ms365_toolkit.safety.allowlist import check_recipients
from ms365_toolkit.safety.gate import SafetyResult


def test_check_recipients_allows_exact_and_subdomain_matches() -> None:
    result = check_recipients(
        ("user@example.com", "person@sub.example.com"),
        ("example.com", ".example.com"),
    )

    assert result == SafetyResult(True, "allowlist_ok")


def test_check_recipients_denies_address_outside_allowlist() -> None:
    result = check_recipients(
        ("user@example.com", "person@outside.com"),
        ("example.com",),
    )

    assert result == SafetyResult(False, "allowlist_denied")


def test_check_recipients_allows_exact_address_without_allowing_domain() -> None:
    allowed = check_recipients(
        ("approved.person@outside.com",),
        ("approved.person@outside.com",),
    )
    denied = check_recipients(
        ("someone.else@outside.com",),
        ("approved.person@outside.com",),
    )

    assert allowed == SafetyResult(True, "allowlist_ok")
    assert denied == SafetyResult(False, "allowlist_denied")


def test_check_recipients_normalizes_exact_address_case() -> None:
    result = check_recipients(
        ("Approved.Person@Outside.com",),
        ("approved.person@outside.com",),
    )

    assert result == SafetyResult(True, "allowlist_ok")


def test_check_recipients_normalizes_idna_domains() -> None:
    result = check_recipients(
        ("user@bücher.example",),
        (".xn--bcher-kva.example",),
    )

    assert result == SafetyResult(True, "allowlist_ok")



def test_check_recipients_denies_overlong_domain_without_raising() -> None:
    # A domain label >63 chars makes idna encoding raise; it must be handled as
    # an audited allowlist_denied, not an unhandled UnicodeError.
    overlong = "user@" + ("a" * 70) + ".com"
    result = check_recipients((overlong,), ("example.com",))

    assert result == SafetyResult(False, "allowlist_denied")


def test_check_recipients_skips_unnormalizable_allowlist_pattern() -> None:
    # A malformed allowlist pattern is skipped rather than crashing the check.
    result = check_recipients(
        ("user@example.com",),
        (("b" * 70) + ".com", "example.com"),
    )

    assert result == SafetyResult(True, "allowlist_ok")
