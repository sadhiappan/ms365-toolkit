from __future__ import annotations

import pytest

from ms365_toolkit.mcp.email_refs import EmailRefStore


@pytest.mark.unit
def test_ref_round_trips_within_a_session() -> None:
    store = EmailRefStore()
    ref = store.ref_for("msg-1")
    assert store.resolve(ref) == "msg-1"


@pytest.mark.unit
def test_ref_for_is_stable_per_message() -> None:
    store = EmailRefStore()
    assert store.ref_for("msg-1") == store.ref_for("msg-1")


@pytest.mark.unit
def test_stale_ref_from_another_session_does_not_resolve_to_wrong_email() -> None:
    # Simulate a server restart: a new store issues the same sequential index but
    # for a different message. A ref minted by the old process must NOT resolve to
    # the new process's email — it must miss and force a re-search.
    old = EmailRefStore()
    stale_ref = old.ref_for("old-msg")

    new = EmailRefStore()
    new.ref_for("new-msg")  # reuses index e1 under a different session token

    assert new.resolve(stale_ref) is None


@pytest.mark.unit
def test_unknown_ref_fails_closed() -> None:
    store = EmailRefStore()
    assert store.resolve("nope-e999") is None
    assert store.resolve("") is None


@pytest.mark.unit
def test_high_capacity_avoids_evicting_recent_refs() -> None:
    store = EmailRefStore()
    first_ref = store.ref_for("msg-1")
    for index in range(2, 1000):
        store.ref_for(f"msg-{index}")
    # The first ref is still resolvable well past the old 200-entry cap.
    assert store.resolve(first_ref) == "msg-1"
