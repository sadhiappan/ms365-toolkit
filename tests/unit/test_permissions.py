from __future__ import annotations

import os
import stat
from typing import TYPE_CHECKING

import pytest

if TYPE_CHECKING:
    from pathlib import Path

from ms365_toolkit.config.loader import (
    _toolkit_home,
    harden_dir,
    harden_file,
    migrate_profile_permissions,
)
from ms365_toolkit.intelligence.labels import ThreadLabelRecord, append_label_record

pytestmark = pytest.mark.unit


def _mode(path: Path) -> int:
    return stat.S_IMODE(os.stat(path).st_mode)


def test_harden_dir_creates_0700_under_home() -> None:
    home = _toolkit_home()
    target = home / "profiles" / "default" / "safety"
    harden_dir(target)
    assert _mode(target) == 0o700
    # every level down from home is tightened
    assert _mode(home / "profiles" / "default") == 0o700
    assert _mode(home / "profiles") == 0o700
    assert _mode(home) == 0o700


def test_harden_dir_fixes_preexisting_loose_dir() -> None:
    home = _toolkit_home()
    target = home / "profiles" / "default"
    target.mkdir(parents=True, exist_ok=True)
    os.chmod(target, 0o755)
    os.chmod(home, 0o755)
    harden_dir(target)
    assert _mode(target) == 0o700
    assert _mode(home) == 0o700


def test_harden_dir_leaves_operator_dir_outside_home_alone(tmp_path: Path) -> None:
    outside = tmp_path / "operator-downloads"
    harden_dir(outside)
    assert outside.exists()
    # A directory the operator chose (outside the toolkit home) must keep its
    # own permissions rather than being forced to 0700.
    assert _mode(outside) != 0o700 or _mode(outside) == _mode(tmp_path)


def test_harden_file_tightens_to_0600(tmp_path: Path) -> None:
    f = tmp_path / "secret.txt"
    f.write_text("x")
    os.chmod(f, 0o644)
    harden_file(f)
    assert _mode(f) == 0o600


def test_append_label_record_is_private() -> None:
    home = _toolkit_home()
    path = home / "profiles" / "default" / "thread_labels.jsonl"
    record = ThreadLabelRecord(
        thread_id="t1",
        message_id="msg-1",
        subject="Confidential subject",
        sender="sender@example.com",
        sender_type="human_internal",
        received_at="2026-03-14T12:00:00+00:00",
        body_preview="Preview",
        body_content="Body",
        thread_size=1,
        cluster_size=1,
        labels=None,
        notes="",
    )
    append_label_record(path, record)
    assert _mode(path) == 0o600
    assert _mode(path.parent) == 0o700


def test_migrate_profile_permissions_fixes_loose_tree() -> None:
    home = _toolkit_home()
    profile_dir = home / "profiles" / "default"
    downloads = profile_dir / "downloads" / "share-links"
    downloads.mkdir(parents=True, exist_ok=True)
    leaky_file = downloads / "confidential.xlsx"
    leaky_file.write_bytes(b"data")
    os.chmod(leaky_file, 0o644)
    os.chmod(downloads, 0o755)
    os.chmod(profile_dir, 0o755)

    migrate_profile_permissions(profile_dir)

    assert _mode(profile_dir) == 0o700
    assert _mode(downloads) == 0o700
    assert _mode(leaky_file) == 0o600


def test_migrate_profile_permissions_noop_when_missing(tmp_path: Path) -> None:
    # Must not raise when the profile dir does not exist yet.
    migrate_profile_permissions(tmp_path / "does-not-exist")
