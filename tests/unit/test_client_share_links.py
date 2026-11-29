from __future__ import annotations

import pytest

from ms365_toolkit.client.share_links import is_supported_share_host, normalize_share_url

pytestmark = pytest.mark.unit


def test_is_supported_share_host_accepts_known_hosts() -> None:
    assert is_supported_share_host("https://1drv.ms/x/abc")
    assert is_supported_share_host("https://onedrive.live.com/y")
    assert is_supported_share_host("https://contoso.sharepoint.com/:b:/g/file")


def test_is_supported_share_host_rejects_foreign_and_spoofed_hosts() -> None:
    assert not is_supported_share_host("https://evil.example/file")
    # Userinfo spoof: the real host is evil.com, not onedrive.live.com.
    assert not is_supported_share_host("https://onedrive.live.com@evil.com/file")
    # Lookalike suffix must not match ".sharepoint.com".
    assert not is_supported_share_host("https://notsharepoint.com/file")
    assert not is_supported_share_host("https://sharepoint.com.evil.com/file")


def test_normalize_share_url_rejects_non_http_scheme() -> None:
    assert normalize_share_url("file:///etc/passwd") == ""
    assert normalize_share_url("ftp://host/x") == ""
