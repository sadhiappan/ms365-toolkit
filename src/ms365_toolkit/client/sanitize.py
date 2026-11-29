from __future__ import annotations

import re

from bs4 import BeautifulSoup

_UNTRUSTED_OPEN = "<untrusted-email-content>"
_UNTRUSTED_CLOSE = "</untrusted-email-content>"
# Match the wrapper sentinel (and a generic variant), either case, so smuggled
# delimiters cannot terminate the wrapper early.
_SENTINEL_RE = re.compile(r"</?untrusted-(?:email-)?content>", re.IGNORECASE)


def strip_html(html: str) -> str:
    return BeautifulSoup(html, "html.parser").get_text(separator=" ", strip=True)


def _neutralize_sentinels(text: str) -> str:
    # strip_html() decodes HTML entities, so an attacker can embed an encoded
    # closing sentinel in the source that decodes to a literal delimiter. Remove
    # any literal sentinel delimiters from the text before wrapping so untrusted
    # content cannot break out of (or forge) its own boundary.
    return _SENTINEL_RE.sub("", text)


def wrap_untrusted(text: str) -> str:
    return f"{_UNTRUSTED_OPEN}{_neutralize_sentinels(text)}{_UNTRUSTED_CLOSE}"


def sanitize_email_body(html: str) -> str:
    return wrap_untrusted(strip_html(html))

