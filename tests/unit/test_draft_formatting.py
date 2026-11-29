from __future__ import annotations

import pytest

from ms365_toolkit.client.email import (
    _BODY_WRAPPER_STYLE,
    _HEADING_STYLE,
    _LIST_ITEM_STYLE,
    _LIST_STYLE,
    _PARAGRAPH_STYLE,
    _response_body_html,
)

pytestmark = pytest.mark.unit

# Every block element the renderer emits carries inline margin AND font. The
# reason is structural: a reply/reply-all body is concatenated with the quoted
# original, whose Outlook markup declares a document-level `p { margin:0 }` and
# whose absence of an explicit font makes Outlook fall back to Times New Roman.
# Inline styles outrank a stylesheet element rule, so these keep both the spacing
# and the Calibri font consistent with the surrounding message in Outlook.
_P = f'<p style="{_PARAGRAPH_STYLE}">'
_WRAP_OPEN = f'<div style="{_BODY_WRAPPER_STYLE}">'


def test_font_is_pinned_to_calibri_on_every_block() -> None:
    rendered = _response_body_html("Hello\n\n- item\n\n## Heading")
    # The reply body is wrapped in a font-scoped div...
    assert rendered.startswith(_WRAP_OPEN)
    assert rendered.endswith("</div>")
    # ...and the Microsoft 365 default font (Aptos, then Calibri) at 11pt is set
    # explicitly (not left to Outlook's Times New Roman default) on the wrapper and
    # every block style.
    for style in (_BODY_WRAPPER_STYLE, _PARAGRAPH_STYLE, _LIST_STYLE, _LIST_ITEM_STYLE):
        assert "font-family:Aptos,Calibri," in style
        assert "font-size:11pt" in style
    assert "font-family:Aptos,Calibri," in _HEADING_STYLE


def test_multiple_paragraphs_separated_by_blank_lines() -> None:
    rendered = _response_body_html("First paragraph.\n\nSecond paragraph.\n\nThird.")
    assert rendered == (
        f"{_WRAP_OPEN}{_P}First paragraph.</p>{_P}Second paragraph.</p>{_P}Third.</p></div>"
    )
    # Three separately-spaced paragraphs, not one collapsed block.
    assert rendered.count(_P) == 3
    assert "margin:0 0 1em 0;" in rendered


def test_bulleted_and_numbered_lists() -> None:
    rendered = _response_body_html("- one\n- two\n\n1. first\n2. second")
    assert f'<ul style="{_LIST_STYLE}">' in rendered
    assert f'<ol style="{_LIST_STYLE}">' in rendered
    assert f'<li style="{_LIST_ITEM_STYLE}">one</li>' in rendered
    assert f'<li style="{_LIST_ITEM_STYLE}">two</li>' in rendered
    assert f'<li style="{_LIST_ITEM_STYLE}">first</li>' in rendered
    assert f'<li style="{_LIST_ITEM_STYLE}">second</li>' in rendered


def test_heading_followed_by_content() -> None:
    rendered = _response_body_html("## Status update\n\nWe shipped the pilot.")
    heading = f'<h2 style="{_HEADING_STYLE}">Status update</h2>'
    assert heading in rendered
    # The heading is a distinct block from the following paragraph.
    assert rendered == f"{_WRAP_OPEN}{heading}{_P}We shipped the pilot.</p></div>"


def test_signature_spacing() -> None:
    # A signature is a final block separated by a blank line; its own internal
    # line breaks are preserved as <br>, and it is spaced from the body above it.
    rendered = _response_body_html("Thanks for the update.\n\nBest,\nShiv\nDirector, Ops")
    assert rendered == (
        f"{_WRAP_OPEN}{_P}Thanks for the update.</p>"
        f"{_P}Best,<br>Shiv<br>Director, Ops</p></div>"
    )
    assert rendered.count(_P) == 2


def test_existing_html_body_is_passed_through_unchanged() -> None:
    # An agent that already emits HTML controls its own structure/font; we do not
    # rewrap or restyle it.
    html_body = '<p style="margin:2em 0;">Custom</p>'
    assert _response_body_html(html_body) == html_body
