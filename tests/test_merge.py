"""Tests for HTML escaping, Quill normalization, CID extraction, and premailer CSS inlining."""

from __future__ import annotations

import base64

from app.merge import (
    extract_inline_cid_images,
    normalize_quill_html,
    render_email_for_recipient,
    sanitize_subject,
)
from app.models import RecipientRow

TINY_PNG_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


def test_recipient_values_are_html_escaped() -> None:
    row = RecipientRow(
        row_index=0,
        email="alice@example.com",
        subject='Update <script>alert("x")</script>',
        salutation="Dear & Co",
        name='<img src=x onerror="evil()">',
    )
    rendered = render_email_for_recipient(
        row,
        greeting_template="{{Salutation}} {{Name}},",
        body_html="<p>Reference: {{Subject}}</p>",
        append_opt_out=False,
    )
    assert "<script>" not in rendered.html_body
    assert "<img " not in rendered.html_body
    assert "&lt;script&gt;" in rendered.html_body
    assert "&lt;img src=x" in rendered.html_body
    assert "Dear &amp; Co &lt;img src=x" in rendered.html_body


def test_subject_strips_line_breaks() -> None:
    assert sanitize_subject("Hello\r\nWorld\nNext") == "Hello World Next"
    row = RecipientRow(
        row_index=0,
        email="bob@example.com",
        subject="Line 1\r\nLine 2\n{{Name}}",
        salutation="Hi",
        name="Bob",
    )
    rendered = render_email_for_recipient(row, "Hi {{Name}},", "<p>Body</p>", append_opt_out=False)
    assert "\r" not in rendered.subject
    assert "\n" not in rendered.subject
    assert rendered.subject == "Line 1 Line 2 Bob"


def test_normalize_quill_nbsp_preserves_intended_spacing() -> None:
    raw = "<p>Hello&nbsp;world</p><p>Two &nbsp;spaces</p><p>&nbsp;</p><p><strong>Bold</strong>&nbsp;text</p>"
    norm = normalize_quill_html(raw)
    assert "<p>Hello world</p>" in norm
    assert "<p>Two &nbsp;spaces</p>" in norm
    assert "<p><br></p>" in norm
    assert "<strong>Bold</strong> text" in norm


def test_inline_images_become_cid_attachments_and_css_is_inlined() -> None:
    row = RecipientRow(0, "a@example.com", "Test", "Hi", "Alice")
    body = (
        '<p class="ql-align-center">Centered text</p>'
        f'<p><img src="data:image/png;base64,{TINY_PNG_B64}" alt="Logo"></p>'
    )
    rendered = render_email_for_recipient(
        row,
        greeting_template="{{Salutation}} {{Name}},",
        body_html=body,
        append_opt_out=True,
    )
    assert len(rendered.inline_images) == 1
    cid = rendered.inline_images[0].cid
    assert rendered.inline_images[0].data == base64.b64decode(TINY_PNG_B64)
    assert "data:image/png;base64" not in rendered.html_body
    assert f"cid:{cid}" in rendered.html_body
    # CSS inlined without style tags or flexbox/grid
    assert "<style" not in rendered.html_body.lower()
    assert "text-align:center" in rendered.html_body.replace(" ", "").lower()
    assert "display:flex" not in rendered.html_body.lower()
    assert "display:grid" not in rendered.html_body.lower()
    # Preview restores data URI for browser iframe display
    assert "data:image/png;base64" in rendered.preview_html
    assert "Unsubscribe" in rendered.html_body


def test_duplicate_inline_images_share_single_cid() -> None:
    html_in = (
        f'<img src="data:image/png;base64,{TINY_PNG_B64}">'
        f'<img src="data:image/png;base64,{TINY_PNG_B64}">'
    )
    out_html, imgs, _ = extract_inline_cid_images(html_in)
    assert len(imgs) == 1
    assert out_html.count(f"cid:{imgs[0].cid}") == 2
