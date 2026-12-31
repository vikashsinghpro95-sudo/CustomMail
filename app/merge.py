"""Placeholder substitution, Quill HTML normalization, CID extraction, and CSS inlining."""

from __future__ import annotations

import base64
import hashlib
import html
import logging
import re
from dataclasses import dataclass, field
from html.parser import HTMLParser
from typing import Callable

from premailer import Premailer

from app.models import DEFAULT_OPT_OUT_TEXT, RecipientRow

logger = logging.getLogger("cutommail.merge")

DATA_IMG_SRC_RE = re.compile(
    r'(<img\b[^>]*?\bsrc\s*=\s*)(["\'])(data:image/([a-zA-Z0-9.+-]+);base64,([^"\']+))\2',
    re.IGNORECASE,
)

# Quill emits classes like ql-align-center, ql-size-large, ql-font-serif, ql-indent-1
QUILL_COMPAT_CSS = """
body {
  margin: 0;
  padding: 0;
  font-family: Calibri, "Segoe UI", Arial, Helvetica, sans-serif;
  font-size: 14px;
  line-height: 1.5;
  color: #1f2937;
}
p {
  margin: 0 0 10px 0;
}
ul, ol {
  margin: 0 0 12px 0;
  padding-left: 24px;
}
li {
  margin: 0 0 4px 0;
}
a {
  color: #2563eb;
  text-decoration: underline;
}
img {
  max-width: 100%;
  height: auto;
  border: 0;
}
.ql-align-center { text-align: center; }
.ql-align-right { text-align: right; }
.ql-align-justify { text-align: justify; }
.ql-size-small { font-size: 12px; }
.ql-size-large { font-size: 18px; }
.ql-size-huge { font-size: 24px; }
.ql-font-serif { font-family: Georgia, "Times New Roman", serif; }
.ql-font-monospace { font-family: Consolas, "Courier New", monospace; }
.ql-indent-1 { padding-left: 24px; }
.ql-indent-2 { padding-left: 48px; }
.ql-indent-3 { padding-left: 72px; }
.ql-indent-4 { padding-left: 96px; }
.cm-greeting {
  margin: 0 0 12px 0;
}
.cm-opt-out {
  margin: 20px 0 0 0;
  padding-top: 12px;
  border-top: 1px solid #e5e7eb;
  font-size: 12px;
  color: #6b7280;
}
"""

PLACEHOLDER_TOKEN_RE = re.compile(r"\{\{\s*(Salutation|Name|Email|Subject)\s*\}\}", re.IGNORECASE)


@dataclass(slots=True)
class InlineImage:
    """Extracted inline image ready to be attached with Content-ID (CID)."""

    cid: str
    filename: str
    mime_type: str
    data: bytes


@dataclass(slots=True)
class RenderedEmail:
    """Final merged email payload for one recipient."""

    to_email: str
    subject: str
    html_body: str
    preview_html: str
    plain_body: str
    inline_images: list[InlineImage] = field(default_factory=list)


class _PlainTextExtractor(HTMLParser):
    """Minimal HTML-to-plain-text converter for MIME alternative fallback."""

    def __init__(self) -> None:
        super().__init__()
        self._parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag in {"br"}:
            self._parts.append("\n")
        elif tag in {"li"}:
            self._parts.append("\n• ")

    def handle_endtag(self, tag: str) -> None:
        if tag in {"p", "div", "h1", "h2", "h3", "h4", "ul", "ol", "blockquote"}:
            self._parts.append("\n")

    def handle_data(self, data: str) -> None:
        self._parts.append(data)

    def get_text(self) -> str:
        raw = "".join(self._parts)
        raw = re.sub(r"\n{3,}", "\n\n", raw)
        return raw.strip()


def sanitize_subject(subject: str) -> str:
    """Strip line breaks and trim whitespace from email subjects."""
    return re.sub(r"[\r\n]+", " ", subject or "").strip()


def substitute_placeholders(
    template: str,
    row: RecipientRow,
    *,
    escape_html: bool,
) -> str:
    """Replace {{Salutation}}, {{Name}}, {{Email}}, {{Subject}} in a template."""
    values = {
        "salutation": row.salutation,
        "name": row.name,
        "email": row.email,
        "subject": sanitize_subject(row.subject),
    }

    def _replace(match: re.Match[str]) -> str:
        key = match.group(1).strip().lower()
        val = values.get(key, "")
        return html.escape(val, quote=True) if escape_html else val

    return PLACEHOLDER_TOKEN_RE.sub(_replace, template or "")


def normalize_quill_html(raw_html: str) -> str:
    """Convert stray Quill getSemanticHTML() NBSPs back to normal spaces without collapsing intended spacing."""
    if not raw_html:
        return ""

    # Normalize literal U+00A0 to entity first so one logic handles both
    text = raw_html.replace("\u00a0", "&nbsp;")

    # 1. Preserve intentionally blank lines: <p>&nbsp;</p> -> <p><br></p>
    text = re.sub(r"<p>\s*(?:&nbsp;)+\s*</p>", "<p><br></p>", text, flags=re.IGNORECASE)

    # 2. Replace runs of spaces / &nbsp; intelligently:
    #    - Single isolated &nbsp; (not adjacent to space or another &nbsp;) becomes normal ' '
    #    - Multi-space runs (e.g. ' &nbsp;' or '&nbsp;&nbsp;') keep normal leading space + remaining &nbsp;
    def _normalize_space_run(match: re.Match[str]) -> str:
        run = match.group(0)
        count = len(re.findall(r"&nbsp;| ", run))
        if count <= 1:
            return " "
        return " " + ("&nbsp;" * (count - 1))

    # Do not modify inside HTML tags (<...>): split tags vs text nodes
    parts = re.split(r"(<[^>]+>)", text)
    normalized_parts: list[str] = []
    for part in parts:
        if part.startswith("<") and part.endswith(">"):
            normalized_parts.append(part)
        else:
            # Normalize runs that contain at least one &nbsp;
            normalized_parts.append(
                re.sub(r"(?:&nbsp;| )+", lambda m: _normalize_space_run(m) if "&nbsp;" in m.group(0) else m.group(0), part)
            )

    return "".join(normalized_parts).strip()


def extract_inline_cid_images(html_content: str) -> tuple[str, list[InlineImage], dict[str, str]]:
    """Replace base64 data-URI images with cid: references and return extracted binary payloads."""
    images: list[InlineImage] = []
    cid_to_data_uri: dict[str, str] = {}
    seen_hashes: dict[str, str] = {}

    def _replace(match: re.Match[str]) -> str:
        prefix, quote, full_data_uri, subtype_raw, b64_data = match.groups()
        subtype = subtype_raw.lower().split("+")[0]
        ext = "jpg" if subtype == "jpeg" else subtype
        mime_type = f"image/{subtype_raw.lower()}"

        try:
            raw_bytes = base64.b64decode(b64_data, validate=False)
        except Exception:
            return match.group(0)

        digest = hashlib.sha256(raw_bytes).hexdigest()[:12]
        if digest in seen_hashes:
            cid = seen_hashes[digest]
        else:
            idx = len(images) + 1
            cid = f"img_{idx}_{digest}@cutommail.local"
            seen_hashes[digest] = cid
            images.append(
                InlineImage(
                    cid=cid,
                    filename=f"inline_{idx}.{ext}",
                    mime_type=mime_type,
                    data=raw_bytes,
                )
            )
            cid_to_data_uri[cid] = full_data_uri

        return f"{prefix}{quote}cid:{cid}{quote}"

    cid_html = DATA_IMG_SRC_RE.sub(_replace, html_content)
    return cid_html, images, cid_to_data_uri


def inline_css_for_outlook(inner_html: str) -> str:
    """Wrap body in simple Outlook-Word-safe markup and inline all CSS via premailer."""
    document = (
        "<!DOCTYPE html><html><head><meta charset=\"UTF-8\">"
        f"<style>{QUILL_COMPAT_CSS}</style>"
        "</head><body>"
        "<table role=\"presentation\" width=\"100%\" cellpadding=\"0\" cellspacing=\"0\" border=\"0\">"
        "<tr><td style=\"font-family: Calibri, 'Segoe UI', Arial, sans-serif; font-size: 14px; line-height: 1.5; color: #1f2937;\">"
        f"{inner_html}"
        "</td></tr></table>"
        "</body></html>"
    )
    transformer = Premailer(
        document,
        allow_network=False,
        allow_loading_external_files=False,
        preserve_inline_attachments=True,
        preserve_handlebar_syntax=True,
        keep_style_tags=False,
        remove_classes=True,
        disable_validation=True,
        cssutils_logging_level=logging.CRITICAL,
    )
    return transformer.transform()


def html_to_plain_text(html_content: str) -> str:
    """Extract clean readable plain text from HTML body."""
    parser = _PlainTextExtractor()
    parser.feed(html_content)
    parser.close()
    return parser.get_text()


def render_email_for_recipient(
    row: RecipientRow,
    greeting_template: str,
    body_html: str,
    *,
    append_opt_out: bool = True,
    opt_out_text: str = DEFAULT_OPT_OUT_TEXT,
) -> RenderedEmail:
    """Render subject, HTML body with CID images and inlined CSS, preview HTML, and plain text."""
    # Subject strips line breaks and allows placeholders without HTML escaping
    merged_subject = sanitize_subject(
        substitute_placeholders(row.subject, row, escape_html=False)
    )

    # Greeting is plain template text -> HTML-escaped values -> wrapped in <p class="cm-greeting">
    greeting_merged = substitute_placeholders(greeting_template.strip(), row, escape_html=True)
    # Collapse double spaces when user had e.g. missing optional whitespace, keeping visible structure
    greeting_html = f'<p class="cm-greeting">{greeting_merged}</p>' if greeting_merged else ""

    # Body from Quill 2 getSemanticHTML()
    normalized_body = normalize_quill_html(body_html)
    merged_body = substitute_placeholders(normalized_body, row, escape_html=True)

    opt_out_html = ""
    if append_opt_out and opt_out_text.strip():
        opt_out_html = f'<p class="cm-opt-out">{html.escape(opt_out_text.strip(), quote=True)}</p>'

    combined_inner = f"{greeting_html}{merged_body}{opt_out_html}"
    cid_ready_inner, inline_images, cid_to_data = extract_inline_cid_images(combined_inner)
    final_html = inline_css_for_outlook(cid_ready_inner)

    # For in-app iframe preview, swap cid: back to data: URIs so WebKit/WebView2 displays inline images
    preview_html = final_html
    for cid, data_uri in cid_to_data.items():
        preview_html = preview_html.replace(f"cid:{cid}", data_uri)

    plain_body = html_to_plain_text(final_html)
    return RenderedEmail(
        to_email=row.email.strip(),
        subject=merged_subject,
        html_body=final_html,
        preview_html=preview_html,
        plain_body=plain_body,
        inline_images=inline_images,
    )
