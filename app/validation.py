"""Recipient, placeholder, attachment, and pre-flight validation logic."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from app.models import ALLOWED_PLACEHOLDERS, AttachmentItem, RecipientRow

# Practical strict RFC-style email pattern: rejects spaces, line breaks, double dots, missing TLD
EMAIL_REGEX = re.compile(
    r"^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+$"
)
PLACEHOLDER_REGEX = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def is_valid_email(address: str) -> bool:
    """Validate an email address string cleanly."""
    cleaned = (address or "").strip()
    if not cleaned or len(cleaned) > 254:
        return False
    if any(ch in cleaned for ch in ("\r", "\n", "\t", " ")):
        return False
    local, _, domain = cleaned.partition("@")
    if not local or not domain or len(local) > 64:
        return False
    if ".." in local or ".." in domain or local.startswith(".") or local.endswith("."):
        return False
    if not EMAIL_REGEX.match(cleaned):
        return False
    tld = domain.rsplit(".", 1)[-1]
    if len(tld) < 2:
        return False
    return True


def normalize_rows(raw_rows: list[Any]) -> list[RecipientRow]:
    """Convert raw grid arrays/dicts into RecipientRow objects, stripping trailing blanks."""
    rows = [RecipientRow.from_raw(idx, raw) for idx, raw in enumerate(raw_rows)]
    while rows and rows[-1].is_completely_empty():
        rows.pop()
    return rows


def validate_recipients(
    raw_rows: list[Any],
    suppressed_emails: set[str] | None = None,
) -> dict[str, Any]:
    """Validate all active recipient rows and return counts + per-cell error map."""
    rows = normalize_rows(raw_rows)
    suppressed = {e.strip().lower() for e in (suppressed_emails or set()) if e.strip()}

    email_counts: dict[str, int] = {}
    for row in rows:
        if not row.is_completely_empty() and row.email:
            key = row.email.lower()
            email_counts[key] = email_counts.get(key, 0) + 1

    row_issues: list[dict[str, Any]] = []
    invalid_email_rows = 0
    empty_required_rows = 0
    duplicate_rows = 0
    suppressed_rows = 0
    valid_rows = 0
    active_rows = 0

    for row in rows:
        if row.is_completely_empty():
            # Interior completely empty row counts as missing required email/subject
            empty_required_rows += 1
            active_rows += 1
            row_issues.append(
                {
                    "row": row.row_index,
                    "email_error": "Email is required.",
                    "subject_error": "Subject is required.",
                    "duplicate": False,
                    "suppressed": False,
                }
            )
            continue

        active_rows += 1
        email_error = ""
        subject_error = ""
        is_dup = False
        is_sup = False

        if not row.email:
            email_error = "Email is required."
        elif not is_valid_email(row.email):
            email_error = "Invalid email format."

        if not row.subject:
            subject_error = "Subject is required."

        if row.email and email_counts.get(row.email.lower(), 0) > 1:
            is_dup = True
            if not email_error:
                email_error = "Duplicate email address."

        if row.email and row.email.lower() in suppressed:
            is_sup = True
            suppressed_rows += 1

        if email_error or subject_error:
            if email_error == "Invalid email format.":
                invalid_email_rows += 1
            if not row.email or not row.subject:
                empty_required_rows += 1
            if is_dup:
                duplicate_rows += 1
        else:
            valid_rows += 1

        if email_error or subject_error or is_dup or is_sup:
            row_issues.append(
                {
                    "row": row.row_index,
                    "email_error": email_error,
                    "subject_error": subject_error,
                    "duplicate": is_dup,
                    "suppressed": is_sup,
                }
            )

    unique_duplicate_addresses = sum(1 for cnt in email_counts.values() if cnt > 1)
    eligible_rows = sum(
        1
        for row in rows
        if not row.is_completely_empty()
        and row.email
        and is_valid_email(row.email)
        and row.subject
        and email_counts.get(row.email.lower(), 0) == 1
        and row.email.lower() not in suppressed
    )

    return {
        "active_rows": active_rows,
        "valid_rows": valid_rows,
        "eligible_rows": eligible_rows,
        "invalid_email_rows": invalid_email_rows,
        "empty_required_rows": empty_required_rows,
        "duplicate_rows": duplicate_rows,
        "unique_duplicate_addresses": unique_duplicate_addresses,
        "suppressed_rows": suppressed_rows,
        "row_issues": row_issues,
        "has_errors": (
            invalid_email_rows > 0
            or empty_required_rows > 0
            or duplicate_rows > 0
            or active_rows == 0
        ),
    }


def find_unresolved_placeholders(*texts: str) -> list[str]:
    """Return sorted list of unknown {{Token}} placeholders found in templates."""
    allowed_lower = {p.lower() for p in ALLOWED_PLACEHOLDERS}
    unknown: list[str] = []
    seen: set[str] = set()
    for text in texts:
        if not text:
            continue
        for match in PLACEHOLDER_REGEX.finditer(text):
            token_name = match.group(1).strip()
            if token_name.lower() not in allowed_lower:
                raw_token = f"{{{{{token_name}}}}}"
                if raw_token not in seen:
                    seen.add(raw_token)
                    unknown.append(raw_token)
    return unknown


def find_broken_greeting_rows(
    rows: list[RecipientRow],
    greeting_template: str,
) -> list[dict[str, Any]]:
    """Flag rows where placeholders referenced in the greeting template are empty."""
    template = (greeting_template or "").strip()
    if not template:
        return []

    referenced = {
        m.group(1).strip().lower()
        for m in PLACEHOLDER_REGEX.finditer(template)
        if m.group(1).strip().lower() in {"salutation", "name", "email", "subject"}
    }
    if not referenced:
        return []

    broken: list[dict[str, Any]] = []
    for row in rows:
        if row.is_completely_empty():
            continue
        missing_fields: list[str] = []
        if "salutation" in referenced and not row.salutation:
            missing_fields.append("Salutation")
        if "name" in referenced and not row.name:
            missing_fields.append("Name")
        if "email" in referenced and not row.email:
            missing_fields.append("Email")
        if "subject" in referenced and not row.subject:
            missing_fields.append("Subject")

        if missing_fields:
            broken.append(
                {
                    "row": row.row_index,
                    "email": row.email,
                    "missing_fields": missing_fields,
                }
            )
    return broken


def inspect_attachments(
    paths: list[str],
    warn_threshold_mb: int = 20,
) -> dict[str, Any]:
    """Re-verify attachment existence and total byte size on disk."""
    items: list[AttachmentItem] = []
    total_bytes = 0
    missing_paths: list[str] = []

    for raw in paths:
        p = Path(raw).expanduser()
        exists = p.is_file()
        size = p.stat().st_size if exists else 0
        total_bytes += size
        if not exists:
            missing_paths.append(str(raw))
        items.append(
            AttachmentItem(
                path=str(raw),
                name=p.name or str(raw),
                size_bytes=size,
                exists=exists,
            )
        )

    total_mb = total_bytes / (1024 * 1024)
    return {
        "items": [i.to_dict() for i in items],
        "total_bytes": total_bytes,
        "total_mb": round(total_mb, 2),
        "exceeds_warning": total_mb > float(warn_threshold_mb),
        "warn_threshold_mb": warn_threshold_mb,
        "missing_paths": missing_paths,
        "all_exist": len(missing_paths) == 0,
    }


def estimate_duration_seconds(
    recipient_count: int,
    min_delay: int,
    max_delay: int,
    batch_size: int,
    batch_pause_minutes: int,
) -> int:
    """Estimate total campaign duration in seconds from pacing settings."""
    if recipient_count <= 0:
        return 0
    if recipient_count == 1:
        return 0
    avg_delay = (max(3, min_delay) + max(3, max_delay)) / 2.0
    delay_total = (recipient_count - 1) * avg_delay
    num_pauses = (recipient_count - 1) // max(1, batch_size)
    pause_total = num_pauses * max(0, batch_pause_minutes) * 60
    return int(round(delay_total + pause_total))
