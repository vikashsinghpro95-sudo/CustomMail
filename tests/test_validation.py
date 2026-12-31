"""Tests for recipient validation, broken greetings, placeholders, and attachments."""

from __future__ import annotations

import time
from pathlib import Path

from app.models import RecipientRow
from app.validation import (
    estimate_duration_seconds,
    find_broken_greeting_rows,
    find_unresolved_placeholders,
    inspect_attachments,
    is_valid_email,
    validate_recipients,
)


def test_email_validation_rules() -> None:
    assert is_valid_email("alice.smith+tag@sub.company.co.uk") is True
    assert is_valid_email("") is False
    assert is_valid_email("not-an-email") is False
    assert is_valid_email("alice@localhost") is False
    assert is_valid_email("alice..bob@example.com") is False
    assert is_valid_email("alice@example.com\nBcc:evil@x.com") is False
    assert is_valid_email("alice @example.com") is False


def test_validate_recipients_counts_invalid_missing_duplicates_and_suppressed() -> None:
    rows = [
        ["Alice@Example.com", "Subj 1", "Dear", "Alice"],
        ["alice@example.com", "Subj 2", "Dear", "Alice 2"],  # duplicate
        ["bad-email", "", "Hi", "Bob"],  # invalid email + missing subject
        ["", "No Email", "Hi", "Carol"],  # missing email
        ["optedout@example.com", "Hello", "Hi", "Dave"],  # suppressed
        ["", "", "", ""],  # trailing blank ignored
    ]
    res = validate_recipients(rows, suppressed_emails={"optedout@example.com"})
    assert res["active_rows"] == 5
    assert res["valid_rows"] == 1  # optedout row is valid format, just suppressed
    assert res["eligible_rows"] == 0  # alice dup excluded, optedout excluded
    assert res["invalid_email_rows"] == 1
    assert res["empty_required_rows"] == 2
    assert res["duplicate_rows"] == 2
    assert res["unique_duplicate_addresses"] == 1
    assert res["suppressed_rows"] == 1
    assert res["has_errors"] is True


def test_validate_5000_rows_fast() -> None:
    rows = [[f"user{i}@example.com", f"Subject {i}", "Dear", f"User {i}"] for i in range(5000)]
    t0 = time.monotonic()
    res = validate_recipients(rows)
    elapsed = time.monotonic() - t0
    assert res["active_rows"] == 5000
    assert res["eligible_rows"] == 5000
    assert res["has_errors"] is False
    assert elapsed < 0.5


def test_broken_greetings_and_unresolved_placeholders() -> None:
    rows = [
        RecipientRow(0, "a@example.com", "S1", "Dear", ""),
        RecipientRow(1, "b@example.com", "S2", "Hi", "Bob"),
    ]
    broken = find_broken_greeting_rows(rows, "{{Salutation}} {{Name}},")
    assert len(broken) == 1
    assert broken[0]["row"] == 0
    assert broken[0]["missing_fields"] == ["Name"]

    # If Salutation isn't in greeting template, missing Salutation is NOT broken
    rows2 = [RecipientRow(0, "a@example.com", "S1", "", "Alice")]
    assert find_broken_greeting_rows(rows2, "Hello {{Name}},") == []

    unknown = find_unresolved_placeholders("Hi {{Name}},", "<p>{{Company}} {{UnknownToken}}</p>")
    assert unknown == ["{{Company}}", "{{UnknownToken}}"]


def test_inspect_attachments_and_duration_estimate(tmp_path: Path) -> None:
    f1 = tmp_path / "doc.txt"
    f1.write_bytes(b"a" * 2048)
    missing = tmp_path / "missing.pdf"

    info = inspect_attachments([str(f1), str(missing)], warn_threshold_mb=20)
    assert info["all_exist"] is False
    assert info["missing_paths"] == [str(missing)]
    assert info["total_bytes"] == 2048

    # 101 recipients: 100 delays * 30s + 2 batch pauses * 600s = 4200s
    est = estimate_duration_seconds(101, 20, 40, 50, 10)
    assert est == 4200
