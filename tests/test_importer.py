"""Tests for Excel/CSV import mapping, text preservation, templates, and history export."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook

from app.importer import (
    apply_import_mapping,
    create_blank_template,
    export_campaign_history_xlsx,
    export_recipients_file,
    inspect_import_file,
)


def test_csv_import_mapping_and_text_trimming(tmp_path: Path) -> None:
    csv_file = tmp_path / "contacts.csv"
    csv_file.write_text(
        "Full Name,E-mail,Topic,Prefix\n"
        " Alice Smith , alice@example.com ,  Q1 Update , Dear \n"
        " Bob , bob@example.com , Follow up , Hi \n",
        encoding="utf-8",
    )

    info = inspect_import_file(csv_file)
    assert info["total_rows"] == 2
    assert info["has_header_guess"] is True
    assert info["mapping"]["email"] == 1
    assert info["mapping"]["name"] == 0

    rows = apply_import_mapping(csv_file, info["mapping"], has_header=True)
    assert rows == [
        ["alice@example.com", "Q1 Update", "Dear", "Alice Smith"],
        ["bob@example.com", "Follow up", "Hi", "Bob"],
    ]


def test_xlsx_preserves_numbers_as_text_and_exports_template(tmp_path: Path) -> None:
    src = tmp_path / "in.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Email", "Subject", "Salutation", "Name"])
    ws.append(["zip@example.com", 12345, "Hi", "007 Bond"])
    wb.save(src)

    info = inspect_import_file(src)
    rows = apply_import_mapping(src, info["mapping"], has_header=True)
    assert rows == [["zip@example.com", "12345", "Hi", "007 Bond"]]

    out_xlsx = export_recipients_file(tmp_path / "out.xlsx", rows)
    assert out_xlsx.is_file()

    tpl = create_blank_template(tmp_path / "tpl.xlsx")
    assert tpl.is_file()
    tpl_info = inspect_import_file(tpl)
    assert tpl_info["headers"] == ["Email", "Subject", "Salutation", "Name"]


def test_history_export_and_sample_file(tmp_path: Path) -> None:
    sample = Path(__file__).resolve().parent.parent / "sample_recipients.xlsx"
    assert sample.is_file()
    info = inspect_import_file(sample)
    assert info["total_rows"] == 5

    report = export_campaign_history_xlsx(
        tmp_path / "report.xlsx",
        campaign={
            "id": 7,
            "created_at": "2026-12-30T12:00:00+00:00",
            "mode_label": "Simulation mode",
            "status": "completed",
            "total_rows": 1,
            "sent_count": 1,
            "failed_count": 0,
            "skipped_count": 0,
            "unknown_count": 0,
        },
        rows=[
            {
                "row_index": 0,
                "email": "a@example.com",
                "subject": "Hello",
                "salutation": "Hi",
                "name": "Alice",
                "status": "sent",
                "status_label": "Handed to Outlook",
                "finished_at": "2026-12-30T12:00:05+00:00",
                "error_message": "",
            }
        ],
    )
    assert report.is_file()
