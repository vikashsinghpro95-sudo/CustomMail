"""Excel (.xlsx) and CSV import/export, column mapping, and template generation."""

from __future__ import annotations

import csv
import datetime as dt
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

CANONICAL_COLUMNS = ("email", "subject", "salutation", "name")
HEADER_TITLES = ("Email", "Subject", "Salutation", "Name")

COLUMN_ALIASES: dict[str, set[str]] = {
    "email": {"email", "e-mail", "email address", "mail", "recipient", "to", "address"},
    "subject": {"subject", "email subject", "subject line", "title", "topic"},
    "salutation": {"salutation", "greeting", "prefix", "honorific", "dear"},
    "name": {"name", "full name", "first name", "recipient name", "contact", "person"},
}


def _cell_to_text(value: Any) -> str:
    """Convert any spreadsheet cell value into trimmed plain text."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip()
    if isinstance(value, (dt.datetime, dt.date)):
        return value.isoformat()
    return str(value).strip()


def _read_tabular_rows(file_path: Path) -> list[list[str]]:
    suffix = file_path.suffix.lower()
    if suffix == ".xlsx":
        wb = load_workbook(filename=file_path, read_only=True, data_only=True)
        try:
            ws = wb.active
            rows: list[list[str]] = []
            for raw_row in ws.iter_rows(values_only=True):
                row_strs = [_cell_to_text(cell) for cell in raw_row]
                if any(row_strs):
                    rows.append(row_strs)
            return rows
        finally:
            wb.close()

    if suffix == ".csv":
        raw_bytes = file_path.read_bytes()
        decoded = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                decoded = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if decoded is None:
            decoded = raw_bytes.decode("utf-8", errors="replace")

        sample = decoded[:4096]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel

        reader = csv.reader(decoded.splitlines(), dialect=dialect)
        rows = []
        for raw_row in reader:
            row_strs = [_cell_to_text(cell) for cell in raw_row]
            if any(row_strs):
                rows.append(row_strs)
        return rows

    raise ValueError(f"Unsupported file type '{file_path.suffix}'. Choose .xlsx or .csv.")


def guess_column_mapping(headers: list[str]) -> dict[str, int | None]:
    """Guess best source column index (0-based) for Email, Subject, Salutation, Name."""
    mapping: dict[str, int | None] = {col: None for col in CANONICAL_COLUMNS}
    used_indices: set[int] = set()

    normalized = [h.strip().lower().replace("_", " ") for h in headers]

    # Exact alias match pass
    for target in CANONICAL_COLUMNS:
        aliases = COLUMN_ALIASES[target]
        for idx, name in enumerate(normalized):
            if idx in used_indices:
                continue
            if name in aliases:
                mapping[target] = idx
                used_indices.add(idx)
                break

    # Substring fallback pass
    for target in CANONICAL_COLUMNS:
        if mapping[target] is not None:
            continue
        for idx, name in enumerate(normalized):
            if idx in used_indices:
                continue
            if target in name:
                mapping[target] = idx
                used_indices.add(idx)
                break

    return mapping


def inspect_import_file(file_path: str | Path) -> dict[str, Any]:
    """Read file headers, guessed column mapping, and first 5 sample rows."""
    path = Path(file_path).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"File not found: {path}")

    rows = _read_tabular_rows(path)
    if not rows:
        return {
            "path": str(path),
            "file_name": path.name,
            "total_rows": 0,
            "headers": [],
            "mapping": {col: None for col in CANONICAL_COLUMNS},
            "preview_rows": [],
            "has_header_guess": True,
        }

    max_cols = max(len(r) for r in rows)
    padded = [r + [""] * (max_cols - len(r)) for r in rows]
    first_row = padded[0]
    has_header_guess = not any("@" in cell for cell in first_row)

    headers = [
        cell if cell else f"Column {i + 1}"
        for i, cell in enumerate(first_row)
    ] if has_header_guess else [f"Column {i + 1}" for i in range(max_cols)]

    mapping = guess_column_mapping(headers)
    if not has_header_guess and all(v is None for v in mapping.values()):
        for idx, col in enumerate(CANONICAL_COLUMNS):
            if idx < max_cols:
                mapping[col] = idx

    data_rows = padded[1:] if has_header_guess else padded
    return {
        "path": str(path),
        "file_name": path.name,
        "total_rows": len(data_rows),
        "headers": headers,
        "mapping": mapping,
        "preview_rows": data_rows[:5],
        "has_header_guess": has_header_guess,
    }


def apply_import_mapping(
    file_path: str | Path,
    mapping: dict[str, int | None],
    has_header: bool = True,
) -> list[list[str]]:
    """Extract normalized 4-column [Email, Subject, Salutation, Name] rows from a file."""
    path = Path(file_path).expanduser().resolve()
    rows = _read_tabular_rows(path)
    if not rows:
        return []

    source_rows = rows[1:] if has_header else rows
    result: list[list[str]] = []
    for raw_row in source_rows:
        out_row: list[str] = []
        for col in CANONICAL_COLUMNS:
            idx = mapping.get(col)
            if idx is not None and 0 <= int(idx) < len(raw_row):
                out_row.append(raw_row[int(idx)].strip())
            else:
                out_row.append("")
        if any(out_row):
            result.append(out_row)
    return result


def export_recipients_file(file_path: str | Path, rows: list[list[str]]) -> Path:
    """Export 4-column recipient rows to .xlsx or .csv."""
    path = Path(file_path).expanduser().resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    suffix = path.suffix.lower()

    clean_rows = [
        [str(r[i]).strip() if i < len(r) and r[i] is not None else "" for i in range(4)]
        for r in rows
    ]
    clean_rows = [r for r in clean_rows if any(r)]

    if suffix == ".csv":
        with path.open("w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.writer(fh)
            writer.writerow(list(HEADER_TITLES))
            writer.writerows(clean_rows)
        return path

    if suffix != ".xlsx":
        path = path.with_suffix(".xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "Recipients"
    ws.append(list(HEADER_TITLES))

    header_font = Font(bold=True, color="111827")
    header_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")

    for row in clean_rows:
        ws.append(row)

    # Mark all data cells as plain text format '@'
    for row_cells in ws.iter_rows(min_row=2, max_row=max(2, len(clean_rows) + 1), min_col=1, max_col=4):
        for cell in row_cells:
            cell.number_format = "@"

    widths = (30, 36, 16, 24)
    for col_letter, width in zip(("A", "B", "C", "D"), widths):
        ws.column_dimensions[col_letter].width = width

    wb.save(path)
    return path


def create_blank_template(file_path: str | Path) -> Path:
    """Create a blank Excel template with the four required text columns."""
    path = Path(file_path).expanduser().resolve()
    if path.suffix.lower() != ".xlsx":
        path = path.with_suffix(".xlsx")
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Recipients"
    ws.append(list(HEADER_TITLES))

    header_font = Font(bold=True, color="111827")
    header_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")

    # Pre-format first 100 rows as text '@'
    for row_idx in range(2, 102):
        for col_idx in range(1, 5):
            ws.cell(row=row_idx, column=col_idx).number_format = "@"

    for col_letter, width in zip(("A", "B", "C", "D"), (30, 36, 16, 24)):
        ws.column_dimensions[col_letter].width = width

    wb.save(path)
    return path


def export_campaign_history_xlsx(
    file_path: str | Path,
    campaign: dict[str, Any],
    rows: list[dict[str, Any]],
) -> Path:
    """Export a past campaign summary and per-row statuses to an Excel workbook."""
    path = Path(file_path).expanduser().resolve()
    if path.suffix.lower() != ".xlsx":
        path = path.with_suffix(".xlsx")
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws_rows = wb.active
    ws_rows.title = "Delivery Results"
    headers = ["Row #", "Email", "Subject", "Salutation", "Name", "Status", "Finished At", "Error Message"]
    ws_rows.append(headers)

    header_font = Font(bold=True, color="111827")
    header_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    for cell in ws_rows[1]:
        cell.font = header_font
        cell.fill = header_fill

    for r in rows:
        ws_rows.append(
            [
                r.get("row_index", 0) + 1,
                r.get("email", ""),
                r.get("subject", ""),
                r.get("salutation", ""),
                r.get("name", ""),
                r.get("status_label", r.get("status", "")),
                r.get("finished_at") or r.get("started_at") or "",
                r.get("error_message") or "",
            ]
        )

    for col_letter, width in zip(("A", "B", "C", "D", "E", "F", "G", "H"), (8, 28, 32, 14, 22, 22, 24, 40)):
        ws_rows.column_dimensions[col_letter].width = width

    ws_meta = wb.create_sheet("Campaign Summary")
    summary_items = [
        ("Campaign ID", campaign.get("id", "")),
        ("Created At", campaign.get("created_at", "")),
        ("Mode", campaign.get("mode_label", "")),
        ("Account", campaign.get("account_name") or "Default / Simulator"),
        ("Status", campaign.get("status", "")),
        ("Total Rows", campaign.get("total_rows", 0)),
        ("Sent / Handed", campaign.get("sent_count", 0)),
        ("Failed", campaign.get("failed_count", 0)),
        ("Skipped", campaign.get("skipped_count", 0)),
        ("Unknown", campaign.get("unknown_count", 0)),
    ]
    for k, v in summary_items:
        ws_meta.append([k, v])
    ws_meta.column_dimensions["A"].width = 20
    ws_meta.column_dimensions["B"].width = 40

    wb.save(path)
    return path
