"""
CSV & Excel Cleaner + Report Generator
--------------------------------------
Merges messy CSV (and .xlsx, when openpyxl is installed) files, standardizes
headers and cell formats, removes blank rows and duplicates, quarantines
invalid rows with clear error reasons, and exports both clean CSV files and
a styled multi-sheet Excel report.

Zero external packages are required for CSV processing.
Install openpyxl (`pip install openpyxl`) to enable .xlsx input/output.
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import Counter
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

# Optional Excel support
try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


# Maps common messy header variations to one consistent column name.
# Add extra aliases here when adapting this script for a client's files.
HEADER_ALIASES: dict[str, str] = {
    "full_name": "name",
    "customer_name": "name",
    "client_name": "name",
    "contact_name": "name",
    "name": "name",
    "e_mail": "email",
    "e_mail_address": "email",
    "email_address": "email",
    "mail": "email",
    "email": "email",
    "phone_number": "phone",
    "mobile": "phone",
    "tel": "phone",
    "telephone": "phone",
    "phone": "phone",
    "organization": "company",
    "org": "company",
    "business": "company",
    "company_name": "company",
    "company": "company",
    "deal_value": "amount",
    "deal_amount": "amount",
    "value": "amount",
    "price": "amount",
    "revenue": "amount",
    "amount": "amount",
    "signup_date": "date",
    "sign_up_date": "date",
    "created_at": "date",
    "created_date": "date",
    "date_added": "date",
    "date": "date",
    "stage": "status",
    "lead_status": "status",
    "status": "status",
    "source": "notes",
    "comments": "notes",
    "notes": "notes",
}

CANONICAL_ORDER = ["name", "email", "phone", "company", "amount", "date", "status", "notes"]

EMAIL_PATTERN = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")

DATE_FORMATS = [
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%Y.%m.%d",
    "%m/%d/%Y",
    "%d-%m-%Y",
    "%d/%m/%Y",
    "%m-%d-%Y",
    "%b %d %Y",
    "%B %d %Y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%d %b %Y",
    "%d %B %Y",
]

MISSING_TOKENS = {"", "-", "--", "n/a", "na", "none", "null", "nil", "unknown"}


def normalize_header(raw_header: str) -> str:
    """Turn a messy column header into a normalized canonical field name."""
    cleaned = re.sub(r"[^a-zA-Z0-9]+", "_", raw_header.strip().lower()).strip("_")
    return HEADER_ALIASES.get(cleaned, cleaned or "unnamed")


def clean_whitespace(value: Any) -> str:
    """Convert any cell value to a trimmed string with collapsed internal spaces."""
    if value is None:
        return ""
    text = str(value).replace("\u00a0", " ")
    return re.sub(r"\s+", " ", text).strip()


def clean_title(value: str) -> str:
    """Title-case names and companies while keeping short acronyms neat."""
    if not value:
        return ""
    keep_upper = {"LLC", "USA", "UK", "AI", "IT", "HR", "CIA", "CEO"}
    parts: list[str] = []
    for word in value.split(" "):
        stripped = word.strip(".,")
        if stripped.upper() in keep_upper:
            parts.append(word.upper())
        else:
            parts.append(word.capitalize())
    return " ".join(parts)


def clean_email(raw_email: str) -> tuple[str, str | None]:
    """Lowercase and validate email. Returns (cleaned_email, error_message_or_none)."""
    email = clean_whitespace(raw_email).lower()
    if not email:
        return "", "Missing email"
    if not EMAIL_PATTERN.match(email):
        return email, f"Invalid email format: {email}"
    return email, None


def clean_phone(raw_phone: str) -> tuple[str, str | None]:
    """Normalize phone numbers while keeping international prefixes intact."""
    phone = clean_whitespace(raw_phone)
    if not phone:
        return "", None
    has_plus = phone.startswith("+")
    digits = re.sub(r"\D", "", phone)
    if len(digits) < 7 or len(digits) > 15:
        return phone, f"Invalid phone length: {phone}"
    if not has_plus and len(digits) == 10:
        return f"({digits[:3]}) {digits[3:6]}-{digits[6:]}", None
    if has_plus and len(digits) == 11 and digits.startswith("1"):
        return f"+1 ({digits[1:4]}) {digits[4:7]}-{digits[7:]}", None
    return (f"+{digits}" if has_plus else digits), None


def clean_amount(raw_amount: str) -> tuple[Decimal | None, str | None]:
    """Parse messy currency strings like '$1,250.50' or 'USD 900' into Decimal."""
    text = clean_whitespace(raw_amount)
    if text.lower() in MISSING_TOKENS:
        return None, None
    stripped = re.sub(r"(?i)\b(usd|eur|gbp|inr|cad|aud)\b", "", text)
    stripped = stripped.replace("$", "").replace(",", "").replace("€", "").replace("£", "").replace("₹", "").strip()
    try:
        return Decimal(stripped).quantize(Decimal("0.01")), None
    except InvalidOperation:
        return None, f"Invalid amount: {text}"


def clean_date(raw_date: str) -> tuple[str, str | None]:
    """Parse common date strings and return ISO YYYY-MM-DD."""
    text = clean_whitespace(raw_date)
    if text.lower() in MISSING_TOKENS:
        return "", None

    # Handle numeric dates safely when day/month is unambiguous
    numeric_match = re.match(r"^(\d{1,2})([/\-])(\d{1,2})\2(\d{4})$", text)
    if numeric_match:
        first, _, second, year = numeric_match.groups()
        first_i, second_i = int(first), int(second)
        if first_i > 12 and second_i <= 12:
            return f"{year}-{second_i:02d}-{first_i:02d}", None
        if second_i > 12 and first_i <= 12:
            return f"{year}-{first_i:02d}-{second_i:02d}", None

    for fmt in DATE_FORMATS:
        try:
            dt = datetime.strptime(text, fmt)
            return dt.strftime("%Y-%m-%d"), None
        except ValueError:
            continue

    return text, f"Unrecognized date format: {text}"


def read_input_file(file_path: Path) -> list[dict[str, str]]:
    """Read a CSV or XLSX file into a list of normalized dictionaries."""
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        return _read_csv(file_path)
    if suffix in {".xlsx", ".xlsm"}:
        if not HAS_OPENPYXL:
            raise RuntimeError(
                f"Cannot read Excel file '{file_path.name}' without openpyxl. "
                "Install it with: pip install openpyxl"
            )
        return _read_xlsx(file_path)
    raise ValueError(f"Unsupported file type: {file_path.name}")


def _read_csv(file_path: Path) -> list[dict[str, str]]:
    """Read CSV trying UTF-8 with BOM first, falling back to Latin-1."""
    for encoding in ("utf-8-sig", "latin-1"):
        try:
            with file_path.open("r", encoding=encoding, newline="") as fh:
                reader = csv.DictReader(fh)
                if not reader.fieldnames:
                    return []
                normalized_fields = [normalize_header(h or "") for h in reader.fieldnames]
                rows: list[dict[str, str]] = []
                for raw_row in reader:
                    row: dict[str, str] = {}
                    for orig_key, norm_key in zip(reader.fieldnames, normalized_fields):
                        val = clean_whitespace(raw_row.get(orig_key, ""))
                        if norm_key in row and row[norm_key] and not val:
                            continue
                        row[norm_key] = val
                    rows.append(row)
                return rows
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Could not decode CSV file: {file_path}")


def _read_xlsx(file_path: Path) -> list[dict[str, str]]:
    """Read the active sheet of an Excel workbook into normalized dicts."""
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
        if not all_rows:
            return []
        headers = [normalize_header(str(h) if h is not None else "") for h in all_rows[0]]
        rows: list[dict[str, str]] = []
        for raw_vals in all_rows[1:]:
            row: dict[str, str] = {}
            for norm_key, val in zip(headers, raw_vals):
                row[norm_key] = clean_whitespace(val)
            rows.append(row)
        return rows
    finally:
        wb.close()


def process_files(input_paths: list[Path], dedupe_key: str = "email") -> dict[str, Any]:
    """Clean, validate, merge, and deduplicate all input files."""
    cleaned_rows: list[dict[str, Any]] = []
    duplicate_rows: list[dict[str, Any]] = []
    invalid_rows: list[dict[str, Any]] = []
    seen_keys: dict[str, str] = {}
    extra_columns: list[str] = []

    stats = {
        "files_processed": len(input_paths),
        "raw_rows": 0,
        "blank_rows_removed": 0,
        "clean_rows": 0,
        "duplicates_removed": 0,
        "invalid_rows": 0,
        "total_amount": Decimal("0.00"),
        "rows_with_amount": 0,
        "avg_amount": Decimal("0.00"),
        "status_counts": Counter(),
        "source_counts": Counter(),
        "issue_counts": Counter(),
    }

    for path in input_paths:
        rows = read_input_file(path)
        for row_num, raw in enumerate(rows, start=2):
            stats["raw_rows"] += 1

            # Track any extra custom columns beyond CANONICAL_ORDER
            for col in raw:
                if col not in CANONICAL_ORDER and col not in extra_columns:
                    extra_columns.append(col)

            # Skip completely empty / whitespace-only rows
            if not any(raw.values()):
                stats["blank_rows_removed"] += 1
                continue

            issues: list[str] = []

            name = clean_title(raw.get("name", ""))
            email, email_err = clean_email(raw.get("email", ""))
            phone, phone_err = clean_phone(raw.get("phone", ""))
            company = clean_title(raw.get("company", ""))
            amount, amount_err = clean_amount(raw.get("amount", ""))
            date_str, date_err = clean_date(raw.get("date", ""))
            status = clean_whitespace(raw.get("status", "")).title() or "Unknown"
            notes = clean_whitespace(raw.get("notes", ""))

            for err in (email_err, phone_err, amount_err, date_err):
                if err:
                    issues.append(err)
                    stats["issue_counts"][err.split(":")[0]] += 1

            record: dict[str, Any] = {
                "name": name,
                "email": email,
                "phone": phone,
                "company": company,
                "amount": amount,
                "date": date_str,
                "status": status,
                "notes": notes,
                "source_file": path.name,
                "source_row": row_num,
            }
            for col in extra_columns:
                if col in raw:
                    record[col] = raw[col]

            if issues:
                record["issues"] = "; ".join(issues)
                invalid_rows.append(record)
                stats["invalid_rows"] += 1
                continue

            # Deduplicate clean records
            if dedupe_key == "email":
                key_val = email
            else:
                key_val = clean_whitespace(str(record.get(dedupe_key, ""))).lower()

            if key_val and key_val in seen_keys:
                record["duplicate_of"] = seen_keys[key_val]
                duplicate_rows.append(record)
                stats["duplicates_removed"] += 1
                continue

            if key_val:
                seen_keys[key_val] = f"{path.name} (row {row_num})"

            cleaned_rows.append(record)
            stats["clean_rows"] += 1
            stats["status_counts"][status] += 1
            stats["source_counts"][path.name] += 1
            if amount is not None:
                stats["total_amount"] += amount
                stats["rows_with_amount"] += 1

    if stats["rows_with_amount"] > 0:
        stats["avg_amount"] = (stats["total_amount"] / stats["rows_with_amount"]).quantize(
            Decimal("0.01")
        )

    ordered_columns = [c for c in CANONICAL_ORDER] + extra_columns + ["source_file", "source_row"]

    return {
        "cleaned": cleaned_rows,
        "duplicates": duplicate_rows,
        "invalid": invalid_rows,
        "columns": ordered_columns,
        "stats": stats,
    }


def _format_cell_for_csv(val: Any) -> str:
    if isinstance(val, Decimal):
        return f"{val:.2f}"
    return "" if val is None else str(val)


def write_csv_outputs(result: dict[str, Any], output_dir: Path) -> list[Path]:
    """Write cleaned data, duplicates, invalid rows, and a text summary."""
    output_dir.mkdir(parents=True, exist_ok=True)
    written: list[Path] = []
    base_cols: list[str] = result["columns"]

    specs = [
        ("cleaned_data.csv", result["cleaned"], base_cols),
        ("duplicates_removed.csv", result["duplicates"], base_cols + ["duplicate_of"]),
        ("invalid_rows.csv", result["invalid"], base_cols + ["issues"]),
    ]
    for filename, rows, cols in specs:
        out_path = output_dir / filename
        with out_path.open("w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.DictWriter(fh, fieldnames=cols, extrasaction="ignore")
            writer.writeheader()
            for r in rows:
                writer.writerow({c: _format_cell_for_csv(r.get(c)) for c in cols})
        written.append(out_path)

    summary_path = output_dir / "summary_report.txt"
    summary_path.write_text(build_text_summary(result["stats"]), encoding="utf-8")
    written.append(summary_path)
    return written


def build_text_summary(stats: dict[str, Any]) -> str:
    """Create a readable plain-text summary report."""
    lines = [
        "DATA CLEANING SUMMARY REPORT",
        "=" * 34,
        f"Input files processed : {stats['files_processed']}",
        f"Total raw rows read   : {stats['raw_rows']}",
        f"Blank rows removed    : {stats['blank_rows_removed']}",
        f"Clean rows kept       : {stats['clean_rows']}",
        f"Duplicates removed    : {stats['duplicates_removed']}",
        f"Invalid rows flagged  : {stats['invalid_rows']}",
        f"Total deal value      : ${stats['total_amount']:,.2f}",
        f"Average deal value    : ${stats['avg_amount']:,.2f}",
        "",
        "Status Breakdown (Clean Rows):",
    ]
    for status, count in stats["status_counts"].most_common():
        lines.append(f"  - {status}: {count}")
    if stats["issue_counts"]:
        lines.append("")
        lines.append("Validation Issues Flagged:")
        for issue, count in stats["issue_counts"].most_common():
            lines.append(f"  - {issue}: {count}")
    lines.append("")
    return "\n".join(lines)


def write_excel_report(result: dict[str, Any], output_path: Path) -> Path:
    """Write a polished multi-sheet Excel workbook using openpyxl."""
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl is required to write Excel reports.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    stats = result["stats"]
    base_cols: list[str] = result["columns"]

    thin = Side(style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    zebra_fill = PatternFill("solid", fgColor="F6F8FA")
    title_font = Font(name="Calibri", size=15, bold=True, color="1B365D")
    section_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F2328")
    bold_font = Font(name="Calibri", size=10, bold=True, color="1F2328")

    # Sheet 1: Summary Dashboard
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.views.sheetView[0].showGridLines = False
    ws_sum["A1"] = "Data Cleaning & Merge Report"
    ws_sum["A1"].font = title_font
    ws_sum.row_dimensions[1].height = 28

    section_fill = PatternFill("solid", fgColor="1B365D")
    ws_sum["A3"] = "Metric"
    ws_sum["B3"] = "Value"
    for cell in (ws_sum["A3"], ws_sum["B3"]):
        cell.font = section_font
        cell.fill = section_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="left", vertical="center")

    metrics = [
        ("Input Files Processed", stats["files_processed"], "#,##0"),
        ("Total Raw Rows Read", stats["raw_rows"], "#,##0"),
        ("Blank Rows Removed", stats["blank_rows_removed"], "#,##0"),
        ("Clean Rows Kept", stats["clean_rows"], "#,##0"),
        ("Duplicates Removed", stats["duplicates_removed"], "#,##0"),
        ("Invalid Rows Quarantined", stats["invalid_rows"], "#,##0"),
        ("Total Deal Value (Clean)", float(stats["total_amount"]), "$#,##0.00"),
        ("Average Deal Value (Clean)", float(stats["avg_amount"]), "$#,##0.00"),
    ]
    for idx, (label, val, num_fmt) in enumerate(metrics, start=4):
        c1 = ws_sum.cell(row=idx, column=1, value=label)
        c2 = ws_sum.cell(row=idx, column=2, value=val)
        c1.font = body_font
        c2.font = bold_font
        c2.number_format = num_fmt
        for c in (c1, c2):
            c.border = border
            if idx % 2 == 1:
                c.fill = zebra_fill

    # Status Breakdown Table
    row_cursor = len(metrics) + 6
    ws_sum.cell(row=row_cursor, column=1, value="Clean Rows by Status").font = section_font
    ws_sum.cell(row=row_cursor, column=2, value="Count").font = section_font
    for col in (1, 2):
        cell = ws_sum.cell(row=row_cursor, column=col)
        cell.fill = PatternFill("solid", fgColor="2B6CB0")
        cell.border = border
    row_cursor += 1
    for status, count in stats["status_counts"].most_common():
        c1 = ws_sum.cell(row=row_cursor, column=1, value=status)
        c2 = ws_sum.cell(row=row_cursor, column=2, value=count)
        c1.font = body_font
        c2.font = body_font
        c1.border = border
        c2.border = border
        row_cursor += 1

    # Validation Issues Table
    if stats["issue_counts"]:
        row_cursor += 1
        ws_sum.cell(row=row_cursor, column=1, value="Validation Issues Found").font = section_font
        ws_sum.cell(row=row_cursor, column=2, value="Count").font = section_font
        for col in (1, 2):
            cell = ws_sum.cell(row=row_cursor, column=col)
            cell.fill = PatternFill("solid", fgColor="B83227")
            cell.border = border
        row_cursor += 1
        for issue, count in stats["issue_counts"].most_common():
            c1 = ws_sum.cell(row=row_cursor, column=1, value=issue)
            c2 = ws_sum.cell(row=row_cursor, column=2, value=count)
            c1.font = body_font
            c2.font = body_font
            c1.border = border
            c2.border = border
            row_cursor += 1

    ws_sum.column_dimensions["A"].width = 32
    ws_sum.column_dimensions["B"].width = 20

    # Helper to populate styled data tabs
    def add_data_sheet(title: str, rows: list[dict[str, Any]], cols: list[str], color: str) -> None:
        ws = wb.create_sheet(title=title)
        hdr_fill = PatternFill("solid", fgColor=color)
        for col_idx, col_name in enumerate(cols, start=1):
            label = col_name.replace("_", " ").title()
            cell = ws.cell(row=1, column=col_idx, value=label)
            cell.font = header_font
            cell.fill = hdr_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 22

        for row_idx, record in enumerate(rows, start=2):
            for col_idx, col_name in enumerate(cols, start=1):
                val = record.get(col_name)
                if isinstance(val, Decimal):
                    val = float(val)
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = body_font
                cell.border = border
                if row_idx % 2 == 1:
                    cell.fill = zebra_fill
                if col_name == "amount" and isinstance(val, (int, float)):
                    cell.number_format = "$#,##0.00"

        # Auto-fit column widths with safe bounds
        for col_idx, col_name in enumerate(cols, start=1):
            max_len = len(col_name) + 2
            for record in rows:
                val = record.get(col_name)
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 12), 42)

        ws.freeze_panes = "A2"
        if cols:
            last_col = get_column_letter(len(cols))
            last_row = max(len(rows) + 1, 1)
            ws.auto_filter.ref = f"A1:{last_col}{last_row}"

    add_data_sheet("Cleaned Data", result["cleaned"], base_cols, "1B365D")
    add_data_sheet("Duplicates Removed", result["duplicates"], base_cols + ["duplicate_of"], "B7791F")
    add_data_sheet("Invalid Rows", result["invalid"], base_cols + ["issues"], "B83227")

    wb.save(output_path)
    return output_path


def gather_input_files(inputs: list[str]) -> list[Path]:
    """Expand file and directory paths into a sorted list of CSV/XLSX files."""
    paths: list[Path] = []
    for raw in inputs:
        p = Path(raw)
        if not p.exists():
            raise FileNotFoundError(f"Input path does not exist: {p}")
        if p.is_dir():
            for child in sorted(p.iterdir()):
                if child.is_file() and child.suffix.lower() in {".csv", ".xlsx", ".xlsm"}:
                    paths.append(child)
        else:
            paths.append(p)
    if not paths:
        raise ValueError("No CSV or Excel files found in the given input path(s).")
    return paths


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Merge and clean messy CSV/Excel files into clean CSVs and a styled Excel report."
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        help="Input CSV/XLSX files or folders containing them.",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        default="output",
        help="Folder to save cleaned outputs (default: output).",
    )
    parser.add_argument(
        "--dedupe-key",
        default="email",
        help="Column name used to detect duplicates (default: email).",
    )
    parser.add_argument(
        "--excel-name",
        default="cleaned_report.xlsx",
        help="Filename for the Excel workbook output (default: cleaned_report.xlsx).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    input_files = gather_input_files(args.inputs)
    result = process_files(input_files, dedupe_key=args.dedupe_key)

    output_dir = Path(args.output_dir)
    csv_outputs = write_csv_outputs(result, output_dir)

    print(build_text_summary(result["stats"]))
    print("Saved CSV/text outputs:")
    for path in csv_outputs:
        print(f"  - {path}")

    if HAS_OPENPYXL:
        xlsx_path = write_excel_report(result, output_dir / args.excel_name)
        print(f"Saved Excel report:\n  - {xlsx_path}")
    else:
        print(
            "Tip: openpyxl is not installed, so Excel (.xlsx) export was skipped. "
            "Run `pip install openpyxl` to generate the styled multi-sheet Excel report."
        )
    return 0


if __name__ == "__main__":
    sys.exit(main())
