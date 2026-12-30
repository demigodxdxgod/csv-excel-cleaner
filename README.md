# CSV & Excel Cleaner + Report Generator

A clean, fast Python utility that **merges messy CSV and Excel spreadsheets**, standardizes inconsistent formatting, removes blank rows and duplicates, **quarantines invalid rows with clear error reasons** (nothing is silently deleted), and exports clean CSVs plus a styled multi-sheet Excel report.

> Built for small businesses, agencies, and ops teams who want messy exports cleaned into ready-to-use Excel/CSV reports in seconds.

---

## Before vs. After (Included Sample Data)

Running `clean_data.py` on the two messy exports in `sample_data/` (`leads_jan.csv` and `leads_feb.csv`):

| Metric | Count / Value |
|---|---:|
| Input files processed (different column names) | **2** |
| Total raw rows read | **18** |
| Blank / whitespace-only rows removed | **2** |
| Duplicate records removed (saved separately with source reference) | **3** |
| Invalid rows quarantined with exact error messages | **3** |
| Clean, standardized rows kept | **10** |
| Total clean deal value | **\$17,551.75** |
| Average clean deal value | **\$1,950.19** |

**What gets cleaned automatically:**
- **Mismatched column headers** (`Full Name` / `name`, `E-mail Address` / `email`, `Deal Value` / `amount`, `Signup Date` / `created_at`, `stage` / `status`, etc.) mapped into one schema — extra custom columns are preserved.
- **Whitespace & casing** trimmed and normalized (`"  alice   johnson "` → `"Alice Johnson"`, `"NORTHWIND llc"` → `"Northwind LLC"`).
- **Emails** lowercased and validated (missing or malformed emails like `karen.page@@example.com` are flagged in `invalid_rows.csv`).
- **Phone numbers** standardized (`415.555.0199` → `(415) 555-0199`, `+1 212-555-0188` → `+1 (212) 555-0188`, international prefixes kept).
- **Currency values** converted into clean decimals (`"$1,250.00"`, `"USD 900"`, `"$ 2,400.50"` → `1250.00`, `900.00`, `2400.50`; `"N/A"` left blank).
- **Dates** converted across 13+ formats into ISO `YYYY-MM-DD` (`01/15/2026`, `25-01-2026`, `Jan 20 2026`, `2026/01/04`).
- **Encoding-safe CSV reading** (`utf-8-sig` with `latin-1` fallback).

---

## Quick Start

### 1. Run with Zero Extra Packages (CSV + Text Report)
```powershell
python clean_data.py sample_data -o output
```

### 2. Enable Styled Multi-Sheet Excel (`.xlsx`) Export & Input
```powershell
pip install -r requirements.txt
python clean_data.py sample_data -o output
```

When `openpyxl` is installed, `output/cleaned_report.xlsx` includes 4 formatted sheets:
1. **Summary** — KPI table, status breakdown, and validation issue counts
2. **Cleaned Data** — navy header, zebra striping, currency formatting, frozen top row, auto-filter
3. **Duplicates Removed** — amber header with exact `duplicate_of` source file & row
4. **Invalid Rows** — red header with exact `issues` description so you can fix and re-import

### Useful Options
```powershell
# Merge specific files
python clean_data.py file1.csv file2.csv -o results

# Deduplicate by a different column (default: email)
python clean_data.py sample_data --dedupe-key phone

# Custom Excel workbook filename
python clean_data.py sample_data --excel-name feb_leads_clean.xlsx
```

---

## Run Tests
```powershell
python -m unittest discover -s tests -v
```

---

## Project Structure
```text
csv-excel-cleaner/
├── clean_data.py            # Main CLI script (CSV zero-dep + optional openpyxl .xlsx)
├── requirements.txt         # Optional openpyxl dependency
├── sample_data/
│   ├── leads_jan.csv        # Messy sample export 1
│   └── leads_feb.csv        # Messy sample export 2 (different headers + overlaps)
└── tests/
    └── test_clean_data.py   # Unit tests for all cleaning rules & end-to-end run
```

---

## Notes on Adaptation
For custom client jobs, only 2 sections usually need edits:
1. `HEADER_ALIASES` — map the client's exact spreadsheet headers.
2. `process_files()` — add or relax validation rules (e.g., allow rows without emails, switch currency format, or customize duplicate key).
