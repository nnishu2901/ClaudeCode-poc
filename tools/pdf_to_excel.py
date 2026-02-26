"""
pdf_to_excel.py - Extract transactions from a credit card statement PDF → Excel

Usage:
    python tools/pdf_to_excel.py <input.pdf> [--output <output.xlsx>] [--verbose]

Supports any text-based credit card statement PDF. Two extraction strategies:
  1. Table extraction (primary)  - works when pdfplumber finds table structures
  2. Text/regex fallback         - parses raw lines when no tables are found
"""

import argparse
import os
import re
import sys
import warnings
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
from dateutil import parser as dateutil_parser
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    import pdfplumber
except ImportError:
    print("[ERROR] pdfplumber not installed. Run: pip install -r requirements.txt")
    sys.exit(1)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

SKIP_KEYWORDS = [
    "opening balance",
    "closing balance",
    "previous balance",
    "credit limit",
    "minimum payment",
    "balance forward",
    "new balance",
    "statement balance",
    "total due",
]

# Matches dates at the start of a line: MM/DD, MM/DD/YY, MM/DD/YYYY, MM-DD, etc.
DATE_REGEX = re.compile(r"^\d{1,2}[\/\-]\d{1,2}([\/\-]\d{2,4})?")

# Matches a dollar amount anywhere in a string (with or without $ sign)
# Also handles trailing minus used by some banks (e.g. SoFi: $89.15-)
AMOUNT_REGEX = re.compile(r"\(?\$?[\d,]+\.\d{2}\)?(?:\s*CR|-)?$")

VERBOSE = False


def vprint(*args, **kwargs):
    if VERBOSE:
        print(*args, **kwargs)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main():
    global VERBOSE

    parser = argparse.ArgumentParser(
        description="Convert one or more credit card statement PDFs to a single Excel spreadsheet."
    )
    parser.add_argument("input_pdfs", nargs="*", help="Path(s) to credit card statement PDF(s) (default: all PDFs in resources/input/)")
    parser.add_argument(
        "--output", "-o", help="Output .xlsx path (default: resources/output/combined_statements.xlsx)"
    )
    parser.add_argument(
        "--verbose", "-v", action="store_true", help="Print every parsed row"
    )
    args = parser.parse_args()

    VERBOSE = args.verbose

    if args.input_pdfs:
        input_paths = [Path(p) for p in args.input_pdfs]
        for input_path in input_paths:
            if not input_path.exists():
                print(f"[ERROR] File not found: {input_path}")
                sys.exit(1)
            if not input_path.suffix.lower() == ".pdf":
                print(f"[WARN] File does not have a .pdf extension: {input_path}")
    else:
        input_dir = Path("resources/input")
        print(f"[INFO] Auto-discovering PDFs in {input_dir}/")
        input_paths = sorted(input_dir.glob("*.pdf"))
        if not input_paths:
            print(f"[ERROR] No PDF files found in {input_dir}/. Place statement PDFs there or pass them as arguments.")
            sys.exit(1)
        for p in input_paths:
            print(f"[INFO] Found: {p.name}")

    output_path = Path(args.output) if args.output else Path("resources/output/combined_statements.xlsx")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    all_dfs = []
    for input_path in input_paths:
        print(f"[START] Processing: {input_path.name}")
        df = extract_transactions(input_path)
        if df.empty:
            print(f"[WARN] No transactions found in {input_path.name}, skipping.")
        else:
            print(f"[INFO] {input_path.name}: {len(df)} transaction(s) parsed")
            all_dfs.append(df)

    if not all_dfs:
        print(
            "[ERROR] No transactions found in any input PDF. Possible causes:\n"
            "  - The PDF is a scanned image (not text-based). Try OCR first.\n"
            "  - The statement format is unusual. Run with --verbose to inspect.\n"
            "  - The PDF is password protected."
        )
        sys.exit(1)

    df = pd.concat(all_dfs, ignore_index=True)
    print(f"[INFO] Total transactions across all files: {len(df)}")
    write_excel(df, output_path)
    print(f"[DONE] Wrote {len(df)} transactions to: {output_path}")


# ---------------------------------------------------------------------------
# Extraction orchestration
# ---------------------------------------------------------------------------


def extract_transactions(pdf_path: Path) -> pd.DataFrame:
    try:
        with pdfplumber.open(pdf_path) as pdf:
            print(f"[INFO] PDF has {len(pdf.pages)} page(s)")
            df = extract_via_tables(pdf)
            if not df.empty:
                return df
            print("[WARN] No tables found — falling back to text parsing")
            return extract_via_text(pdf)
    except Exception as e:
        err_str = str(e).lower()
        if "password" in err_str or "encrypted" in err_str:
            print("[ERROR] PDF is password protected. Please decrypt it first.")
        else:
            print(f"[ERROR] Failed to open PDF: {e}")
        sys.exit(1)


# ---------------------------------------------------------------------------
# Strategy 1: Table extraction
# ---------------------------------------------------------------------------


def extract_via_tables(pdf) -> pd.DataFrame:
    rows = []
    for page_num, page in enumerate(pdf.pages, start=1):
        # Suppress pdfplumber's internal warnings for pages with complex layouts
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            tables = page.extract_tables()

        if not tables:
            vprint(f"[INFO] Page {page_num}: no tables found")
            continue

        page_rows = 0
        for table in tables:
            if not table or len(table) < 2:
                continue
            header_info = identify_header_row(table)
            if header_info is None:
                vprint(f"[INFO] Page {page_num}: skipped table (no transaction header)")
                continue

            header_idx = header_info["header_row_idx"]
            for raw_row in table[header_idx + 1 :]:
                result = parse_transaction_row(raw_row, header_info)
                if result:
                    vprint(f"  [ROW] {result}")
                    rows.append(result)
                    page_rows += 1

        print(f"[INFO] Page {page_num}: extracted {page_rows} transaction(s) from tables")

    return pd.DataFrame(rows) if rows else pd.DataFrame()


def identify_header_row(table: list) -> Optional[dict]:
    """
    Scan each row of a table looking for one that contains column headers
    recognizable as a transaction table (date, description, amount).

    Returns a dict with column indices and the header row index, or None.
    """
    for row_idx, row in enumerate(table):
        if not row:
            continue
        normalized = [str(cell).lower().strip() if cell else "" for cell in row]

        date_col = None
        desc_col = None
        amount_col = None
        debit_col = None
        credit_col = None

        for col_idx, cell in enumerate(normalized):
            if cell in ("date", "trans date", "transaction date", "post date", "posted date"):
                date_col = col_idx
            elif "date" in cell and date_col is None:
                date_col = col_idx

            if cell in ("description", "merchant", "transaction", "details", "activity", "narration"):
                desc_col = col_idx
            elif any(k in cell for k in ("description", "merchant", "transaction", "activity")) and desc_col is None:
                desc_col = col_idx

            if cell in ("amount", "charge", "charges", "transaction amount"):
                amount_col = col_idx
            elif "debit" in cell or "withdrawal" in cell:
                debit_col = col_idx
            elif "credit" in cell and "credit card" not in cell and "credit limit" not in cell:
                credit_col = col_idx
            elif "amount" in cell and amount_col is None:
                amount_col = col_idx

        has_date = date_col is not None
        has_desc = desc_col is not None
        has_amount = amount_col is not None or (debit_col is not None or credit_col is not None)

        if has_date and has_desc and has_amount:
            return {
                "header_row_idx": row_idx,
                "date_col": date_col,
                "desc_col": desc_col,
                "amount_col": amount_col,
                "debit_col": debit_col,
                "credit_col": credit_col,
            }

    return None


def parse_transaction_row(row: list, header_info: dict) -> Optional[dict]:
    """
    Extract and validate one transaction row using column index mapping.
    Returns a dict {"Date", "Description", "Amount"} or None to skip.
    """
    date_col = header_info["date_col"]
    desc_col = header_info["desc_col"]
    amount_col = header_info["amount_col"]
    debit_col = header_info["debit_col"]
    credit_col = header_info["credit_col"]

    def cell(idx):
        if idx is None or idx >= len(row):
            return ""
        return str(row[idx]).strip() if row[idx] is not None else ""

    raw_date = cell(date_col)
    raw_desc = cell(desc_col)

    if not raw_date:
        return None

    # Skip repeated header rows
    if raw_date.lower() in ("date", "trans date", "transaction date", "post date"):
        return None

    # Skip non-transaction rows by description keyword
    desc_lower = raw_desc.lower()
    if any(kw in desc_lower for kw in SKIP_KEYWORDS):
        vprint(f"  [SKIP] keyword match: {raw_desc!r}")
        return None

    # Parse date
    parsed_date = _parse_date(raw_date)
    if parsed_date is None:
        vprint(f"  [SKIP] unparseable date: {raw_date!r}")
        return None

    # Parse amount
    if amount_col is not None:
        raw_amount = cell(amount_col)
        amount = clean_amount(raw_amount)
    elif debit_col is not None or credit_col is not None:
        raw_debit = cell(debit_col) if debit_col is not None else ""
        raw_credit = cell(credit_col) if credit_col is not None else ""
        debit_val = clean_amount(raw_debit)
        credit_val = clean_amount(raw_credit)
        # Charges are positive, credits/returns are negative
        if debit_val is not None and debit_val != 0:
            amount = debit_val
        elif credit_val is not None and credit_val != 0:
            amount = -abs(credit_val)
        else:
            amount = None
    else:
        amount = None

    if amount is None:
        vprint(f"  [SKIP] no parseable amount for row: {row}")
        return None

    description = " ".join(raw_desc.split())  # collapse whitespace

    return {"Date": parsed_date, "Description": description, "Amount": amount}


# ---------------------------------------------------------------------------
# Strategy 2: Text / regex fallback
# ---------------------------------------------------------------------------


def extract_via_text(pdf) -> pd.DataFrame:
    rows = []
    for page_num, page in enumerate(pdf.pages, start=1):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            text = page.extract_text()

        if not text:
            vprint(f"[INFO] Page {page_num}: no text extracted")
            continue

        page_rows = 0
        for line in text.splitlines():
            result = parse_text_line(line)
            if result:
                vprint(f"  [ROW] {result}")
                rows.append(result)
                page_rows += 1

        print(f"[INFO] Page {page_num}: extracted {page_rows} transaction(s) from text")

    return pd.DataFrame(rows) if rows else pd.DataFrame()


def parse_text_line(line: str) -> Optional[dict]:
    """
    Parse a single text line that starts with a date pattern.
    Expects format: <date> <description> <amount>
    """
    line = line.strip()
    if not line:
        return None

    if not DATE_REGEX.match(line):
        return None

    # Skip keyword lines
    line_lower = line.lower()
    if any(kw in line_lower for kw in SKIP_KEYWORDS):
        vprint(f"  [SKIP] keyword match: {line!r}")
        return None

    # Find amount at end of line
    amount_match = AMOUNT_REGEX.search(line)
    if not amount_match:
        return None

    raw_amount = amount_match.group()
    amount = clean_amount(raw_amount)
    if amount is None:
        return None

    # Everything between first space after date and the amount is the description
    before_amount = line[: amount_match.start()].strip()
    # Strip the date portion from the front
    date_match = re.match(r"^(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{2,4})?)\s*", before_amount)
    if not date_match:
        return None

    raw_date = date_match.group(1)
    parsed_date = _parse_date(raw_date)
    if parsed_date is None:
        return None

    description = before_amount[date_match.end():].strip()
    description = " ".join(description.split())  # collapse whitespace

    if not description:
        return None

    return {"Date": parsed_date, "Description": description, "Amount": amount}


# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------


def clean_amount(raw: str) -> Optional[float]:
    """
    Parse an amount string into a signed float.
      (45.00)  →  -45.00   (credit/return)
      45.00CR  →  -45.00
      $1,234.56  →  1234.56
      -45.00   →  -45.00
    """
    if not raw:
        return None

    s = raw.strip()

    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1]
    if s.upper().endswith("CR"):
        negative = True
        s = s[:-2].strip()
    if s.startswith("-"):
        negative = True
        s = s[1:]

    s = s.replace("$", "").replace(",", "").strip()

    # Handle trailing minus (e.g. SoFi: "89.15-")
    if s.endswith("-"):
        negative = True
        s = s[:-1]

    try:
        value = round(float(s), 2)
    except ValueError:
        return None

    return -value if negative else value


def _parse_date(raw: str):
    """
    Try to parse a date string. Returns a Python date object or None.
    Suppresses dateutil warnings/errors.
    """
    if not raw:
        return None
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            return dateutil_parser.parse(raw, fuzzy=False).date()
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------


def write_excel(df: pd.DataFrame, output_path: Path):
    # Sort by date
    df = df.sort_values("Date").reset_index(drop=True)

    print(f"[INFO] Writing to: {output_path}")

    # Group by (year, month) in chronological order
    df["_ym"] = df["Date"].apply(lambda d: (d.year, d.month))
    groups = [
        (ym, group.drop(columns="_ym").reset_index(drop=True))
        for ym, group in df.groupby("_ym", sort=True)
    ]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for (year, month), df_month in groups:
            sheet_name = "Transactions" if len(groups) == 1 else datetime(year, month, 1).strftime("%b %Y")
            df_month.to_excel(writer, sheet_name=sheet_name, index=False)
            _write_sheet(writer.sheets[sheet_name], df_month)


def _write_sheet(ws, df_month: pd.DataFrame):
    """Apply formatting and summary block to a worksheet that already has data written."""
    col_map = {col: idx + 1 for idx, col in enumerate(df_month.columns)}

    date_col_letter = get_column_letter(col_map["Date"])
    desc_col_letter = get_column_letter(col_map["Description"])
    amount_col_letter = get_column_letter(col_map["Amount"])

    # --- Header formatting ---
    header_fill = PatternFill("solid", fgColor="2F4F4F")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    # --- Freeze top row ---
    ws.freeze_panes = "A2"

    # --- Auto-filter ---
    ws.auto_filter.ref = ws.dimensions

    # --- Column widths ---
    ws.column_dimensions[date_col_letter].width = 14
    ws.column_dimensions[desc_col_letter].width = 45
    ws.column_dimensions[amount_col_letter].width = 16

    date_fmt = "MM/DD/YYYY"
    amount_fmt = '$#,##0.00'
    red_font = Font(color="CC0000")
    left_align = Alignment(horizontal="left")

    # --- Per-row formats ---
    for row_idx in range(2, len(df_month) + 2):
        ws[f"{date_col_letter}{row_idx}"].number_format = date_fmt

        desc_cell = ws[f"{desc_col_letter}{row_idx}"]
        desc_cell.alignment = left_align

        amount_cell = ws[f"{amount_col_letter}{row_idx}"]
        amount_cell.number_format = amount_fmt
        if isinstance(amount_cell.value, (int, float)) and amount_cell.value < 0:
            amount_cell.font = red_font

    # --- Summary block (2 blank rows below data) ---
    summary_start = len(df_month) + 3

    charges = df_month[df_month["Amount"] > 0]["Amount"].sum()
    credits = df_month[df_month["Amount"] < 0]["Amount"].sum()
    net = df_month["Amount"].sum()

    for i, (label, value) in enumerate([
        ("Total Charges", charges),
        ("Total Credits", abs(credits)),
        ("Net Total", net),
    ]):
        row_num = summary_start + i
        label_cell = ws[f"{desc_col_letter}{row_num}"]
        label_cell.value = label
        label_cell.font = Font(bold=True)

        value_cell = ws[f"{amount_col_letter}{row_num}"]
        value_cell.value = round(value, 2)
        value_cell.number_format = amount_fmt
        if label == "Net Total" and value < 0:
            value_cell.font = red_font


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    main()
