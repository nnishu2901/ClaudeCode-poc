# Credit Card Statement to Excel (Expense Tracker)

## Objective
Combine all monthly credit card statement PDFs for a single account into one structured Excel file — one sheet per calendar month — so the user can track their full transaction history in one place.

---

## Required Inputs
- One or more credit card statement PDFs placed in `resources/input/`
- Files can be named anything (e.g. `20260115.pdf`, `january_2026.pdf`) — the tool picks up all `*.pdf` files in that folder automatically

---

## Tool
`tools/pdf_to_excel.py`

---

## Prerequisites
1. Python packages installed:
   ```
   pip install -r requirements.txt
   ```
2. All PDFs must be **text-based** (not scanned images). Test: open the PDF and try to select/copy text. If you can't, it's a scanned image and this tool cannot handle it.
3. If any PDF is password protected, ask the user to remove the password first.

---

## Steps

### Step 1: Add statements to the input folder
Place all credit card statement PDFs for the account into `resources/input/`. There is no need to name them in any particular way.

### Step 2: Run the tool
```bash
python tools/pdf_to_excel.py
```
The tool will automatically discover all PDFs in `resources/input/`, extract transactions from each, and combine them into a single Excel file at `resources/output/combined_statements.xlsx`.

To specify a custom output path:
```bash
python tools/pdf_to_excel.py --output resources/output/my_statements.xlsx
```

To process specific PDFs only (bypasses auto-discovery):
```bash
python tools/pdf_to_excel.py resources/input/jan.pdf resources/input/feb.pdf
```

### Step 3: Validate output
- Confirm the `[DONE]` line appears and shows a reasonable transaction count.
- Open `resources/output/combined_statements.xlsx` and verify:
  - One sheet per calendar month (e.g. `Jan 2026`, `Feb 2026`), in chronological order
  - Each sheet has the correct number of transactions for that month
- If the count looks off, re-run with `--verbose` to inspect parsed rows:
  ```bash
  python tools/pdf_to_excel.py --verbose
  ```
- Report back to the user: *"Extracted N transactions across M months to `resources/output/combined_statements.xlsx`"*

---

## Expected Output
`resources/output/combined_statements.xlsx` — a single Excel workbook:
- **One sheet per calendar month**, named `Mon YYYY` (e.g. `Jan 2026`, `Feb 2026`), sorted chronologically
- If all statements fall in the same month, a single sheet named `Transactions`

Each sheet contains:
- Row 1: bold header (Date, Description, Amount), dark fill, frozen
- One transaction per row, sorted by date ascending
- Date column: formatted `MM/DD/YYYY`
- Amount column: currency format, negative amounts in red (credits/returns)
- Auto-filter enabled on all columns
- **Summary block** a few rows below the data:
  - Total Charges (sum of positive amounts)
  - Total Credits (sum of absolute negative amounts)
  - Net Total

---

## Edge Cases and Recovery

### 0 transactions extracted from a PDF
1. Check if the PDF is a scanned image (text not selectable in Preview).
   - If yes: inform the user this tool requires a text-based PDF. Suggest using Adobe Acrobat's OCR export or a cloud OCR service first.
2. If text is selectable but 0 rows: run with `--verbose` to see what lines/tables pdfplumber is finding.
3. If the statement has a highly unusual layout, consider adapting `extract_via_text()` with a custom regex for that format.
4. Document the bank name and layout issue in the **Known Bank Quirks** section below.

### Wrong rows included (balance lines, headers appearing as data)
1. Run with `--verbose` to find which rows are slipping through.
2. Add the offending description phrase (lowercase) to `SKIP_KEYWORDS` at the top of `tools/pdf_to_excel.py`.
3. Re-run and verify the row is now filtered.
4. Document the bank name and phrase in **Known Bank Quirks** below.

### Amount parsing errors / wrong signs
1. Some banks use unusual formats (e.g., European comma-decimal, or debit shown as negative).
2. Run with `--verbose` to see the raw amount strings being parsed.
3. Update `clean_amount()` in `tools/pdf_to_excel.py` to handle the format.
4. Document the bank name and format quirk in **Known Bank Quirks** below.

### Duplicate transactions (same statement added twice)
- If a PDF is added to `resources/input/` more than once (e.g. renamed copy), transactions will be duplicated.
- The tool processes every `.pdf` file it finds — remove duplicates from the folder before running.

### Multi-currency statements
- The tool extracts whatever value is in the primary Amount column.
- Foreign currency amounts in a separate column are currently ignored.
- If needed, add a `--include-foreign-amount` flag and a second Excel column in a future iteration.

### PDF has multiple statement types on one file (e.g., checking + credit)
- The tool will extract all rows that match the transaction pattern.
- Use `--verbose` to confirm only the intended transactions are included.
- If mixing occurs, split the PDF pages first using a PDF editor.

---

## Known Bank Quirks
*(Update this section as you encounter and resolve real-world issues.)*

| Bank / Card | Issue | Resolution |
|---|---|---|
| *(none yet)* | | |

---

## Environment Notes

- **Python 3.9 compatibility**: The `X | Y` union type hint syntax requires Python 3.10+. On macOS with the system Python (3.9), use `Optional[X]` from `typing` instead. This fix was applied to `tools/pdf_to_excel.py` on 2026-02-25.
- **macOS Xcode CLT**: `/usr/bin/python3` is a shim that requires Xcode Command Line Tools. If Python fails with `xcrun` errors, run `xcode-select --install` in Terminal.

---

## Self-Improvement Loop
When you resolve a new edge case:
1. Fix the tool (`tools/pdf_to_excel.py`)
2. Verify the fix works on the problematic PDF
3. Add an entry to **Known Bank Quirks** above with the bank name, issue, and resolution
4. This keeps future runs of the same bank's statements problem-free
