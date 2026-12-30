# pdf-to-excel-demo

A small Python tool that turns the tables in a text PDF (bank statement, invoice, report) into a clean Excel file, and proves the result with a check sheet.

Personal demo project. The sample statement in this repository is generated test data, not a real account.

## What it does

- Reads every table on every page with `pdfplumber`.
- Drops the header row when it repeats on later pages.
- Turns `1,23,456.78`, `(500.00)` and `500.00 Dr` into real numbers. Long reference numbers stay as text, digit for digit.
- Adds a **Check** sheet: rows per page and the total of every number column, so the output can be compared with the totals printed in the PDF.
- Refuses scanned PDFs (no text layer) with a clear message instead of writing an empty file.

## Try it

```bash
python -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python pdf2excel.py sample_statement.pdf --one-sheet
```

Output for the included sample:

```
OK      sample_statement.pdf -> sample_statement.xlsx: 120 rows
        total of Debit: 2,098,341.80
        total of Credit: 679,960.76
```

`make_sample.py` regenerates the 3-page sample statement.

## Tests

```bash
.venv/bin/python -m pytest -q
```

Five tests: number parsing, long ids kept as text, every row and both column totals matching the source across page breaks, one sheet per page, and refusal of a PDF with no text.

## Limits

- Text PDFs only. Scans and photos need OCR first.
- Tested on the generated sample layout. Real bank layouts differ (merged columns, two-line descriptions) and may need adjustments.
- Password-protected PDFs must be unlocked first.
