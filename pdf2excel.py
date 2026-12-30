"""Turn the tables in a text PDF (bank statement, invoice, report) into an Excel file.

Usage:
    python pdf2excel.py statement.pdf                # writes statement.xlsx next to it
    python pdf2excel.py a.pdf b.pdf -o out_folder    # one workbook per PDF
    python pdf2excel.py statement.pdf --one-sheet    # all pages merged into one sheet

What it does:
  - reads every table on every page with pdfplumber
  - drops the header row when it repeats on later pages
  - turns "1,23,456.78", "(500.00)" and "500.00 Dr" into real numbers
  - writes a "Check" sheet: rows per page and the total of every number column,
    so the result can be compared with the totals printed in the PDF

What it does not do: scanned or photographed PDFs (those need OCR first).
The script says so instead of writing an empty file.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

_NUM = re.compile(r"^\(?-?[\d,]+(\.\d+)?\)?(\s*(cr|dr))?$", re.IGNORECASE)


def to_number(text: str):
    """Return a float for money-like text, otherwise the cleaned text."""
    s = (text or "").replace("\n", " ").strip()
    bare = s.replace("₹", "").replace("$", "").replace("Rs.", "").replace("Rs", "").strip()
    if not bare or not _NUM.match(bare) or not any(c.isdigit() for c in bare):
        return s
    negative = bare.startswith("(") or bare.startswith("-") or bare.lower().endswith("dr")
    digits = re.sub(r"[^\d.]", "", bare)
    # Long digit strings with no decimal point are ids (account, cheque, phone), not amounts.
    if "." not in digits and len(digits) > 9:
        return s
    value = float(digits)
    return -value if negative else value


def read_tables(pdf_path: Path):
    """Yield (page_number, rows) for every table found. Rows are lists of cells."""
    with pdfplumber.open(pdf_path) as pdf:
        pages_with_text = 0
        for number, page in enumerate(pdf.pages, start=1):
            if (page.extract_text() or "").strip():
                pages_with_text += 1
            for table in page.extract_tables():
                rows = [[(c or "").replace("\n", " ").strip() for c in row] for row in table]
                rows = [r for r in rows if any(r)]
                if rows:
                    yield number, rows
        if pages_with_text == 0:
            raise ValueError(
                f"{pdf_path.name} has no text layer. It is a scan or photo and needs OCR first."
            )


def convert(pdf_path: Path, out_path: Path, one_sheet: bool = False) -> dict:
    """Write out_path and return a summary: rows per page and column totals."""
    wb = Workbook()
    wb.remove(wb.active)
    header = None
    merged = wb.create_sheet("Data") if one_sheet else None
    per_page: dict[int, int] = {}
    totals: dict[str, float] = {}
    bold = Font(bold=True)
    started: set[str] = set()

    for page_no, rows in read_tables(pdf_path):
        first = rows[0]
        if header is None:
            header = first
        body = rows[1:] if first == header else rows
        if one_sheet:
            ws = merged
        else:
            name = f"Page {page_no}"
            ws = wb[name] if name in wb.sheetnames else wb.create_sheet(name)
        if ws.title not in started:
            ws.append(header)
            started.add(ws.title)
        for row in body:
            values = [to_number(c) for c in row]
            ws.append(values)
            for col, value in zip(header, values):
                if isinstance(value, float):
                    totals[col] = round(totals.get(col, 0.0) + value, 2)
        per_page[page_no] = per_page.get(page_no, 0) + len(body)

    if header is None:
        raise ValueError(f"No tables found in {pdf_path.name}.")

    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = bold
        ws.freeze_panes = "A2"
        for i, column in enumerate(ws.columns, start=1):
            width = max(len(str(c.value)) if c.value is not None else 0 for c in column)
            ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 8), 60)

    check = wb.create_sheet("Check")
    check.append(["Source file", pdf_path.name])
    check.append(["Rows extracted", sum(per_page.values())])
    check.append([])
    check.append(["Page", "Rows"])
    for page_no, count in sorted(per_page.items()):
        check.append([page_no, count])
    check.append([])
    check.append(["Column", "Total"])
    for col, total in totals.items():
        check.append([col, total])
    for row in (1, 2, 4):
        check.cell(row=row, column=1).font = bold
    check.column_dimensions["A"].width = 24
    check.column_dimensions["B"].width = 24

    wb.save(out_path)
    return {"rows": sum(per_page.values()), "per_page": per_page, "totals": totals}


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Convert PDF tables to Excel.")
    parser.add_argument("pdfs", nargs="+", type=Path)
    parser.add_argument("-o", "--out", type=Path, help="output folder (default: next to each PDF)")
    parser.add_argument("--one-sheet", action="store_true", help="merge all pages into one sheet")
    args = parser.parse_args(argv)

    failed = 0
    for pdf_path in args.pdfs:
        out_dir = args.out or pdf_path.parent
        out_dir.mkdir(parents=True, exist_ok=True)
        out_path = out_dir / (pdf_path.stem + ".xlsx")
        try:
            summary = convert(pdf_path, out_path, one_sheet=args.one_sheet)
        except (ValueError, OSError) as exc:
            print(f"FAILED  {pdf_path.name}: {exc}", file=sys.stderr)
            failed += 1
            continue
        print(f"OK      {pdf_path.name} -> {out_path.name}: {summary['rows']} rows")
        for col, total in summary["totals"].items():
            print(f"        total of {col}: {total:,.2f}")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
