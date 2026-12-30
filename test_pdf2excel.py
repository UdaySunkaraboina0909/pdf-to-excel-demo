"""Checks that the Excel file matches the PDF it came from."""
from pathlib import Path

import pytest
from openpyxl import load_workbook

import make_sample
import pdf2excel


@pytest.fixture(scope="module")
def sample(tmp_path_factory):
    folder = tmp_path_factory.mktemp("s")
    pdf = folder / "sample_statement.pdf"
    make_sample.main(str(pdf))
    rows, debit, credit = make_sample.build_rows()
    return pdf, rows, debit, credit


def test_numbers():
    assert pdf2excel.to_number("1,23,456.78") == 123456.78
    assert pdf2excel.to_number("(500.00)") == -500.0
    assert pdf2excel.to_number("500.00 Dr") == -500.0
    assert pdf2excel.to_number("₹ 2,000") == 2000.0
    assert pdf2excel.to_number("01-04-2026") == "01-04-2026"
    assert pdf2excel.to_number("UPI/Fresh Mart") == "UPI/Fresh Mart"
    assert pdf2excel.to_number("") == ""


def test_long_ids_stay_text():
    assert pdf2excel.to_number("482910337215") == "482910337215"


def test_every_row_and_total_matches(sample, tmp_path):
    pdf, rows, debit, credit = sample
    out = tmp_path / "out.xlsx"
    summary = pdf2excel.convert(pdf, out, one_sheet=True)
    assert summary["rows"] == len(rows) == 120
    assert len(summary["per_page"]) >= 3
    assert summary["totals"]["Debit"] == pytest.approx(debit, abs=0.01)
    assert summary["totals"]["Credit"] == pytest.approx(credit, abs=0.01)

    ws = load_workbook(out)["Data"]
    got = list(ws.iter_rows(values_only=True))
    assert list(got[0]) == make_sample.HEADER
    assert len(got) == 121  # one header, not one per page
    assert got[1][0] == rows[0][0] and got[1][1] == rows[0][1]
    assert got[-1][2] == rows[-1][2]  # reference number kept as text, digit for digit
    assert got[-1][5] == pytest.approx(float(rows[-1][5].replace(",", "")), abs=0.01)


def test_one_sheet_per_page(sample, tmp_path):
    pdf, rows, _, _ = sample
    out = tmp_path / "pages.xlsx"
    pdf2excel.convert(pdf, out)
    wb = load_workbook(out)
    pages = [n for n in wb.sheetnames if n.startswith("Page ")]
    assert len(pages) >= 3 and "Check" in wb.sheetnames
    assert sum(wb[n].max_row - 1 for n in pages) == len(rows)


def test_scan_is_refused(tmp_path):
    from reportlab.pdfgen import canvas
    pdf = tmp_path / "blank.pdf"
    c = canvas.Canvas(str(pdf))
    c.rect(50, 50, 200, 200)
    c.save()
    with pytest.raises(ValueError, match="OCR"):
        pdf2excel.convert(pdf, tmp_path / "x.xlsx")
    assert pdf2excel.main([str(pdf), "-o", str(tmp_path)]) == 1
