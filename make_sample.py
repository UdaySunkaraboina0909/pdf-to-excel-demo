"""Make a fake 3-page bank statement PDF for testing and for demos.

All names and numbers are generated. Nothing here is a real account.
Usage: python make_sample.py sample_statement.pdf
"""
from __future__ import annotations

import random
import sys
from datetime import date, timedelta

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

HEADER = ["Date", "Description", "Ref No", "Debit", "Credit", "Balance"]
PAYEES = ["UPI/Fresh Mart", "NEFT/Sample Traders", "ATM Withdrawal", "UPI/City Fuels",
          "IMPS/Demo Supplies", "Salary Credit", "UPI/Corner Cafe", "Cheque Deposit"]


def indian(n: float) -> str:
    """Format 123456.78 as 1,23,456.78."""
    sign = "-" if n < 0 else ""
    whole, frac = f"{abs(n):.2f}".split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        parts = []
        while len(head) > 2:
            parts.insert(0, head[-2:])
            head = head[:-2]
        if head:
            parts.insert(0, head)
        whole = ",".join(parts + [tail])
    return f"{sign}{whole}.{frac}"


def build_rows(n: int = 120, seed: int = 7):
    rng = random.Random(seed)
    balance = 3000000.00
    day = date(2026, 4, 1)
    rows, debit_total, credit_total = [], 0.0, 0.0
    for i in range(n):
        day += timedelta(days=rng.randint(0, 2))
        payee = rng.choice(PAYEES)
        amount = round(rng.uniform(150, 48000), 2)
        credit = payee in ("Salary Credit", "Cheque Deposit")
        if credit:
            balance += amount
            credit_total += amount
        else:
            balance -= amount
            debit_total += amount
        rows.append([day.strftime("%d-%m-%Y"), payee, f"{rng.randint(10**11, 10**12 - 1)}",
                     "" if credit else indian(amount), indian(amount) if credit else "",
                     indian(balance)])
    return rows, round(debit_total, 2), round(credit_total, 2)


def main(path: str) -> None:
    rows, debit_total, credit_total = build_rows()
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(path, pagesize=A4, topMargin=36, bottomMargin=36)
    table = Table([HEADER] + rows, repeatRows=1, colWidths=[62, 150, 88, 72, 72, 82])
    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (3, 1), (-1, -1), "RIGHT"),
    ]))
    doc.build([
        Paragraph("SAMPLE BANK (generated test data) - Statement of Account", styles["Heading3"]),
        Paragraph("Account holder: Sample Customer. Period: April to July 2026.", styles["Normal"]),
        Spacer(1, 8),
        table,
        Spacer(1, 8),
        Paragraph(f"Total debits: {indian(debit_total)}  Total credits: {indian(credit_total)}",
                  styles["Normal"]),
    ])
    print(f"wrote {path}: {len(rows)} rows, debits {debit_total}, credits {credit_total}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "sample_statement.pdf")
