"""Builds dummy Excel files shaped like Tally exports, so the app can be tried before real data.

  Tally_Bills_Payable_30-Jun-2026.xlsx  (Display > Statements of Accounts > Outstandings > Payables)
  Tally_Payment_Register_Jul-Nov-2026.xlsx  (Display > Account Books > Payment Register)

Run:  python samples/make_dummy.py
"""
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

random.seed(26)
HERE = Path(__file__).resolve().parent
CUTOFF = date(2026, 6, 30)
CREDITORS = ["Apex Office Supplies Ltd", "Bluewave Logistics", "Crestline Fuel Services",
             "Delta Print & Packaging", "Evergreen Cleaning Co.", "Fortis Security Services",
             "Granite Hardware Mart", "Horizon IT Solutions", "Ivory Catering Ltd", "Jade Motors & Spares"]


def title_rows(ws, report, period):
    ws.append(["Demo Trading Company Ltd"]); ws["A1"].font = Font(bold=True, size=13)
    ws.append(["P.O. Box 0000"])
    ws.append([report]); ws["A3"].font = Font(bold=True)
    ws.append([period])
    ws.append([])


def bills_payable():
    wb = Workbook(); ws = wb.active; ws.title = "Bills Payable"
    title_rows(ws, "Bills Payable", f"Outstanding as at {CUTOFF:%d-%b-%Y}")
    ws.append(["Date", "Ref. No.", "Party's Name", "Pending Amount", "Due on", "Overdue by days"])
    for c in ws[6]:
        c.font = Font(bold=True)
    rows, total = [], 0
    for cr in CREDITORS:
        n = random.randint(2, 7)
        for _ in range(n):
            # many old ones: years were never closed in Tally
            d = CUTOFF - timedelta(days=random.choice([random.randint(5, 90), random.randint(91, 400), random.randint(400, 1100)]))
            amt = random.choice([1, 1, 2, 5]) * random.randint(30, 900) * 1000.0
            rows.append((d, f"{cr.split()[0][:3].upper()}/{d:%y}/{random.randint(100, 999)}", cr, amt))
    rows.sort()
    for d, ref, cr, amt in rows:
        due = d + timedelta(days=30)
        ws.append([d.strftime("%d-%b-%y"), ref, cr, amt, due.strftime("%d-%b-%y"), max(0, (CUTOFF - due).days)])
        total += amt
    ws.append(["", "", "Grand Total", total, "", ""])
    ws.cell(row=ws.max_row, column=3).font = Font(bold=True)
    for col, w in zip("ABCDEF", (12, 16, 32, 16, 12, 16)):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=7, min_col=4, max_col=4):
        r[0].number_format = "#,##0.00"
    p = HERE / f"Tally_Bills_Payable_{CUTOFF:%d-%b-%Y}.xlsx"
    wb.save(p)
    return p, rows


def payment_register(invoices):
    wb = Workbook(); ws = wb.active; ws.title = "Payment Register"
    title_rows(ws, "Payment Register", "1-Jul-2026 to 25-Nov-2026")
    ws.append(["Date", "Particulars", "Vch Type", "Vch No.", "Debit Amount", "Credit Amount"])
    for c in ws[6]:
        c.font = Font(bold=True)
    pays = []
    by_cr = {}
    for d, ref, cr, amt in invoices:
        by_cr.setdefault(cr, []).append(amt)
    vch = 400
    for cr in CREDITORS[:-1]:
        owed = sum(by_cr.get(cr, []))
        # pay a part, round sums like real life (not invoice-exact): forces partial allocation
        for _ in range(random.randint(1, 3)):
            amt = round(owed * random.uniform(0.15, 0.45), -4)
            if amt > 0:
                vch += random.randint(1, 9)
                pays.append((CUTOFF + timedelta(days=random.randint(3, 145)), cr, vch, amt))
    # an advance to a supplier with no open bills
    pays.append((date(2026, 9, 14), "Kestrel Water Supplies", 777, 450000.0))
    # one payment dated before the cut-off (app should skip it)
    pays.append((date(2026, 6, 20), CREDITORS[0], 395, 120000.0))
    pays.sort()
    for d, cr, v, amt in pays:
        ws.append([d.strftime("%d-%b-%y"), cr, "Payment", v, amt, None])
    # a duplicate line, as happens when two exports overlap (app should skip it)
    d, cr, v, amt = pays[3]
    ws.append([d.strftime("%d-%b-%y"), cr, "Payment", v, amt, None])
    ws.append(["", "Grand Total", "", "", sum(p[3] for p in pays) + amt, None])
    for col, w in zip("ABCDEF", (12, 32, 12, 10, 16, 16)):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=7, min_col=5, max_col=5):
        r[0].number_format = "#,##0.00"
    p = HERE / "Tally_Payment_Register_Jul-Nov-2026.xlsx"
    wb.save(p)
    return p


if __name__ == "__main__":
    a, rows = bills_payable()
    b = payment_register(rows)
    print("wrote", a.name, f"({len(rows)} bills)")
    print("wrote", b.name)
