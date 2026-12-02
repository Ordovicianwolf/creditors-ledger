"""Blank Excel templates for systems other than Tally (Manager.io, QuickBooks, Oracle, Sage, by hand).

One file per import. The first sheet is the one the app reads: headers only, ready to paste into.
'Example' and 'How to fill' sheets sit behind it and are never imported. The headers are names the
column map already knows, so a filled template imports with no matching step.
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

HEAD = PatternFill("solid", fgColor="1F3A5F")
NOTE = PatternFill("solid", fgColor="EEF3F9")

# name, button it goes with, columns [(header, width, kind, help)], example rows
TEMPLATES = [
    ("1a Outstanding bills", "1a.  Import outstanding invoices", [
        ("Supplier", 34, "text", "Creditor's name, spelt the same way every time."),
        ("Invoice No", 18, "text", "The supplier's invoice number. Kept as text, so 00053 stays 00053."),
        ("Invoice Date", 14, "date", "Date on the invoice. Used for ageing."),
        ("Amount", 18, "money", "What is still unpaid on this invoice at the cut-off date, in TZS."),
    ], [("Apex Office Supplies Ltd", "INV-1043", date(2026, 5, 12), 1250000),
        ("Apex Office Supplies Ltd", "INV-1071", date(2026, 6, 20), 480000),
        ("Bluewave Logistics", "BW/2026/311", date(2026, 4, 3), 3600000)]),
    ("1b Opening balances", "1b.  Import opening balances", [
        ("Supplier", 34, "text", "Creditor's name, spelt the same way every time."),
        ("Opening Balance", 20, "money", "One total per creditor at the cut-off date. Positive = you owe them. "
                                         "Negative = you paid in advance (it lands in Unallocated)."),
    ], [("Apex Office Supplies Ltd", 1730000), ("Bluewave Logistics", 3600000), ("Crestline Fuel Services", -250000)]),
    ("2 Payments", "2.  Import payments", [
        ("Supplier", 34, "text", "Creditor's name, spelt exactly as in the bills or opening balances."),
        ("Payment Date", 14, "date", "Only payments after the cut-off date are taken."),
        ("Amount", 18, "money", "Amount paid, in TZS."),
        ("Reference", 18, "text", "Optional: voucher, cheque or transfer number. Stops the same payment loading twice."),
    ], [("Apex Office Supplies Ltd", date(2026, 7, 15), 1250000, "PV-0091"),
        ("Bluewave Logistics", date(2026, 7, 28), 2000000, "CHQ 004512")]),
]


def _sheet(ws, cols, rows=()):
    ws.append([c[0] for c in cols])
    for i, (head, width, kind, _) in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=i)
        cell.font = Font(bold=True, color="FFFFFF"); cell.fill = HEAD
        ws.column_dimensions[cell.column_letter].width = width
    for r in rows:
        ws.append(list(r))
    for i, (_, _, kind, _) in enumerate(cols, start=1):
        col = ws.cell(row=1, column=i).column_letter
        for c in ws[f"{col}2:{col}2000"]:
            c[0].number_format = {"date": "dd-mmm-yyyy", "money": "#,##0.00;(#,##0.00)", "text": "@"}[kind]
    ws.freeze_panes = "A2"


def write_templates(folder) -> list:
    folder = Path(folder)
    out = []
    for name, button, cols, example in TEMPLATES:
        wb = Workbook()
        ws = wb.active; ws.title = "Fill this"
        _sheet(ws, cols)
        for i, (_, _, kind, _) in enumerate(cols, start=1):
            col = ws.cell(row=1, column=i).column_letter
            if kind in ("money", "date"):
                dv = DataValidation(type="decimal" if kind == "money" else "date",
                                    operator="between" if kind == "date" else "greaterThan",
                                    formula1="-1E+15" if kind == "money" else "DATE(1990,1,1)",
                                    formula2=None if kind == "money" else "DATE(2100,12,31)",
                                    showErrorMessage=True, error=f"Enter a {'number' if kind == 'money' else 'date'}.")
                dv.add(f"{col}2:{col}2000"); ws.add_data_validation(dv)
        _sheet(wb.create_sheet("Example"), cols, example)
        how = wb.create_sheet("How to fill")
        how.column_dimensions["A"].width = 20; how.column_dimensions["B"].width = 90
        how.append([f"Creditors Ledger: {name} template"]); how["A1"].font = Font(bold=True, size=13)
        how.append([f"Fill the first sheet ('Fill this'), save, then press \"{button}\" in the app's Import page."])
        how.append(["Paste from any system: Manager.io, QuickBooks, Oracle, Sage, or your own Excel. "
                    "Keep the header row as it is; extra columns are ignored."])
        how.append([])
        how.append(["Column", "What goes in it"])
        for c in how[5]:
            c.font = Font(bold=True)
        for head, _, kind, help_ in cols:
            how.append([head, help_])
        for row in how.iter_rows(min_row=6):
            row[0].fill = NOTE; row[1].alignment = Alignment(wrap_text=True)
        f = folder / f"Creditors Ledger - {name} template.xlsx"
        wb.save(f)
        out.append(f)
    return out
