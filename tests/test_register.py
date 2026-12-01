"""Tally voucher register (e.g. Purchases ledger filtered to Tax Invoice) imported as bills."""
import sys
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook  # noqa: E402

from core.excel_io import load_map  # noqa: E402
from ledger.store import Ledger, c2m  # noqa: E402

ROWS = [  # Date, Particulars, Vch Type, Vch No., Debit, Credit
    (datetime(2025, 3, 31), "Alpha Pharma Ltd", "Tax Invoice (Purchase)", "INV/1", 1000000, None),
    (datetime(2025, 3, 31), "Alpha Pharma Ltd", "Debit Note", "INV/1", None, 250000),
    ("Educational", "Alpha Pharma Ltd", "Tax Invoice (Purchase)", "INV/2", 500000, None),
    (datetime(2025, 7, 31), "Beta Labs", "Journal", "299", 177000, None),
    (datetime(2025, 7, 31), "Beta Labs", "Tax Invoice (Purchase)", "00053", 48572500, None),
    (datetime(2025, 7, 31), "Beta Labs", "Petty Cash Payment", "12", 5000, None),
    (datetime(2025, 7, 31), "Beta Labs", "Debit Note", "NOPE", None, 1000),
]


def make_register(path):
    wb = Workbook(); ws = wb.active
    for t in ("Demo Hospital Ltd", "Purchases", "1-Jan-2025 to 17-Apr-2026"):
        ws.append([t])
    ws.append(["Date", "Particulars", "Vch Type", "Vch No.", "Debit", "Credit"])
    for r in ROWS:
        ws.append(list(r))
    ws.append(["Opening Balance :"]); ws.append(["Current Total :", None, None, None, 50254500, 251000])
    wb.save(path)  # .xls name, xlsx content: what Tally hands out


def test_register_import(tmp_path):
    f = tmp_path / "register.xls"
    make_register(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    res = lg.import_invoices(f, date(2024, 12, 31))
    inv = {i["inv_no"]: i for i in lg.invoices()}
    assert set(inv) == {"INV/1", "00053"}            # supplier ref kept as text, leading zeros intact
    assert c2m(inv["INV/1"]["amount"]) == 750000     # debit note netted off
    assert inv["00053"]["kind"] == "bill"            # after cut-off
    assert res.added == 2 and res.reduced == 1
    why = " | ".join(w for _, w in res.skipped)
    assert "Educational" in why and "Journal" in why and "Petty Cash" in why and "NOPE" in why
    assert len(res.skipped) == 4


def test_supplier_invoice_no_beats_vch_no(tmp_path):
    wb = Workbook(); ws = wb.active
    ws.append(["Date", "Particulars", "Vch Type", "Vch No.", "Supplier Invoice No.", "Gross Total"])
    ws.append([datetime(2025, 3, 31), "Alpha Pharma Ltd", "Purchase", "17", "AP-9001", 1180])
    ws.append([datetime(2025, 3, 31), "Alpha Pharma Ltd", "Purchase", "18", "AP-9002", 590])
    f = tmp_path / "pr.xlsx"; wb.save(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    lg.import_invoices(f, date(2024, 12, 31))
    assert [i["inv_no"] for i in lg.invoices()] == ["AP-9001", "AP-9002"]
