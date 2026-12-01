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
    (datetime(2025, 7, 31), "Cash in Hand", "Petty Cash Payment", "13", 6000, None),
    (datetime(2025, 7, 31), "IDDA IMPREST A/C", "Journal", "300", 7000, None),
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
    assert set(inv) == {"INV/1", "00053", "299"}     # supplier ref kept as text; journal to a supplier = bill
    assert c2m(inv["INV/1"]["outstanding"]) == 750000  # debit note knocked off
    assert inv["00053"]["kind"] == "bill"            # after cut-off
    assert res.added == 3 and res.reduced == 1 and res.credits == 1   # NOPE: no bill, stays as a credit
    why = " | ".join(w for _, w in res.skipped)
    assert "Educational" in why and "IMPREST" in why and "cash purchase" in why and "CHECK: Petty Cash Payment posted to Beta Labs" in why
    assert len(res.skipped) == 4
    beta = next(c for c in lg.summary() if c["name"] == "Beta Labs")
    assert c2m(beta["balance"]) == 48572500 + 177000 - 1000
    # re-import changes nothing (debit notes are not knocked off twice)
    again = lg.import_invoices(f, date(2024, 12, 31))
    assert again.added == 0 and again.reduced == 0 and c2m(lg.invoices()[0]["outstanding"]) in (750000, 48572500, 177000)
    assert c2m(next(i for i in lg.invoices() if i["inv_no"] == "INV/1")["outstanding"]) == 750000


def test_supplier_invoice_no_beats_vch_no(tmp_path):
    wb = Workbook(); ws = wb.active
    ws.append(["Date", "Particulars", "Vch Type", "Vch No.", "Supplier Invoice No.", "Gross Total"])
    ws.append([datetime(2025, 3, 31), "Alpha Pharma Ltd", "Purchase", "17", "AP-9001", 1180])
    ws.append([datetime(2025, 3, 31), "Alpha Pharma Ltd", "Purchase", "18", "AP-9002", 590])
    f = tmp_path / "pr.xlsx"; wb.save(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    lg.import_invoices(f, date(2024, 12, 31))
    assert [i["inv_no"] for i in lg.invoices()] == ["AP-9001", "AP-9002"]


def test_voucher_choices_are_asked_and_remembered(tmp_path):
    f = tmp_path / "register.xls"
    make_register(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    scan = {o["type"]: o for o in lg.scan_register(f)}
    assert scan["Journal"]["treatment"] == "bill" and scan["Journal"]["excluded"] == ["IDDA IMPREST A/C"]
    assert scan["Petty Cash Payment"]["treatment"] == "cash" and scan["Debit Note"]["treatment"] == "debit_note"
    assert scan["Tax Invoice (Purchase)"]["count"] == 3
    scan["Journal"]["treatment"] = "skip"                        # this firm's journals are not bills
    scan["Tax Invoice (Purchase)"]["excluded"] = ["Beta Labs"]   # and leave Beta's invoices out
    res = lg.import_invoices(f, date(2024, 12, 31), scan=list(scan.values()))
    assert {i["inv_no"] for i in lg.invoices()} == {"INV/1"}
    assert res.added == 1
    again = {o["type"]: o for o in lg.scan_register(f)}          # remembered for next time
    assert again["Journal"]["treatment"] == "skip" and again["Tax Invoice (Purchase)"]["excluded"] == ["Beta Labs"]


def test_bills_payable_has_no_voucher_types(tmp_path):
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    assert lg.scan_register(ROOT / "samples" / "Tally_Bills_Payable_30-Jun-2026.xlsx") == []
