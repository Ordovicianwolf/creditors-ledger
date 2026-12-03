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


def test_opening_balances_one_line_per_creditor(tmp_path):
    from openpyxl import Workbook as WB
    wb = WB(); ws = wb.active
    for t in ("Demo Hospital Ltd", "Group Summary", "Sundry Creditors", "1-Jan-2025 to 31-Mar-2025"):
        ws.append([t])
    ws.append(["Particulars", "Opening Balance"])
    for r in (("Alpha Pharma Ltd", "1,200,000.00 Cr"), ("Beta Labs", "50,000.00 Dr"),
              ("Gamma Ltd", None), ("Grand Total", "1,150,000.00 Cr")):
        ws.append(list(r))
    f = tmp_path / "gs.xlsx"; wb.save(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    cut = date(2024, 12, 31)
    res = lg.import_opening_balances(f, cut)
    assert res.added == 2 and res.advances == 1 and not res.skipped
    bal = {c["name"]: c2m(c["balance"]) for c in lg.summary()}
    assert bal["Alpha Pharma Ltd"] == 1200000 and bal["Beta Labs"] == -50000
    # a later bill + payment: FIFO knocks the opening line off first
    from ledger.store import m2c
    lg.con.execute("INSERT INTO invoices(creditor_id,inv_no,inv_date,amount,kind) VALUES(?,?,?,?,'bill')",
                   (lg.creditor_id("Alpha Pharma Ltd"), "INV9", "2025-02-01", m2c(300000)))
    lg.con.execute("INSERT INTO payments(creditor_id,pay_date,amount,reference) VALUES(?,?,?,?)",
                   (lg.creditor_id("Alpha Pharma Ltd"), "2025-03-01", m2c(1000000), "PV1"))
    lg.auto_allocate_all()
    left = {i["inv_no"]: c2m(i["outstanding"]) for i in lg.invoices(lg.creditor_id("Alpha Pharma Ltd"))}
    assert left == {"OB 31-Dec-2024": 200000, "INV9": 300000}
    # numbers with signs (no Cr/Dr text): majority sign = Cr
    wb = WB(); ws = wb.active; ws.append(["Particulars", "Opening Balance"])
    for r in (("Delta", -500), ("Eps", -700), ("Zeta", 90)):
        ws.append(list(r))
    f2 = tmp_path / "gs2.xlsx"; wb.save(f2)
    lg.import_opening_balances(f2, cut)
    bal = {c["name"]: c2m(c["balance"]) for c in lg.summary()}
    assert bal["Delta"] == 500 and bal["Zeta"] == -90
    # bill-wise openings for a creditor with a lump balance are refused, and vice versa
    again = lg.import_opening_balances(f, cut)
    assert again.added == 0 and len(again.skipped) == 2


def test_group_summary_subgroups_and_parties(tmp_path):
    """Tally Group Summary (Detailed): bold = sub-group, italic = party, plain indented = not itemised."""
    from openpyxl import Workbook as WB
    from openpyxl.styles import Alignment, Font
    wb = WB(); ws = wb.active
    for t in ("Demo Hospital Ltd", "SUNDRY CREDITORS", "Group Summary"):
        ws.append([t])
    ws.append(["", "SUNDRY CREDITORS"])
    ws.append(["Particulars", "1-Jan-2025 to 31-Dec-2025"])
    ws.append(["", "Closing Balance"]); ws.append(["", "Debit", "Credit"])
    rows = [("Trade Creditors", None, 1500, "b", 0), ("Alpha Pharma Ltd", None, 1000, "i", 2),
            ("Beta Labs", 200, None, "i", 2), ("Credit Limit 90 Days", None, 700, "", 2),
            ("IP PATIENTS", None, 300, "b", 0), ("John Patient", None, 300, "i", 2),
            ("Internet Charges Payable A/c", None, 50, "", 0), ("Grand Total", 200, 1850, "b", 2)]
    for name, dr, cr, style, ind in rows:
        ws.append([name, dr, cr])
        c = ws.cell(row=ws.max_row, column=1)
        c.font = Font(bold=style == "b", italic=style == "i"); c.alignment = Alignment(indent=ind)
    f = tmp_path / "gs.xlsx"; wb.save(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    scan = lg.scan_balances(f)
    g = {e["type"]: e for e in scan["groups"]}
    assert scan["as_at"] == date(2025, 12, 31) and scan["label"] == "Closing Balance"
    assert not g["IP PATIENTS"]["on"] and g["Trade Creditors"]["on"]           # patients off by default
    assert g["Credit Limit 90 Days"]["bare"] and g["Credit Limit 90 Days"]["parent"] == 0     # nested under Trade
    g["Trade Creditors"]["excluded"] = ["Beta Labs"]
    res = lg.import_opening_balances(f, date(2025, 12, 31), scan=scan)
    bal = {c["name"]: c2m(c["balance"]) for c in lg.summary()}
    assert bal == {"Alpha Pharma Ltd": 1000, "Internet Charges Payable A/c": 50}
    why = " | ".join(w for _, w in res.skipped)
    assert "not itemised" in why and "IP PATIENTS" in why and "Beta Labs" in why
    again = {e["type"]: e for e in lg.scan_balances(f)["groups"]}               # remembered
    assert again["Trade Creditors"]["excluded"] == ["Beta Labs"] and not again["IP PATIENTS"]["on"]


def test_undo_whole_import(tmp_path):
    """A wrong file comes out in one go: its bills, debit notes and their allocations; History keeps it as undone."""
    import pytest
    f = tmp_path / "register.xls"
    make_register(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    lg.import_invoices(f, date(2024, 12, 31))
    imp = lg.con.execute("SELECT MAX(id) FROM imports").fetchone()[0]
    impact = lg.import_impact(imp)
    assert impact["invoices"] == 3 and impact["payments"] == 2 and impact["allocations"] == 1
    assert lg.undo_import(imp) == impact
    assert lg.invoices() == [] and lg.summary() == []
    assert lg.con.execute("SELECT undone_at FROM imports WHERE id=?", (imp,)).fetchone()[0]
    with pytest.raises(ValueError):
        lg.undo_import(imp)
    lg.import_invoices(f, date(2024, 12, 31))          # the right file can go back in afterwards
    assert len(lg.invoices()) == 3


def test_group_tree_nested_groups(tmp_path):
    """Expanded export: a group inside a group, with its own ledgers. Unticking the inner group
    leaves the outer group's own ledgers in; unticking the outer group takes the whole branch out."""
    from openpyxl import Workbook as WB
    from openpyxl.styles import Alignment, Font
    wb = WB(); ws = wb.active
    ws.append(["", "SUNDRY CREDITORS"]); ws.append(["Particulars", "1-Jan-2025 to 31-Dec-2025"])
    ws.append(["", "Closing Balance"]); ws.append(["", "Debit", "Credit"])
    rows = [("Other Payables", None, 900, "b", 0), ("Payable Salary", None, 500, "b", 2),
            ("Staff A", None, 300, "i", 4), ("Staff B", None, 200, "i", 4),
            ("Locus Attorneys", None, 400, "i", 2), ("Trade", None, 100, "b", 0), ("Gamma Ltd", None, 100, "i", 2)]
    for name, dr, cr, style, ind in rows:
        ws.append([name, dr, cr])
        c = ws.cell(row=ws.max_row, column=1)
        c.font = Font(bold=style == "b", italic=style == "i"); c.alignment = Alignment(indent=ind)
    f = tmp_path / "gs.xlsx"; wb.save(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    scan = lg.scan_balances(f)
    names = [(g["type"], g["parent"], g["count"]) for g in scan["groups"]]
    assert names == [("Other Payables", None, 1), ("Payable Salary", 0, 2), ("Trade", None, 1)]
    assert scan["groups"][0]["amount"] == 900 and scan["groups"][1]["path"] == "Other Payables > Payable Salary"
    assert not scan["groups"][1]["on"]                       # 'salary' is off by default
    lg.import_opening_balances(f, date(2025, 12, 31), scan=scan)
    assert {c["name"] for c in lg.summary()} == {"Locus Attorneys", "Gamma Ltd"}
    again = lg.scan_balances(f)                              # remembered by full path
    assert not again["groups"][1]["on"] and again["groups"][0]["on"]
    again["groups"][0]["on"] = False                         # whole branch out
    res = lg.import_opening_balances(f, date(2025, 12, 31), scan=again)
    assert any("Other Payables: group left out" in w and "3 parties" in w for _, w in res.skipped)


MASTERS_XML = """<ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA>
<REQUESTDESC><STATICVARIABLES><SVCURRENTCOMPANY>Demo Hospital Ltd</SVCURRENTCOMPANY></STATICVARIABLES></REQUESTDESC>
<REQUESTDATA><TALLYMESSAGE>
<GROUP NAME="SUNDRY CREDITORS"><PARENT>Current Liabilities</PARENT></GROUP>
<GROUP NAME="Trade Creditors"><PARENT>SUNDRY CREDITORS</PARENT></GROUP>
<GROUP NAME="Credit Limit 90 Days"><PARENT>Trade Creditors</PARENT></GROUP>
<GROUP NAME="IP PATIENTS"><PARENT>SUNDRY CREDITORS</PARENT></GROUP>
<GROUP NAME="Other Creditors"><PARENT>SUNDRY CREDITORS</PARENT></GROUP>
<GROUP NAME="PAYABLE SALARY &amp; WAGES"><PARENT>Other Creditors</PARENT></GROUP>
<LEDGER NAME="Alpha Pharma Ltd"><PARENT>Credit Limit 90 Days</PARENT><X>&#4;</X></LEDGER>
<LEDGER NAME="Beta Labs"><PARENT>Trade Creditors</PARENT></LEDGER>
<LEDGER NAME="John Patient"><PARENT>IP PATIENTS</PARENT></LEDGER>
<LEDGER NAME="Bills Payable"><PARENT>PAYABLE SALARY &amp; WAGES</PARENT></LEDGER>
<LEDGER NAME="Locus Attorneys"><PARENT>Other Creditors</PARENT></LEDGER>
<LEDGER NAME="Internet Charges Payable A/c"><PARENT>SUNDRY CREDITORS</PARENT></LEDGER>
</TALLYMESSAGE></REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>"""


def test_ledgerwise_balances_sorted_by_tally_masters(tmp_path):
    """Alt+F5 ledger-wise file has no group rows; the List of Accounts XML puts every ledger in its
    real group, nested, so whole groups can be left out."""
    from openpyxl import Workbook as WB
    x = tmp_path / "Master.xml"; x.write_text(MASTERS_XML, encoding="utf-16")
    wb = WB(); ws = wb.active
    ws.append(["", "SUNDRY CREDITORS"]); ws.append(["Particulars", "1-Jan-2025 to 31-Dec-2025"])
    ws.append(["", "Closing Balance"]); ws.append(["", "Debit", "Credit"])
    for name, dr, cr in (("Alpha Pharma Ltd", None, 1000), ("Beta Labs", 200, None), ("John Patient", None, 300),
                         ("Bills Payable", None, 500), ("Locus Attorneys", None, 400),
                         ("Internet Charges Payable A/c", None, 50), ("New Supplier Ltd", None, 70)):
        ws.append([name, dr, cr])
    f = tmp_path / "lw.xlsx"; wb.save(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    flat = lg.scan_balances(f)
    assert [g["type"] for g in flat["groups"]] == ["Directly under SUNDRY CREDITORS"] and not flat["masters"]
    from ledger.tally_groups import is_tally_xml
    assert is_tally_xml(x) and not is_tally_xml(f)
    lg.load_tally_masters(x)
    scan = lg.scan_balances(f)
    tree = [(g["path"], sorted(g["parties"])) for g in scan["groups"]]
    assert tree == [("IP PATIENTS", ["John Patient"]),
                    ("Other Creditors", ["Locus Attorneys"]),
                    ("Other Creditors > PAYABLE SALARY & WAGES", ["Bills Payable"]),
                    ("Trade Creditors", ["Beta Labs"]),
                    ("Trade Creditors > Credit Limit 90 Days", ["Alpha Pharma Ltd"]),
                    ("Directly under SUNDRY CREDITORS", ["Internet Charges Payable A/c"]),
                    ("Not in the List of Accounts", ["New Supplier Ltd"])]
    g = {e["path"]: e for e in scan["groups"]}
    assert not g["IP PATIENTS"]["on"] and not g["Other Creditors > PAYABLE SALARY & WAGES"]["on"]
    assert g["Trade Creditors"]["amount"] == 800 and scan["masters"]["company"] == "Demo Hospital Ltd"
    lg.import_opening_balances(f, date(2025, 12, 31), scan=scan)
    assert {c["name"] for c in lg.summary()} == {"Alpha Pharma Ltd", "Beta Labs", "Locus Attorneys",
                                                  "Internet Charges Payable A/c", "New Supplier Ltd"}
