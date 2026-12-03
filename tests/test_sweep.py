"""Edge cases found in the Dec-2026 bug sweep."""
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook  # noqa: E402

from core.excel_io import load_map  # noqa: E402
from ledger.store import Ledger, c2m, m2c  # noqa: E402


def _lg(tmp):
    return Ledger(Path(tmp) / "t.db", load_map(ROOT / "config" / "column_map.json"))


def test_past_ageing_counts_advance_used_on_a_later_bill(tmp_path):
    """Paid 10 Jan, bill arrives 5 Feb and the payment is allocated to it. As at 31 Jan we had an
    advance of 1,000 (net -1,000); before the fix the payment vanished and net showed 0."""
    lg = _lg(tmp_path)
    cid = lg.creditor_id("Alpha")
    lg.con.execute("INSERT INTO invoices(creditor_id,inv_no,inv_date,amount,kind) VALUES(?,?,?,?,'bill')",
                   (cid, "B1", "2026-02-05", m2c(1000)))
    lg.con.execute("INSERT INTO payments(creditor_id,pay_date,amount,reference) VALUES(?,?,?,?)",
                   (cid, "2026-01-10", m2c(1000), "PV1"))
    lg.auto_allocate_all()
    jan = lg.ageing(date(2026, 1, 31))
    assert len(jan) == 1 and c2m(jan[0]["unallocated"]) == 1000 and c2m(jan[0]["net"]) == -1000
    feb = lg.ageing(date(2026, 2, 28))
    assert feb == []   # settled by then


def _gs(path, rows):
    wb = Workbook(); ws = wb.active
    ws.append(["Particulars", "Opening Balance"])
    for r in rows:
        ws.append(list(r))
    wb.save(path)
    return path


def test_lump_balance_at_another_date_is_not_counted_twice(tmp_path):
    lg = _lg(tmp_path)
    f = _gs(tmp_path / "gs.xlsx", [("Alpha", "1,000.00 Cr"), ("Beta", "200.00 Dr")])
    assert lg.import_opening_balances(f, date(2024, 12, 31)).added == 2
    again = lg.import_opening_balances(f, date(2025, 12, 31))   # same file, cut-off typed differently
    assert again.added == 0 and len(again.skipped) == 2
    assert all("already has an opening balance" in why for _, why in again.skipped)
    bal = {c["name"]: c2m(c["balance"]) for c in lg.summary()}
    assert bal == {"Alpha": 1000, "Beta": -200}


def test_table_total_stays_at_the_bottom_when_sorted():
    import os
    if not os.environ.get("DISPLAY"):
        import pytest
        pytest.skip("needs a display")
    import customtkinter as ctk
    from core.widgets import DataTable, style_treeview
    root = ctk.CTk()
    try:
        style_treeview(root)
        t = DataTable(root, [("name", "Name", 100, "w"), ("d", "Date", 80, "w"), ("amt", "Amt", 80, "e")])
        rows = [{"name": "Zeta", "d": "05-Mar-2026", "amt": 5.0}, {"name": "Alpha", "d": "01-Dec-2025", "amt": None},
                {"name": "Mike", "d": "20-Jan-2026", "amt": 9.0}]
        t.load(rows, footer=[{"name": "TOTAL", "amt": 14.0}])
        for key in ("name", "name", "d", "amt", "amt"):
            t._sort(key)
            assert t.rows()[-1]["name"] == "TOTAL"
        t._sort("d"); t._sort("d")    # ascending again
        assert [r["name"] for r in t.rows()] == ["Alpha", "Mike", "Zeta", "TOTAL"]   # by date, not by text
        t._sort("amt")
        assert t.rows()[2]["name"] == "Alpha"    # blank amount last, total after it
        t.tree.selection_set(str(3))
        assert t.selected() == []   # the total row can't be picked as a creditor
    finally:
        root.destroy()


def _bills(path, rows):
    wb = Workbook(); ws = wb.active
    ws.append(["Party's Name", "Ref. No.", "Date", "Pending Amount"])
    for r in rows:
        ws.append(list(r))
    wb.save(path)
    return path


def test_repeated_invoice_number_same_amount_is_asked_not_skipped(tmp_path):
    lg = _lg(tmp_path)
    cut = date(2026, 6, 30)
    f1 = _bills(tmp_path / "a.xlsx", [("Alpha", "INV-1", "10-Jan-2026", 500), ("Beta", "INV-1", "10-Jan-2026", 500)])
    assert lg.import_invoices(f1, cut).added == 2          # same number, two suppliers: both real
    again = lg.import_invoices(f1, cut)                    # the same file again: plain duplicates
    assert again.added == 0 and len(again.skipped) == 2 and not again.repeats
    f2 = _bills(tmp_path / "b.xlsx", [("Alpha", "INV-1", "12-Jan-2026", 500),     # same no.+amount, new date: ask
                                      ("Alpha", "INV-1", "05-Jan-2025", 800)])    # reused no., other amount: loads
    res = lg.import_invoices(f2, cut)
    assert res.added == 1 and len(res.repeats) == 1
    lg.settle_repeats(res, accepted=set())
    assert res.added == 1 and "left out as you chose" in res.skipped[-1][1]
    res = lg.import_invoices(f2, cut)        # this time say it is a real bill
    assert len(res.repeats) == 1
    lg.settle_repeats(res, accepted={0})
    alpha = sorted(c2m(i["amount"]) for i in lg.invoices(lg.creditor_id("Alpha")))
    assert alpha == [500, 500, 800]
    lg.undo_import(res.import_id)            # undo removes an accepted repeat too
    assert sorted(c2m(i["amount"]) for i in lg.invoices(lg.creditor_id("Alpha"))) == [500, 800]


def test_old_database_keeps_allocations_through_the_upgrade(tmp_path):
    import sqlite3
    from core.db import connect, migrate
    from ledger.store import MIGRATIONS
    db = tmp_path / "old.db"
    con = connect(db); migrate(con, MIGRATIONS[:2])
    con.execute("INSERT INTO creditors(name,key) VALUES('A','a')")
    con.execute("INSERT INTO invoices(creditor_id,inv_no,inv_date,amount) VALUES(1,'X','2026-01-01',100)")
    con.execute("INSERT INTO payments(creditor_id,pay_date,amount) VALUES(1,'2026-02-01',100)")
    con.execute("INSERT INTO allocations(payment_id,invoice_id,amount,at) VALUES(1,1,100,'now')")
    con.commit(); con.close()
    lg = Ledger(db, load_map(ROOT / "config" / "column_map.json"))
    assert lg.con.execute("SELECT COUNT(*) FROM allocations").fetchone()[0] == 1
    assert lg.con.execute("PRAGMA foreign_keys").fetchone()[0] == 1
    assert lg.con.execute("PRAGMA foreign_key_check").fetchall() == []
    lg.con.execute("INSERT INTO invoices(creditor_id,inv_no,inv_date,amount) VALUES(1,'X','2027-01-01',100)")
    try:
        lg.con.execute("INSERT INTO invoices(creditor_id,inv_no,inv_date,amount) VALUES(99,'Y','2027-01-01',1)")
        raise AssertionError("foreign keys should still be enforced")
    except sqlite3.IntegrityError:
        pass
