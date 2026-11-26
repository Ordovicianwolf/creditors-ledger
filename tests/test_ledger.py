"""Run:  python -m pytest -q   (or: python tests/test_ledger.py)"""
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core.excel_io import load_map, parse_amount, parse_date  # noqa: E402
from ledger.store import Ledger  # noqa: E402

SAMPLES = ROOT / "samples"
CUT = date(2026, 6, 30)


def fresh(tmp):
    lg = Ledger(Path(tmp) / "t.db", load_map(ROOT / "config" / "column_map.json"))
    inv = lg.import_invoices(SAMPLES / "Tally_Bills_Payable_30-Jun-2026.xlsx", CUT)
    pay = lg.import_payments(SAMPLES / "Tally_Payment_Register_Jul-Nov-2026.xlsx")
    return lg, inv, pay


def test_parsers():
    assert parse_amount("12,500.00 Cr") == 12500.0
    assert parse_amount("(1,000)") == 1000.0
    assert parse_amount("") is None
    assert parse_date("1-Apr-25") == date(2025, 4, 1)
    assert parse_date("30/06/2026") == date(2026, 6, 30)


def test_imports_skip_totals_dupes_and_precutoff(tmp_path):
    lg, inv, pay = fresh(tmp_path)
    assert inv.added == 64 and not inv.skipped
    reasons = " ".join(r for _, r in pay.skipped)
    assert "cut-off" in reasons and "duplicate" in reasons and len(pay.skipped) == 2
    # re-import is idempotent
    again = lg.import_invoices(SAMPLES / "Tally_Bills_Payable_30-Jun-2026.xlsx", CUT)
    assert again.added == 0 and len(again.skipped) == 64
    # everything unallocated to begin with
    assert all(p["unallocated"] == p["amount"] for p in lg.payments())


def test_fifo_partial_and_balances(tmp_path):
    lg, *_ = fresh(tmp_path)
    before = {s["id"]: s["balance"] for s in lg.summary()}
    p = lg.payments(unallocated_only=True)[0]
    plan = lg.fifo_suggestion(p["id"])
    invs = {i["id"]: i for i in lg.invoices(p["creditor_id"], open_only=True)}
    dates = [invs[i]["inv_date"] for i, _ in plan]
    assert dates == sorted(dates)                       # oldest first
    assert sum(a for _, a in plan) == p["amount"]       # whole payment used
    assert all(a <= invs[i]["outstanding"] for i, a in plan)
    lg.allocate(p["id"], plan)
    assert lg.payment(p["id"])["unallocated"] == 0
    # allocation moves money between buckets; it never changes the net balance
    assert {s["id"]: s["balance"] for s in lg.summary()} == before
    # over-allocation refused
    try:
        lg.allocate(p["id"], [(plan[0][0], 1)])
        raise AssertionError("should refuse")
    except ValueError:
        pass
    lg.unallocate(p["id"])
    assert lg.payment(p["id"])["unallocated"] == p["amount"]


def test_statement_and_ageing_agree(tmp_path):
    lg, *_ = fresh(tmp_path)
    lg.auto_allocate_all()
    for s in lg.summary():
        st = lg.statement(s["id"])
        assert st[-1]["balance"] == s["balance"]
    age = lg.ageing(date(2026, 11, 26))
    total_net = sum(r["net"] for r in age)
    assert total_net == sum(s["balance"] for s in lg.summary())
    kestrel = [r for r in age if r["creditor"].startswith("Kestrel")][0]
    assert kestrel["invoices"] == 0 and kestrel["unallocated"] == 45000000


if __name__ == "__main__":
    import tempfile
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            with tempfile.TemporaryDirectory() as d:
                fn(Path(d)) if fn.__code__.co_argcount else fn()
            print("ok", name)
