"""Templates for non-Tally systems, and the 'match columns' step for unknown headers."""
import shutil
import sys
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core.excel_io import MappingError, guess_header, load_map, read_mapped, remember_headers  # noqa: E402
from ledger.store import Ledger, c2m  # noqa: E402
from ledger.templates import write_templates  # noqa: E402


def _fill_from_example(f):
    """What a user does: copy the Example rows into the first sheet."""
    wb = openpyxl.load_workbook(f)
    for row in wb["Example"].iter_rows(min_row=2, values_only=True):
        wb["Fill this"].append(row)
    wb.save(f)


def test_filled_templates_import_without_matching(tmp_path):
    files = {f.name.split(" - ")[1].split(" template")[0]: f for f in write_templates(tmp_path)}
    assert set(files) == {"1a Outstanding bills", "1b Opening balances", "2 Payments"}
    for f in files.values():
        _fill_from_example(f)
    lg = Ledger(tmp_path / "t.db", load_map(ROOT / "config" / "column_map.json"))
    cut = date(2026, 6, 30)
    assert lg.import_invoices(files["1a Outstanding bills"], cut).added == 3
    assert lg.import_payments(files["2 Payments"]).added == 2
    bal = {c["name"]: c2m(c["balance"]) for c in lg.summary()}
    assert bal == {"Apex Office Supplies Ltd": 1730000 - 1250000, "Bluewave Logistics": 3600000 - 2000000}

    lg2 = Ledger(tmp_path / "t2.db", load_map(ROOT / "config" / "column_map.json"))
    lg2.import_opening_balances(files["1b Opening balances"], cut)
    bal = {c["name"]: c2m(c["balance"]) for c in lg2.summary()}
    assert bal["Crestline Fuel Services"] == -250000 and bal["Bluewave Logistics"] == 3600000   # advance = Dr


def test_unknown_headers_are_matched_once_and_remembered(tmp_path):
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Acme Ltd - Unpaid supplier bills"]); ws.append([])
    ws.append(["Biller", "Our Ref", "Bill Dated", "Still Owed", "Notes"])
    ws.append(["Kilimanjaro Traders", "KT-77", datetime(2026, 5, 2), 125000, "x"])
    f = tmp_path / "other.xlsx"; wb.save(f)
    map_src = tmp_path / "column_map.json"; shutil.copy(ROOT / "config" / "column_map.json", map_src)
    fields = load_map(map_src)["invoices"]
    with pytest.raises(MappingError):
        read_mapped(f, fields)
    headers, auto, sample = guess_header(f, fields)
    assert headers[:4] == ["Biller", "Our Ref", "Bill Dated", "Still Owed"] and sample["Still Owed"] == 125000
    chosen = {"creditor": "Biller", "invoice_no": "Our Ref", "date": "Bill Dated", "amount": "Still Owed"}
    local = tmp_path / "local" / "column_map.json"
    m = remember_headers(map_src, "invoices", chosen, auto, save_to=local)
    assert local.exists() and m["invoices"]["creditor"]["aliases"][-1] == "Biller"
    assert m["invoices"]["invoice_no"]["aliases"][0] == "Supplier Invoice No."   # Tally order untouched
    lg = Ledger(tmp_path / "t.db", m)
    assert lg.import_invoices(f, date(2026, 6, 30)).added == 1
