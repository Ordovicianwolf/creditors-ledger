"""Creditors Ledger: a side-ledger beside Tally.

Fixes two Tally problems for management purposes:
  * prior years never closed -> opening balances are rebuilt from outstanding invoices at a cut-off
  * bill-wise payments not tied to an invoice become silent 'advances' -> here they sit in an
    Unallocated bucket until you allocate them (FIFO suggestion or by hand).
"""
from core import paths
from core.excel_io import load_map
from core.widgets import AppShell
from ledger import pages
from ledger.store import Ledger

APP_NAME = "Creditors Ledger"
APP_VERSION = "1.0.0"


def _maximise(win):
    try:
        win.state("zoomed")  # Windows
    except Exception:
        pass  # other platforms: keep the default size


def main():
    data = paths.data_dir(APP_NAME)
    app = AppShell(APP_NAME, f"Side-ledger  ·  v{APP_VERSION}")
    app.ledger = Ledger(data / "creditors.db", load_map(paths.config_file("column_map.json")))
    app.focus_creditor = None
    app.add_page("Overview", "◧", pages.Overview)
    app.add_page("Import", "⇩", pages.ImportPage)
    app.add_page("Allocate", "⇄", pages.Allocate)
    app.add_page("Statement", "☰", pages.Statement)
    app.add_page("Age analysis", "◔", pages.Ageing)
    app.footer.configure(text=f"Data: {data}")
    app.load_prefs(data / "ui.json")
    app.show("Overview" if app.ledger.cutoff else "Import")
    app.after(0, lambda: _maximise(app))
    app.mainloop()


if __name__ == "__main__":
    main()
