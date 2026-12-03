"""Screens of the creditors ledger. Each page is a frame built fresh when opened."""
import os
import subprocess
import sys
from datetime import date
from tkinter import filedialog

import customtkinter as ctk
import pandas as pd

from core import theme as T
from core.excel_io import MappingError, export, guess_header, load_map, parse_date, remember_headers
from core.paths import app_dir, config_file
from core.widgets import Card, DataTable, Kpi, button, page_header, tkfont, toast

from .store import AGE_BUCKETS, Ledger, c2m, m2c


def _d(iso):
    return date.fromisoformat(iso).strftime("%d-%b-%Y") if iso else ""


def _open_file(path):
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", str(path)])


def _save_as(app, default_name):
    return filedialog.asksaveasfilename(parent=app, defaultextension=".xlsx", initialfile=default_name,
                                        filetypes=[("Excel", "*.xlsx")])


def _export(app, default_name, sheets, title):
    path = _save_as(app, default_name)
    if not path:
        return
    try:
        export(path, sheets, title)
        toast(app, f"Saved {os.path.basename(path)}")
        _open_file(path)
    except PermissionError:
        toast(app, "Could not save: the file is open in Excel. Close it and try again.", "bad", 6000)


def _creditor_picker(master, app, on_change, include_all=False):
    names = [c["name"] for c in app.ledger.creditors()]
    opts = (["All creditors"] if include_all else []) + names
    var = ctk.StringVar(value=getattr(app, "focus_creditor", None) or (opts[0] if opts else ""))
    if var.get() not in opts and opts:
        var.set(opts[0])
    cb = ctk.CTkComboBox(master, values=opts or ["(no creditors yet)"], variable=var, width=300, height=34,
                         command=lambda v: on_change(v), fg_color=T.NAVY_CARD, border_color=T.EDGE,
                         button_color=T.NAVY_CARD_2, dropdown_fg_color=T.NAVY_CARD, font=T.font(12))
    return cb, var


def _cid(app, name):
    return None if not name or name == "All creditors" else app.ledger.creditor_id(name, create=False)


# ------------------------------------------------------------------ Overview
class Overview(ctk.CTkFrame):
    COLS = [("name", "Creditor", 260, "w"), ("open_count", "Open bills", 90, "e"),
            ("invoices_due", "Invoices due", 150, "e"), ("unallocated", "Unallocated paid", 150, "e"),
            ("balance", "Net balance", 150, "e")]

    def __init__(self, master, app):
        super().__init__(master, fg_color="transparent")
        self.app = app
        cut = app.ledger.cutoff
        page_header(self, "Overview", f"Opening balances cut-off: {cut:%d-%b-%Y}" if cut else
                    "No data yet. Start on the Import page.")
        k = ctk.CTkFrame(self, fg_color="transparent"); k.pack(fill="x", pady=(0, 14))
        self.k = [Kpi(k, "Invoices due"), Kpi(k, "Unallocated payments", colour=T.WARN),
                  Kpi(k, "Net balance owed"), Kpi(k, "Creditors")]
        for i, w in enumerate(self.k):
            w.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0))
            k.grid_columnconfigure(i, weight=1)
        bar = ctk.CTkFrame(self, fg_color="transparent"); bar.pack(fill="x", pady=(0, 8))
        ctk.CTkLabel(bar, text="Creditors  ·  double-click a row for its statement  ·  amber = we have overpaid / advance", text_color=T.MUTED,
                     font=T.font(12)).pack(side="left")
        button(bar, "Export to Excel", self.export, primary=False, width=140).pack(side="right")
        button(bar, "Auto-allocate all (FIFO)", self.auto, width=190).pack(side="right", padx=8)
        self.table = DataTable(self, self.COLS, height=16)
        self.table.pack(fill="both", expand=True)
        self.table.tree.bind("<Double-1>", self.open_statement)
        self.refresh()

    def refresh(self):
        rows = self.app.ledger.summary()
        for r in rows:
            r["_tag"] = "warn" if r["balance"] < 0 else (None if r["balance"] else "muted")
            for f in ("invoices_due", "unallocated", "balance"):
                r[f] = c2m(r[f])
        self.rows = rows
        tot = lambda f: round(sum(r[f] for r in rows), 2)  # noqa: E731
        footer = [{"name": "TOTAL", "_tag": "bold", "open_count": sum(r["open_count"] for r in rows),
                   **{f: tot(f) for f in ("invoices_due", "unallocated", "balance")}}] if rows else []
        self.table.load(rows, footer=footer)
        self.k[0].set(T.money(tot("invoices_due")))
        self.k[1].set(T.money(tot("unallocated")))
        self.k[2].set(T.money(tot("balance")))
        self.k[3].set(str(len(rows)))

    def auto(self):
        n = self.app.ledger.auto_allocate_all()
        toast(self.app, f"Allocated {T.money(c2m(n))} oldest-invoice-first." if n else "Nothing left to allocate.",
              "good" if n else "warn")
        self.refresh()

    def open_statement(self, _e):
        sel = self.table.selected()
        if sel:
            self.app.focus_creditor = sel[0]["name"]
            self.app.show("Statement")

    def export(self):
        df = pd.DataFrame([{c[1]: r[c[0]] for c in self.COLS} for r in self.table.rows()])
        _export(self.app, f"Creditors_summary_{date.today():%Y-%m-%d}.xlsx", {"Summary": df},
                f"Creditors summary as at {date.today():%d-%b-%Y}")


# ------------------------------------------------------------------ Import
class ImportPage(ctk.CTkFrame):
    def __init__(self, master, app):
        super().__init__(master, fg_color="transparent")
        self.app = app
        page_header(self, "Import from Excel",
                    "Step 1: the opening position at the cut-off (bill-wise, or one balance per creditor).  "
                    "Step 2: payments after the cut-off land in Unallocated.")
        card = ctk.CTkFrame(self, fg_color=T.NAVY_CARD, corner_radius=14, border_width=1, border_color=T.EDGE); card.pack(fill="x")
        r1 = ctk.CTkFrame(card, fg_color="transparent"); r1.pack(fill="x", padx=18, pady=(16, 8))
        ctk.CTkLabel(r1, text="Cut-off date", font=T.font(12, "bold"), width=110, anchor="w").pack(side="left")
        cut = app.ledger.cutoff
        box = ctk.CTkFrame(r1, fg_color="transparent"); box.pack(side="left")
        self.cut = ctk.CTkEntry(box, width=150, height=34, placeholder_text="30-06-2026", fg_color=T.NAVY_BG,
                                border_color=T.EDGE, border_width=2)
        if cut:
            self.cut.insert(0, cut.strftime("%d-%m-%Y"))
        self.cut.pack(anchor="w")
        self.cut_status = ctk.CTkLabel(box, text="", font=T.font(11), anchor="w", height=16, width=200)
        self.cut_status.pack(anchor="w", pady=(2, 0))
        self.cut.bind("<KeyRelease>", lambda e: self._cut_status())
        self.cut.bind("<FocusOut>", lambda e: self._cut_status())
        self._cut_status()
        button(r1, "1a.  Import outstanding invoices", self.do_invoices, width=260,
               tip="Bill by bill, with ageing.\nTally: Bills Payable as at the cut-off, or a voucher register "
                   "(e.g. Purchases) for bills after it.").pack(side="left", padx=12)
        ctk.CTkLabel(r1, text="or", font=T.font(12), text_color=T.MUTED).pack(side="left")
        button(r1, "1b.  Import opening balances", self.do_balances, width=340,
               tip="One total per creditor, when bills aren't available (e.g. company split by year).\n"
                   "Tally: Group Summary of Sundry Creditors, Detailed, period ending at the cut-off.").pack(side="left", padx=12)
        r2 = ctk.CTkFrame(card, fg_color="transparent"); r2.pack(fill="x", padx=18, pady=(0, 16))
        ctk.CTkLabel(r2, text="", width=110).pack(side="left")
        ctk.CTkLabel(r2, text="", width=140).pack(side="left")
        button(r2, "2.  Import payments", self.do_payments, width=260,
               tip="Payments after the cut-off; they wait in Unallocated.\nTally: Payment Register exported to Excel.").pack(side="left", padx=12)
        button(r2, "Edit column names", lambda: _open_file(config_file("column_map.json")),
               primary=False, width=160).pack(side="right")
        button(r2, "Templates", self._templates, primary=False, width=120,
               tip="Excel templates for bills, opening balances and payments.\n"
                   "For Manager.io, QuickBooks, Oracle or any system: paste your data in and import.").pack(side="right", padx=8)

        self.skip_card = Card(self, "Rows not imported", "Last import  ·  grouped by reason, every row, or all past imports")
        self.skip_card.pack(fill="both", expand=True, pady=(14, 0))
        self.view = ctk.StringVar(value="By reason")
        ctk.CTkSegmentedButton(self.skip_card.actions, values=["By reason", "Every row", "History"], variable=self.view,
                               command=lambda v: self._load_log(), font=T.font(12), height=30, width=300,
                               selected_color=T.ACCENT, unselected_color=T.NAVY_CARD_2).pack(side="left")
        self.export_btn = button(self.skip_card.actions, "Export list", self._export_log, primary=False, width=110)
        self.export_btn.pack(side="left", padx=(8, 0))
        self.undo_btn = button(self.skip_card.actions, "Undo selected import", self._undo, primary=False, width=180,
                               tip="Removes everything that file added: bills, opening balances, payments, debit notes.\n"
                                   "Allocations touching them are removed too. The file stays in History marked UNDONE.")
        self.log = DataTable(self.skip_card.body, [("reason", "Reason", 380, "w"), ("rows", "Rows", 80, "e"),
                                                   ("where", "Excel rows", 300, "w")], height=8,
                             empty="Nothing skipped. Every row of the last file went in.")
        self.log.pack(fill="both", expand=True)
        self.skipped, self.skipped_file = [], ""
        self.after(10, self._load_log)
        self.hist = DataTable(self.skip_card.body, [("at", "When", 150, "w"), ("filename", "File", 420, "w"),
                                                    ("added", "Added", 90, "e"), ("skipped", "Skipped", 90, "e")],
                              height=8, empty="No files imported yet.")
        footer = ctk.CTkFrame(self, fg_color="transparent"); footer.pack(fill="x", pady=(10, 0))
        button(footer, "Start over (delete all data)", self.reset, primary=False, width=220).pack(side="right")
        self.refresh()

    def refresh(self):
        rows = [dict(r) for r in self.app.ledger.con.execute("SELECT * FROM imports ORDER BY id DESC")]
        for r in rows:
            r["filename"] = os.path.basename(r["filename"] or "")
            r["at"] = r["at"].replace("T", " ")
            r["at"] = r["at"][:16]
            r["filename"] = f"{r['filename']}  ({r['kind']})"
            if r.get("undone_at"):
                r["filename"] += f"  ·  UNDONE {r['undone_at'][:16].replace('T', ' ')}"
                r["_tag"] = "muted"
            r["added"], r["skipped"] = r["added"] or 0, r["skipped"] or 0   # ints: sort as numbers
        self.hist.load(rows)

    def _cut_status(self):
        """Say what date the box holds, as you type: green when it reads as a date, red when not."""
        text = self.cut.get().strip()
        d = parse_date(text) if text else None
        used = self.app.ledger.cutoff
        if not text:
            msg, col = "Type the cut-off, e.g. 30-06-2026", T.MUTED
        elif not d:
            msg, col = "Not a date. Use dd-mm-yyyy", T.BAD
        elif used and d == used:
            msg, col = f"\u2713 {d:%d %b %Y} \u00b7 in use", T.GOOD
        else:
            msg, col = f"\u2713 {d:%d %b %Y} \u00b7 used on next import", T.GOOD
        self.cut_status.configure(text=msg, text_color=col)
        self.cut.configure(border_color=T.BAD if text and not d else (T.GOOD if d else T.EDGE))

    def set_cutoff(self, d):
        self.cut.delete(0, "end"); self.cut.insert(0, d.strftime("%d-%m-%Y"))
        self._cut_status()

    def _cut_ok(self, cut):
        """Changing the cut-off after data is in moves the line between opening and later items
        for everything already loaded, so say so and ask once."""
        used = self.app.ledger.cutoff
        has_data = self.app.ledger.con.execute(
            "SELECT EXISTS(SELECT 1 FROM invoices) OR EXISTS(SELECT 1 FROM payments)").fetchone()[0]
        if not used or cut == used or not has_data:
            return True
        return confirm(self.app, "Change the cut-off date?",
                       f"The data already loaded uses {used:%d-%b-%Y}. This import would change it to {cut:%d-%b-%Y}.\n\n"
                       "Payments on or before the new date will be refused as already in opening balances. "
                       "If the old date was a typo, Cancel and put it back.",
                       f"Use {cut:%d-%b-%Y}", danger=False)

    def _match(self, kind, path):
        """Headers not recognised: ask which column is which, remember it, and say if the import can go on."""
        d = MatchColumnsDialog(self.app, kind, self.app.ledger.map[kind], path)
        self.app.wait_window(d)
        if not d.ok:
            return False
        self.app.ledger.map = remember_headers(config_file("column_map.json"), kind, d.chosen, d.auto,
                                               save_to=app_dir() / "config" / "column_map.json")
        return True

    def _load_masters(self, path):
        """Read Tally's List of Accounts (XML). A small window says so while it reads (a few seconds),
        then one message that stays until it's answered says what was loaded and what comes next."""
        busy = _Modal(self.app, "Reading", "420x130")
        ctk.CTkLabel(busy, text="Reading Tally's List of Accounts...\nThis takes a few seconds.",
                     font=T.font(13), text_color=T.TEXT, justify="left").pack(padx=20, pady=30, anchor="w")
        busy.configure(cursor="watch"); self.app.configure(cursor="watch")
        self.app.update()
        try:
            m = self.app.ledger.load_tally_masters(path)
        except Exception as e:  # noqa: BLE001  not XML, or not the masters export
            m = None
            err = str(e)
        finally:
            self.app.configure(cursor=""); busy.destroy()
        if m is None:
            confirm(self.app, "That isn't the List of Accounts",
                    f"{os.path.basename(path)} couldn't be read as Tally's List of Accounts.\n\n{err}\n\n"
                    "In Tally: Display > List of Accounts, export (Alt+E) with format XML.",
                    "OK", danger=False, cancel_text="Close")
            return False
        return True

    def _masters_loaded(self):
        """After the XML: say what was loaded and offer the next step. True = pick the balances file now."""
        m = self.app.ledger.tally_masters()
        return confirm(
            self.app, "List of Accounts loaded",
            f"{len(m['ledgers']):,} ledgers in {len(m['groups']):,} groups"
            + (f" from {m['company']}" if m.get("company") else "") + ".\n"
            "Saved, so you only load it again after adding ledgers or groups in Tally.\n\n"
            "Next: pick the balances file. In Tally that is Group Summary of Sundry Creditors, "
            "ledger-wise (Alt+F5), exported to Excel.",
            "Pick balances file", danger=False, cancel_text="Later")

    def _templates(self):
        folder = filedialog.askdirectory(parent=self.app, title="Save the templates in which folder?",
                                         initialdir=self.app.ledger.get("last_import_dir") or None)
        if not folder:
            return
        from .templates import write_templates
        try:
            files = write_templates(folder)
        except PermissionError:
            return toast(self.app, "Could not save: a template is open in Excel. Close it and try again.", "bad", 6000)
        toast(self.app, f"{len(files)} templates saved in {folder}", "good")
        _open_file(folder)

    def _pick(self):
        # Start where the last file came from; Tally exports often sit in its own install folder.
        start = self.app.ledger.get("last_import_dir") or ""
        path = filedialog.askopenfilename(
            parent=self.app, initialdir=start if start and os.path.isdir(start) else None,
            filetypes=[("Excel, CSV or Tally XML", "*.xlsx *.xls *.XLSX *.XLS *.csv *.CSV *.xml *.XML"), ("All files", "*.*")])
        if path:
            self.app.ledger.set("last_import_dir", os.path.dirname(path))
        return path

    @staticmethod
    def _reason_group(why):
        """Collapse per-row detail (invoice no., party) so 1,000 similar rows become one line."""
        if why.startswith("CHECK"):
            return why
        for pre, label in (("invoice ", "Invoice already loaded"), ("debit note ", "Debit note already loaded"),
                           ("duplicate payment", "Duplicate payment")):
            if why.startswith(pre) and ("already" in why or pre == "duplicate payment"):
                return label
        if why.startswith("invoice ") and "same number and amount" in why:
            return "Repeated invoice number and amount: left out as you chose"
        if " to " in why and why.endswith("party left out as you chose"):
            return why.split(" to ")[0] + ": party left out as you chose"
        return why

    def _load_log(self):
        hist = self.view.get() == "History"
        (self.log.pack_forget if hist else self.hist.pack_forget)()
        (self.hist if hist else self.log).pack(fill="both", expand=True)
        (self.export_btn.pack_forget if hist else self.undo_btn.pack_forget)()
        (self.undo_btn if hist else self.export_btn).pack(side="left", padx=(8, 0))
        if hist:
            return
        if self.view.get() == "Every row":
            rows = [{"reason": why, "rows": None, "where": f"    row {r}",
                     "_tag": "bad" if why.startswith("CHECK") else "warn"} for r, why in self.skipped]
        else:
            groups = {}
            for r, why in self.skipped:
                groups.setdefault(self._reason_group(why), []).append(r)
            rows = []
            for why, rs in sorted(groups.items(), key=lambda kv: -len(kv[1])):
                where = "    " + ", ".join(str(x) for x in rs[:4]) + (f"  … +{len(rs) - 4:,} more" if len(rs) > 4 else "")
                rows.append({"reason": why, "rows": len(rs), "where": where,
                             "_tag": "bad" if why.startswith("CHECK") else None})
        self.log.load(rows)
        n = len(self.skipped)
        self.skip_card.set_badge(f"{n:,} skipped" if n else "", T.WARN)

    def _undo(self):
        sel = self.hist.selected()
        if not sel:
            return toast(self.app, "Pick a file in History first.", "warn")
        r = sel[0]
        if r.get("undone_at"):
            return toast(self.app, "That import was already undone.", "warn")
        imp = self.app.ledger.import_impact(r["id"])
        msg = (f"{r['filename']}\nimported {r['at']}\n\nThis removes {imp['invoices']:,} bill/opening line(s) and "
               f"{imp['payments']:,} payment/debit-note line(s) that this file added.")
        if imp["allocations"]:
            msg += (f"\n\n{imp['allocations']:,} allocation(s) touch them and will be removed too; "
                    "the other side goes back to open / Unallocated.")
        if not confirm(self.app, "Undo this import?", msg, "Undo import"):
            return
        self.app.ledger.undo_import(r["id"])
        toast(self.app, f"Undone: {r['filename']}", "warn")
        self.refresh()

    def _export_log(self):
        if not self.skipped:
            return toast(self.app, "Nothing to export: no rows were skipped.", "warn")
        df = pd.DataFrame([{"Excel row": r, "Reason": why} for r, why in self.skipped])
        stem = os.path.splitext(self.skipped_file)[0]
        _export(self.app, f"Not_imported_{stem}.xlsx", {"Not imported": df}, f"Rows not imported from {self.skipped_file}")

    def _show(self, path, res, what):
        self.skipped, self.skipped_file = list(res.skipped), os.path.basename(path)
        self._load_log()
        toast(self.app, res.summary(what), "warn" if res.skipped else "good")
        self._cut_status()
        self.refresh()

    def do_invoices(self, path=None):
        cut = parse_date(self.cut.get())
        if not cut:
            toast(self.app, "Enter the cut-off date first, e.g. 30-06-2026.", "bad"); return
        if path is None and not self._cut_ok(cut):
            return
        path = path or self._pick()
        if not path:
            return
        from .tally_groups import is_tally_xml
        if is_tally_xml(path):   # it's the List of Accounts: keep it for opening balances
            if self._load_masters(path) and self._masters_loaded():
                self.do_balances()
            return
        try:
            scan = self.app.ledger.scan_register(path)
            if scan:  # voucher register: ask what each voucher type is
                d = VoucherTypesDialog(self.app, scan, os.path.basename(path))
                self.app.wait_window(d)
                if not d.ok:
                    return
            res = self.app.ledger.import_invoices(path, cut, scan=scan)
            if res.repeats:   # same supplier + number + amount on another date: Adam decides
                d = RepeatsDialog(self.app, res.repeats, os.path.basename(path))
                self.app.wait_window(d)
                self.app.ledger.settle_repeats(res, d.accepted)
            self._show(path, res, "invoices")
        except MappingError:
            if self._match("invoices", path):
                self.do_invoices(path)

    def do_balances(self, path=None):
        """For a Tally company split by year that only carried lump balances: Group Summary of
        Sundry Creditors with an Opening Balance column."""
        cut = parse_date(self.cut.get())
        if not cut:
            toast(self.app, "Enter the cut-off date first, e.g. 31-12-2024.", "bad"); return
        path = path or self._pick()
        if not path:
            return
        from .tally_groups import is_tally_xml
        if is_tally_xml(path):   # Tally List of Accounts (XML): remember the groups, then ask for balances
            if self._load_masters(path) and self._masters_loaded():
                self.do_balances()
            return
        try:
            scan = self.app.ledger.scan_balances(path)
            loose = scan and not scan["masters"] and (
                any(g["bare"] for g in scan["groups"]) or
                (len(scan["groups"]) == 1 and scan["groups"][0]["type"].startswith("Directly under")))
            if loose and confirm(self.app, "Sort these into Tally groups?",
                                 "This file doesn't say which group every ledger is in.\n\n"
                                 "Load Tally's List of Accounts once (Display > List of Accounts, export as XML) "
                                 "and the app puts each ledger in its real group, so you can untick a whole group.",
                                 "Pick the XML", danger=False, cancel_text="Skip"):
                x = self._pick()
                if x and self._load_masters(x):
                    scan = self.app.ledger.scan_balances(path)
            if scan:  # Tally Group Summary: pick the sub-groups and parties that are creditors
                d = GroupsDialog(self.app, scan, os.path.basename(path), cut)
                self.app.wait_window(d)
                if not d.ok:
                    return
                if d.cutoff != cut:   # took the file's date as the cut-off
                    cut = d.cutoff
                    self.set_cutoff(cut)
            if not self._cut_ok(cut):
                return
            self._show(path, self.app.ledger.import_opening_balances(path, cut, scan=scan), "opening balances")
        except MappingError:
            if self._match("balances", path):
                self.do_balances(path)

    def do_payments(self, path=None):
        if not self.app.ledger.cutoff:
            toast(self.app, "Do step 1 first (invoices or opening balances), so the cut-off is set.", "bad"); return
        path = path or self._pick()
        if not path:
            return
        from .tally_groups import is_tally_xml
        if is_tally_xml(path):   # it's the List of Accounts: keep it for opening balances
            if self._load_masters(path) and self._masters_loaded():
                self.do_balances()
            return
        try:
            self._show(path, self.app.ledger.import_payments(path), "payments")
        except MappingError:
            if self._match("payments", path):
                self.do_payments(path)

    def reset(self):
        d = ctk.CTkInputDialog(text="Type DELETE to remove all creditors, invoices, payments and allocations.",
                               title="Start over")
        if (d.get_input() or "").strip() == "DELETE":
            self.app.ledger.reset()
            toast(self.app, "All data deleted.", "warn")
            self.refresh()


# ------------------------------------------------------------------ Voucher types pop-up
class _Modal(ctk.CTkToplevel):
    def __init__(self, master, title, size):
        super().__init__(master, fg_color=T.NAVY_BG)
        self.title(title)
        self.geometry(size)
        self.transient(master)
        self.after(50, self._grab)  # grab after the window is visible (Windows needs this)

    def _grab(self):
        try:
            self.grab_set(); self.focus_force()
        except Exception:
            pass


class _Confirm(_Modal):
    def __init__(self, master, title, text, ok_text, danger=True, cancel_text="Cancel"):
        super().__init__(master, title, "560x320")
        self.ok = False
        ctk.CTkLabel(self, text=title, font=T.font(16, "bold"), text_color=T.TEXT).pack(anchor="w", padx=18, pady=(16, 6))
        ctk.CTkLabel(self, text=text, font=T.font(13), text_color=T.TEXT, wraplength=520,
                     justify="left", anchor="nw").pack(anchor="w", padx=18, pady=(4, 0), fill="both", expand=True)
        foot = ctk.CTkFrame(self, fg_color="transparent"); foot.pack(fill="x", padx=18, pady=14)
        colours = dict(fg_color=T.BAD, hover_color="#dc2626") if danger else {}
        button(foot, ok_text, self._yes, width=180, **colours).pack(side="right")
        button(foot, cancel_text, self.destroy, primary=False, width=100).pack(side="right", padx=8)

    def _yes(self):
        self.ok = True
        self.destroy()


def confirm(master, title, text, ok_text="OK", danger=True, cancel_text="Cancel"):
    d = _Confirm(master, title, text, ok_text, danger, cancel_text)
    master.wait_window(d)
    return d.ok


class PartiesDialog(_Modal):
    """Tick the parties whose vouchers of this type count."""

    def __init__(self, master, entry, question=None, counts=True):
        super().__init__(master, f"Parties: {entry['type']}", "560x560")
        self.entry = entry
        ctk.CTkLabel(self, text=question or f"Which parties' {entry['type']} vouchers go to the ledger?",
                     font=T.font(14, "bold"), text_color=T.TEXT).pack(anchor="w", padx=18, pady=(16, 8))
        bar = ctk.CTkFrame(self, fg_color="transparent"); bar.pack(fill="x", padx=18)
        button(bar, "All", lambda: self._all(True), primary=False, width=70).pack(side="left")
        button(bar, "None", lambda: self._all(False), primary=False, width=70).pack(side="left", padx=8)
        self.q = ctk.StringVar()
        ent = ctk.CTkEntry(bar, textvariable=self.q, placeholder_text="Search names…  (All/None act on what's shown)",
                           width=300, height=34, fg_color=T.NAVY_BG, border_color=T.EDGE)
        ent.pack(side="right")
        self.q.trace_add("write", lambda *_: self._filter())
        box = ctk.CTkScrollableFrame(self, fg_color=T.NAVY_CARD, corner_radius=12)
        box.pack(fill="both", expand=True, padx=18, pady=10)
        self.vars, self.boxes = {}, {}
        for name, (n, amt) in sorted(entry["parties"].items(), key=lambda kv: kv[0].lower()):
            v = ctk.BooleanVar(value=name not in entry["excluded"])
            amt_txt = T.money(abs(amt)) + ("" if counts else (" Cr" if amt >= 0 else " Dr"))
            cb = ctk.CTkCheckBox(box, text=f"{name}   ·   {n} vch   ·   {amt_txt}" if counts else f"{name}   ·   {amt_txt}",
                                 variable=v, font=T.font(12), border_color=T.EDGE, fg_color=T.ACCENT)
            cb.pack(anchor="w", pady=3, padx=6)
            self.vars[name] = v
            self.boxes[name] = cb
        foot = ctk.CTkFrame(self, fg_color="transparent"); foot.pack(fill="x", padx=18, pady=(0, 16))
        button(foot, "Done", self._done, width=110).pack(side="right")

    def _shown(self):
        q = self.q.get().strip().lower()
        return [n for n in self.vars if q in n.lower()]

    def _filter(self):
        shown = set(self._shown())
        for n, cb in self.boxes.items():
            cb.pack_forget()
        for n, cb in self.boxes.items():
            if n in shown:
                cb.pack(anchor="w", pady=3, padx=6)

    def _all(self, on):
        for n in self._shown():
            self.vars[n].set(on)

    def _done(self):
        self.entry["excluded"] = sorted(n for n, v in self.vars.items() if not v.get())
        self.destroy()


class RepeatsDialog(_Modal):
    """Bills whose supplier, invoice number and amount match one already loaded with another date.
    Could be the same bill posted twice, or a supplier reusing a number. Nothing is ticked:
    tick the ones that are real new bills. Closing the window leaves them all out."""

    def __init__(self, master, repeats, filename):
        super().__init__(master, "Repeated invoice numbers", "820x520")
        self.accepted = set()
        ctk.CTkLabel(self, text=f"{len(repeats)} bill(s) repeat an invoice number and amount already loaded",
                     font=T.font(16, "bold"), text_color=T.TEXT).pack(anchor="w", padx=18, pady=(16, 0))
        ctk.CTkLabel(self, text=f"{filename}  \u00b7  Same supplier, same number, same amount, different date. "
                     "Tick the ones that are real new bills; unticked ones are left out and listed in Rows not imported.",
                     font=T.font(12), text_color=T.MUTED, wraplength=780, justify="left").pack(anchor="w", padx=18, pady=(2, 10))
        bar = ctk.CTkFrame(self, fg_color="transparent"); bar.pack(fill="x", padx=18)
        button(bar, "Tick all", lambda: [v.set(True) for v in self.vars], primary=False, width=90).pack(side="left")
        button(bar, "Untick all", lambda: [v.set(False) for v in self.vars], primary=False, width=100).pack(side="left", padx=8)
        box = ctk.CTkScrollableFrame(self, fg_color=T.NAVY_CARD, corner_radius=12)
        box.pack(fill="both", expand=True, padx=18, pady=10)
        self.vars = []
        for r in repeats:
            v = ctk.BooleanVar(value=False)
            ctk.CTkCheckBox(box, variable=v, font=T.font(12), border_color=T.EDGE, fg_color=T.ACCENT, text_color=T.TEXT,
                            text=f"{r['creditor']}  \u00b7  {r['inv_no']}  \u00b7  {T.money(r['amount'])}  \u00b7  "
                                 f"this file {r['date']:%d-%b-%Y}, already loaded {r['loaded']:%d-%b-%Y}"
                            ).pack(anchor="w", pady=3, padx=6)
            self.vars.append(v)
        foot = ctk.CTkFrame(self, fg_color="transparent"); foot.pack(fill="x", padx=18, pady=(0, 16))
        button(foot, "Load ticked", self._go, width=130).pack(side="right")
        button(foot, "Leave all out", self.destroy, primary=False, width=130).pack(side="right", padx=8)

    def _go(self):
        self.accepted = {i for i, v in enumerate(self.vars) if v.get()}
        self.destroy()


class VoucherTypesDialog(_Modal):
    """Shown when the Excel file is a voucher register: the user says what each voucher type is.
    Firms book differently (some put purchases through Journals, others make their own types),
    so nothing is assumed. Choices are pre-filled from last time and saved on import."""

    LABELS = list(Ledger.TREATMENTS.values())

    def __init__(self, master, scan, filename):
        super().__init__(master, "Voucher types in this file", "860x520")
        self.scan, self.ok = scan, False
        ctk.CTkLabel(self, text="What is each voucher type?", font=T.font(16, "bold"),
                     text_color=T.TEXT).pack(anchor="w", padx=18, pady=(16, 0))
        ctk.CTkLabel(self, text=f"{filename}  ·  Bill = owed to the party.  Debit note = knocks off the bill with "
                     "the same number.  Cash = paid on the spot, never on a supplier (flagged if it is).",
                     font=T.font(12), text_color=T.MUTED, wraplength=820, justify="left").pack(anchor="w", padx=18, pady=(2, 10))
        grid = ctk.CTkScrollableFrame(self, fg_color=T.NAVY_CARD, corner_radius=12)
        grid.pack(fill="both", expand=True, padx=18)
        for c, (h, w) in enumerate((("Voucher type", 230), ("Vouchers", 80), ("Amount", 150),
                                    ("Treat as", 150), ("Parties", 170))):
            ctk.CTkLabel(grid, text=h, font=T.font(11, "bold"), text_color=T.MUTED, width=w,
                         anchor="e" if c in (1, 2) else "w").grid(row=0, column=c, padx=6, pady=(6, 4), sticky="w")
        self.pbtn = {}
        for i, e in enumerate(scan, start=1):
            ctk.CTkLabel(grid, text=e["type"], font=T.font(12), text_color=T.TEXT, width=230, anchor="w").grid(row=i, column=0, padx=6, sticky="w")
            ctk.CTkLabel(grid, text=f"{e['count']:,}", font=T.font(12), width=80, anchor="e").grid(row=i, column=1, padx=6)
            ctk.CTkLabel(grid, text=T.money(e["amount"]), font=T.font(12), width=150, anchor="e").grid(row=i, column=2, padx=6)
            var = ctk.StringVar(value=Ledger.TREATMENTS[e["treatment"]])
            ctk.CTkOptionMenu(grid, values=self.LABELS, variable=var, width=150, height=30, font=T.font(12),
                              fg_color=T.NAVY_CARD_2, button_color=T.EDGE, dropdown_fg_color=T.NAVY_CARD,
                              command=lambda v, e=e: self._treat(e, v)).grid(row=i, column=3, padx=6, pady=4)
            b = button(grid, "", lambda e=e: self._parties(e), primary=False, width=170)
            b.grid(row=i, column=4, padx=6, pady=4)
            self.pbtn[e["type"]] = b
            self._label(e)
        foot = ctk.CTkFrame(self, fg_color="transparent"); foot.pack(fill="x", padx=18, pady=14)
        ctk.CTkLabel(foot, text="Your choices are remembered for the next file.", font=T.font(11),
                     text_color=T.MUTED).pack(side="left")
        button(foot, "Import", self._go, width=120).pack(side="right")
        button(foot, "Cancel", self.destroy, primary=False, width=100).pack(side="right", padx=8)

    def _treat(self, e, label):
        e["treatment"] = next(k for k, v in Ledger.TREATMENTS.items() if v == label)
        self._label(e)

    def _label(self, e):
        n = len(e["parties"]); keep = n - len(e["excluded"])
        on = e["treatment"] in ("bill", "debit_note")
        self.pbtn[e["type"]].configure(text=(f"All {n} parties" if keep == n else f"{keep} of {n} parties") if on else "n/a",
                                       state="normal" if on else "disabled")

    def _parties(self, e):
        d = PartiesDialog(self, e)
        self.wait_window(d)
        self.grab_set()
        self._label(e)

    def _go(self):
        self.ok = True
        self.destroy()


class MatchColumnsDialog(_Modal):
    """A file from another system whose headers the app doesn't know: say which column is which.
    The answer is added to the column map, so the next file laid out the same way goes straight in."""
    LABELS = {
        "invoices": [("creditor", "Supplier / creditor name"), ("invoice_no", "Invoice number"),
                     ("date", "Invoice date"), ("amount", "Amount still unpaid")],
        "balances": [("creditor", "Supplier / creditor name"), ("amount", "Opening balance")],
        "payments": [("creditor", "Supplier / creditor name"), ("date", "Payment date"),
                     ("amount", "Amount paid"), ("reference", "Reference (optional)")],
    }
    NONE = "(not in this file)"

    def __init__(self, master, kind, fields, path):
        super().__init__(master, "Match the columns", "760x440")
        self.kind, self.fields, self.ok = kind, fields, False
        self.headers, self.auto, self.sample = guess_header(path, fields)
        ctk.CTkLabel(self, text="Which column is which?", font=T.font(16, "bold"),
                     text_color=T.TEXT).pack(anchor="w", padx=18, pady=(16, 0))
        ctk.CTkLabel(self, text=f"{os.path.basename(path)}  \u00b7  the app didn't recognise these headers. "
                     "Pick them once; files laid out the same way import straight in next time.",
                     font=T.font(12), text_color=T.MUTED, wraplength=720, justify="left").pack(anchor="w", padx=18, pady=(2, 12))
        grid = ctk.CTkFrame(self, fg_color=T.NAVY_CARD, corner_radius=12); grid.pack(fill="x", padx=18)
        for c, h in enumerate(("In the app", "Column in your file", "First value")):
            ctk.CTkLabel(grid, text=h, font=T.font(11, "bold"), text_color=T.MUTED).grid(
                row=0, column=c, padx=12, pady=(10, 4), sticky="w")
        self.vars = {}
        for i, (f, label) in enumerate(self.LABELS[kind], start=1):
            req = fields[f].get("required", True)
            var = ctk.StringVar(value=self.auto.get(f) or self.NONE)
            ex = ctk.CTkLabel(grid, text="", font=T.font(12), text_color=T.MUTED, width=200, anchor="w")
            ctk.CTkLabel(grid, text=label + ("" if req else ""), font=T.font(13), text_color=T.TEXT,
                         anchor="w", width=220).grid(row=i, column=0, padx=12, pady=6, sticky="w")
            ctk.CTkOptionMenu(grid, variable=var, values=[self.NONE] + self.headers, width=240,
                              font=T.font(12), fg_color=T.NAVY_SIDE, button_color=T.EDGE).grid(row=i, column=1, padx=12, pady=6, sticky="w")
            ex.grid(row=i, column=2, padx=12, pady=6, sticky="w")
            var.trace_add("write", lambda *_, ex=ex, var=var: self._ex(ex, var.get()))
            self._ex(ex, var.get())
            self.vars[f] = var
        self.err = ctk.CTkLabel(self, text="", font=T.font(12), text_color=T.BAD)
        self.err.pack(anchor="w", padx=18, pady=(10, 0))
        foot = ctk.CTkFrame(self, fg_color="transparent"); foot.pack(fill="x", side="bottom", padx=18, pady=14)
        ctk.CTkLabel(foot, text="Remembered in Edit column names.", font=T.font(11),
                     text_color=T.MUTED).pack(side="left")
        button(foot, "Import", self._go, width=120).pack(side="right")
        button(foot, "Cancel", self.destroy, primary=False, width=100).pack(side="right", padx=8)

    def _ex(self, label, header):
        v = self.sample.get(header, "")
        if hasattr(v, "strftime"):
            v = v.strftime("%d-%b-%Y")
        label.configure(text=str(v)[:28])

    def _go(self):
        chosen = {f: (v.get() if v.get() != self.NONE else None) for f, v in self.vars.items()}
        missing = [lab for f, lab in self.LABELS[self.kind] if self.fields[f].get("required", True) and not chosen[f]]
        picked = [h for h in chosen.values() if h]
        if missing:
            self.err.configure(text="Still needed: " + ", ".join(missing)); return
        if len(picked) != len(set(picked)):
            self.err.configure(text="Each column can only be used once."); return
        self.chosen = chosen
        self.ok = True
        self.destroy()


class GroupsDialog(_Modal):
    """Group Summary import as a tick tree: a big tick per group (nested groups too), small ticks per
    ledger. Unticking a group unticks everything under it; a partly ticked group shows a half tick.
    Choices are written back into scan (on / excluded) and remembered by the store."""
    ON, OFF, HALF = "\u2611", "\u2610", "\u25a3"

    def __init__(self, master, scan, filename, cutoff):
        super().__init__(master, "Groups in this file", "920x640")
        self.scan, self.ok = scan, False
        self.groups = scan["groups"]
        ctk.CTkLabel(self, text=f"Which parts of {scan['root'].title() or 'the group'} are creditors?",
                     font=T.font(16, "bold"), text_color=T.TEXT).pack(anchor="w", padx=18, pady=(16, 0))
        asat = scan["as_at"]
        same = asat == cutoff
        note = (f"{filename}  \u00b7  {scan['label']} as at {asat:%d-%b-%Y}" if asat else f"{filename}  \u00b7  {scan['label']}")
        self.cutoff = cutoff
        if asat and not same:
            note += f"  \u00b7  your cut-off is {cutoff:%d-%b-%Y}"
        row = ctk.CTkFrame(self, fg_color="transparent"); row.pack(fill="x", padx=18, pady=(2, 0))
        self.note = ctk.CTkLabel(row, text=note, font=T.font(12), text_color=T.MUTED if same or not asat else T.WARN,
                                 wraplength=640, justify="left")
        self.note.pack(side="left")
        if asat and not same:
            self.use_btn = button(row, f"Use {asat:%d-%b-%Y} as cut-off", lambda: self._use_date(asat, filename, scan),
                                  primary=False, width=200,
                                  tip="These balances are at this date, so they are the opening position on it.")
            self.use_btn.pack(side="right")
        m = scan.get("masters")
        if m:
            extra = ""
            if any(g["type"] == "Not in the List of Accounts" for g in scan["groups"]):
                extra = "  \u00b7  some ledgers aren't in it: load a fresh XML if they were added in Tally since"
            ctk.CTkLabel(self, text=f"Groups from Tally's List of Accounts ({m['file']}, loaded {m['loaded_at']}){extra}",
                         font=T.font(11), text_color=T.WARN if extra else T.MUTED, wraplength=880,
                         justify="left").pack(anchor="w", padx=18, pady=(0, 8))
        else:
            ctk.CTkFrame(self, height=6, fg_color="transparent").pack()

        bar = ctk.CTkFrame(self, fg_color="transparent"); bar.pack(fill="x", padx=18, pady=(0, 8))
        self.q = ctk.CTkEntry(bar, width=320, placeholder_text="Find a ledger or group", font=T.font(12))
        self.q.pack(side="left")   # no textvariable: CTk hides the placeholder when one is set
        self.q.bind("<KeyRelease>", lambda e: self._find())
        self.found = ctk.CTkLabel(bar, text="", font=T.font(11), text_color=T.MUTED)
        self.found.pack(side="left", padx=10)
        button(bar, "Untick all", lambda: self._set_all(False), primary=False, width=110).pack(side="right")
        button(bar, "Tick all", lambda: self._set_all(True), primary=False, width=100).pack(side="right", padx=8)

        from tkinter import ttk
        from core.widgets import ui_scale
        k = ui_scale(self)
        box = ctk.CTkFrame(self, fg_color=T.NAVY_CARD, corner_radius=12); box.pack(fill="both", expand=True, padx=18)
        self.tree = ttk.Treeview(box, columns=("n", "amt"), style="Navy.Treeview", selectmode="browse")
        self.tree.heading("#0", text="Group / ledger   (click a row to tick or untick)", anchor="w")
        self.tree.heading("n", text="Ticked", anchor="e"); self.tree.heading("amt", text="Net balance", anchor="e")
        self.tree.column("#0", width=int(520 * k), stretch=True)
        self.tree.column("n", width=int(110 * k), anchor="e", stretch=False)
        self.tree.column("amt", width=int(190 * k), anchor="e", stretch=False)
        self.tree.tag_configure("grp", font=tkfont(self, 14, "bold"))
        self.tree.tag_configure("bare", foreground=T.WARN)
        self.tree.tag_configure("off", foreground=T.MUTED)
        sb = ctk.CTkScrollbar(box, command=self.tree.yview, button_color=T.EDGE, button_hover_color=T.ACCENT)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y", padx=(0, 4), pady=6)
        self.tree.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)

        # leaves: ledgers and bare groups; each has a tick
        self.tick, self.leaf_of, self.gid = {}, {}, {}
        live = []
        for i, g in enumerate(self.groups):
            live.append(g["on"] and (g["parent"] is None or live[g["parent"]]))
            parent = "" if g["parent"] is None else self.gid[g["parent"]]
            # top level starts closed so the groups show first; nested groups open when ticked
            iid = self.tree.insert(parent, "end", text="",
                                   open=live[i] and g["parent"] is not None or len(self.groups) == 1)
            self.gid[i] = iid
            if g["bare"]:
                self.tick[iid] = live[i]
            for n, (_, amt) in sorted(g["parties"].items(), key=lambda kv: kv[0].lower()):
                lid = self.tree.insert(iid, "end", text="", values=("", self._amt(amt)))
                self.tick[lid] = live[i] and n not in g["excluded"]
                self.leaf_of[lid] = (i, n, amt)
        self.tree.bind("<ButtonRelease-1>", self._click)
        self.tree.bind("<space>", lambda e: self._toggle(self.tree.focus()))
        self._paint()

        if any(g["bare"] for g in self.groups):
            ctk.CTkLabel(self, text="Amber groups came as one total without their ledgers, so they can't go in as "
                         "creditors. Export them ledger-wise (Alt+F5) or with all levels expanded to get the names.",
                         font=T.font(11), text_color=T.WARN, wraplength=880, justify="left").pack(anchor="w", padx=18, pady=(8, 0))
        foot = ctk.CTkFrame(self, fg_color="transparent"); foot.pack(fill="x", padx=18, pady=14)
        self.total = ctk.CTkLabel(foot, text="", font=T.font(12, "bold"), text_color=T.TEXT)
        self.total.pack(side="left")
        button(foot, "Import", self._go, width=120).pack(side="right")
        button(foot, "Cancel", self.destroy, primary=False, width=100).pack(side="right", padx=8)
        self._paint()

    def _use_date(self, asat, filename, scan):
        self.cutoff = asat
        self.note.configure(text=f"{filename}  \u00b7  {scan['label']} as at {asat:%d-%b-%Y}", text_color=T.MUTED)
        self.use_btn.destroy()
        ctk.CTkLabel(self.note.master, text=f"\u2713 Cut-off changed to {asat:%d-%b-%Y}", font=T.font(12, "bold"),
                     text_color=T.GOOD).pack(side="right")

    @staticmethod
    def _amt(a):
        return f"{T.money(abs(a))} {'Cr' if a >= 0 else 'Dr'}"

    def _leaves(self, iid):
        """Tickable rows at or under iid."""
        out = [iid] if iid in self.tick else []
        for c in self.tree.get_children(iid):
            out += self._leaves(c)
        return out

    def _click(self, e):
        if self.tree.identify_element(e.x, e.y).endswith("indicator"):
            return  # the open/close arrow
        iid = self.tree.identify_row(e.y)
        if iid:
            self._toggle(iid)

    def _toggle(self, iid):
        leaves = self._leaves(iid)
        if not leaves:
            return
        to = not all(self.tick[x] for x in leaves)   # half or off -> on; on -> off
        for x in leaves:
            self.tick[x] = to
        self._paint()

    def _set_all(self, to):
        for x in self.tick:
            self.tick[x] = to
        self._paint()

    def _paint(self):
        """Redraw ticks, counts and the running total, and write the choices back into scan."""
        party_ticks = sum(1 for x in self.tick if x in self.leaf_of and self.tick[x])
        net = sum(self.leaf_of[x][2] for x in self.tick if x in self.leaf_of and self.tick[x])
        for i, g in enumerate(self.groups):
            iid = self.gid[i]
            leaves = self._leaves(iid)
            on = sum(self.tick[x] for x in leaves)
            mark = self.ON if leaves and on == len(leaves) else self.OFF if not on else self.HALF
            ledgers = [x for x in leaves if x in self.leaf_of]
            n_on = sum(self.tick[x] for x in ledgers)
            count = ("not itemised" if not ledgers else
                     f"{n_on} of {len(ledgers)}" if n_on != len(ledgers) else f"all {len(ledgers)}")
            tags = ("grp",) + (("bare",) if not ledgers else ()) + (("off",) if not on else ())
            self.tree.item(iid, text=f"  {mark}  {g['type']}", values=(count, self._amt(g["amount"])), tags=tags)
            g["on"] = bool(on)
            g["excluded"] = sorted(n for x, (gi, n, _) in self.leaf_of.items() if gi == i and not self.tick[x])
        for x, (_, n, _) in self.leaf_of.items():
            self.tree.item(x, text=f"  {self.ON if self.tick[x] else self.OFF}  {n}",
                           tags=() if self.tick[x] else ("off",))
        if hasattr(self, "total"):
            self.total.configure(text=f"Importing {party_ticks:,} creditors  \u00b7  net {self._amt(net)}")

    def _find(self):
        q = self.q.get().strip().lower()
        if not q:
            self.found.configure(text=""); return
        hits = [x for x, (_, n, _) in self.leaf_of.items() if q in n.lower()]
        hits += [self.gid[i] for i, g in enumerate(self.groups) if q in g["type"].lower()]
        for x in hits:
            p = self.tree.parent(x)
            while p:
                self.tree.item(p, open=True); p = self.tree.parent(p)
        if hits:
            self.tree.selection_set(hits[0]); self.tree.focus(hits[0]); self.tree.see(hits[0])
        self.found.configure(text=f"{len(hits)} found" if hits else "no match")

    def _go(self):
        self._paint()
        self.ok = True
        self.destroy()


# ------------------------------------------------------------------ Allocate
class Allocate(ctk.CTkFrame):
    PCOLS = [("creditor", "Creditor", 220, "w"), ("date", "Date", 100, "w"), ("reference", "Ref", 80, "w"),
             ("amount", "Paid", 120, "e"), ("unallocated", "Unallocated", 120, "e")]
    ICOLS = [("inv_no", "Invoice", 130, "w"), ("date", "Date", 100, "w"), ("age", "Days", 60, "e"),
             ("amount", "Amount", 120, "e"), ("outstanding", "Outstanding", 120, "e"),
             ("suggest", "FIFO suggests", 120, "e"), ("allocated", "From this payment", 130, "e")]

    def __init__(self, master, app):
        super().__init__(master, fg_color="transparent")
        self.app = app
        self.pid = None
        page_header(self, "Allocate payments", "Pick a payment, then apply the oldest-first suggestion "
                    "or allocate to chosen invoices. Partial amounts are fine.")
        bar = ctk.CTkFrame(self, fg_color="transparent"); bar.pack(fill="x", pady=(0, 8))
        self.cb, self.cvar = _creditor_picker(bar, app, lambda v: self.refresh(), include_all=True)
        self.cvar.set(getattr(app, "focus_creditor", None) or "All creditors")
        self.cb.pack(side="left")
        self.show_all = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(bar, text="Show fully allocated too", variable=self.show_all, command=self.refresh,
                        font=T.font(12), border_color=T.EDGE, fg_color=T.ACCENT).pack(side="left", padx=14)
        self.ptable = DataTable(self, self.PCOLS, height=8, on_select=self.pick)
        self.ptable.pack(fill="both", expand=True)

        self.info = ctk.CTkLabel(self, text="Select a payment above.", font=T.font(13, "bold"), text_color=T.TEXT)
        self.info.pack(anchor="w", pady=(10, 0))
        act = ctk.CTkFrame(self, fg_color="transparent"); act.pack(fill="x", pady=(6, 10))
        button(act, "Apply FIFO suggestion", self.apply_fifo, width=190).pack(side="left")
        button(act, "Allocate to selected invoice", self.manual, primary=False, width=230).pack(side="left", padx=8)
        button(act, "Undo this payment's allocations", self.undo, primary=False, width=240).pack(side="right")
        self.itable = DataTable(self, self.ICOLS, height=8)
        self.itable.pack(fill="both", expand=True)
        self.refresh()

    def refresh(self):
        lg = self.app.ledger
        rows = lg.payments(_cid(self.app, self.cvar.get()), unallocated_only=not self.show_all.get())
        for r in rows:
            r["date"] = _d(r["pay_date"])
            r["_tag"] = "warn" if r["unallocated"] else "muted"
            r["amount"], r["unallocated"] = c2m(r["amount"]), c2m(r["unallocated"])
        self.prows = rows
        self.ptable.load(rows)
        keep = [i for i, r in enumerate(rows) if r["id"] == self.pid]
        if keep:
            self.ptable.tree.selection_set(str(keep[0]))
        else:
            self.pid = None
            self.itable.load([])
            self.info.configure(text="Select a payment above." if rows else "No unallocated payments.")

    def pick(self, sel):
        if not sel:
            return
        self.pid = sel[0]["id"]
        self.load_invoices()

    def load_invoices(self):
        lg = self.app.ledger
        p = lg.payment(self.pid)
        sug = dict(lg.fifo_suggestion(self.pid))
        mine = {}
        for a in lg.allocations(payment_id=self.pid):
            mine[a["invoice_id"]] = mine.get(a["invoice_id"], 0) + a["amount"]
        today = date.today()
        rows = []
        for i in lg.invoices(p["creditor_id"]):
            if i["outstanding"] == 0 and i["id"] not in mine:
                continue
            rows.append({"id": i["id"], "inv_no": i["inv_no"], "date": _d(i["inv_date"]),
                         "age": (today - date.fromisoformat(i["inv_date"])).days,
                         "amount": c2m(i["amount"]), "outstanding": c2m(i["outstanding"]),
                         "suggest": c2m(sug[i["id"]]) if i["id"] in sug else None,
                         "allocated": c2m(mine[i["id"]]) if i["id"] in mine else None,
                         "_tag": "good" if i["id"] in sug else None})
        self.irows = rows
        self.itable.load(rows)
        left = p["unallocated"]
        extra = "" if rows else "   ·  this creditor has no open invoices (a true advance)"
        self.info.configure(text=f"{p['creditor']}  ·  {_d(p['pay_date'])}  ·  unallocated {T.money(c2m(left))}{extra}",
                            text_color=T.WARN if left else T.GOOD)

    def _after(self, msg, kind="good"):
        toast(self.app, msg, kind)
        pid = self.pid
        self.refresh()
        self.pid = pid
        if any(r["id"] == pid for r in self.prows):
            self.load_invoices()
        else:
            self.pid = None
            self.itable.load([])

    def apply_fifo(self):
        if not self.pid:
            return toast(self.app, "Select a payment first.", "warn")
        plan = self.app.ledger.fifo_suggestion(self.pid)
        if not plan:
            return toast(self.app, "No open invoices to allocate to.", "warn")
        n = self.app.ledger.allocate(self.pid, plan)
        self._after(f"Allocated {T.money(c2m(n))} across {len(plan)} invoice(s).")

    def manual(self):
        sel = self.itable.selected()
        if not self.pid or not sel:
            return toast(self.app, "Select a payment, then an invoice in the lower table.", "warn")
        inv = sel[0]
        p = self.app.ledger.payment(self.pid)
        default = min(c2m(p["unallocated"]), inv["outstanding"])
        d = ctk.CTkInputDialog(title="Allocate", text=f"Amount to allocate to {inv['inv_no']}\n"
                               f"(outstanding {T.money(inv['outstanding'])}, payment has {T.money(c2m(p['unallocated']))} left)\n"
                               f"Leave blank for {T.money(default)}")
        val = d.get_input()
        if val is None:
            return
        try:
            amt = float(val.replace(",", "")) if val.strip() else default
            if amt <= 0:
                return toast(self.app, "Enter an amount above zero.", "bad")
            self.app.ledger.allocate(self.pid, [(inv["id"], m2c(amt))])
            self._after(f"Allocated {T.money(amt)} to {inv['inv_no']}.")
        except ValueError as e:
            toast(self.app, str(e) if str(e) and "could not convert" not in str(e) else "Enter a number.", "bad")

    def undo(self):
        if not self.pid:
            return toast(self.app, "Select a payment first.", "warn")
        n = self.app.ledger.unallocate(self.pid)
        self._after(f"Removed {n} allocation line(s); the payment is back in Unallocated.", "warn")


# ------------------------------------------------------------------ Statement
class Statement(ctk.CTkFrame):
    COLS = [("date", "Date", 100, "w"), ("type", "Type", 120, "w"), ("ref", "Ref", 120, "w"),
            ("credit", "Invoice (Cr)", 130, "e"), ("debit", "Payment (Dr)", 130, "e"),
            ("balance", "Balance", 130, "e"), ("note", "Status / allocated to", 330, "w")]

    def __init__(self, master, app):
        super().__init__(master, fg_color="transparent")
        self.app = app
        page_header(self, "Creditor statement", "Invoices and payments in date order. Balance = what we owe.")
        bar = ctk.CTkFrame(self, fg_color="transparent"); bar.pack(fill="x", pady=(0, 8))
        self.cb, self.cvar = _creditor_picker(bar, app, lambda v: self.refresh())
        self.cb.pack(side="left")
        button(bar, "Export to Excel", self.export, primary=False, width=140).pack(side="right")
        k = ctk.CTkFrame(self, fg_color="transparent"); k.pack(fill="x", pady=(0, 10))
        self.k = [Kpi(k, "Invoices due"), Kpi(k, "Unallocated payments", colour=T.WARN), Kpi(k, "Balance owed")]
        for i, w in enumerate(self.k):
            w.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0)); k.grid_columnconfigure(i, weight=1)
        self.table = DataTable(self, self.COLS, height=16)
        self.table.pack(fill="both", expand=True)
        self.refresh()

    def refresh(self):
        self.app.focus_creditor = self.cvar.get()
        cid = _cid(self.app, self.cvar.get())
        if not cid:
            self.table.load([]); return
        lines = self.app.ledger.statement(cid)
        for ln in lines:
            ln["date"] = _d(ln["date"])
            for f in ("credit", "debit", "balance"):
                ln[f] = c2m(ln[f]) if (ln[f] or f == "balance") else None
        self.lines = lines
        self.table.load(lines)
        s = next(x for x in self.app.ledger.summary() if x["id"] == cid)
        self.k[0].set(T.money(c2m(s["invoices_due"])))
        self.k[1].set(T.money(c2m(s["unallocated"])))
        self.k[2].set(T.money(c2m(s["balance"])))

    def export(self):
        name = self.cvar.get()
        df = pd.DataFrame([{c[1]: ln[c[0]] for c in self.COLS} for ln in self.table.rows()])
        safe = "".join(ch for ch in name if ch.isalnum() or ch in " -_").strip()
        _export(self.app, f"Statement_{safe}_{date.today():%Y-%m-%d}.xlsx", {"Statement": df},
                f"Statement: {name} (as at {date.today():%d-%b-%Y})")


# ------------------------------------------------------------------ Ageing
class Ageing(ctk.CTkFrame):
    def __init__(self, master, app):
        super().__init__(master, fg_color="transparent")
        self.app = app
        page_header(self, "Age analysis", "Outstanding invoices by age, less payments not yet allocated. "
                    "Change the date to see any past month-end.")
        bar = ctk.CTkFrame(self, fg_color="transparent"); bar.pack(fill="x", pady=(0, 8))
        ctk.CTkLabel(bar, text="As at", font=T.font(12, "bold")).pack(side="left", padx=(0, 8))
        self.asat = ctk.CTkEntry(bar, width=130, height=34, fg_color=T.NAVY_CARD, border_color=T.EDGE)
        self.asat.insert(0, date.today().strftime("%d-%m-%Y"))
        self.asat.pack(side="left")
        button(bar, "Refresh", self.refresh, width=100).pack(side="left", padx=8)
        button(bar, "Export to Excel", self.export, primary=False, width=140).pack(side="right")
        self.cols = ([("creditor", "Creditor", 200, "w")] + [(b[2], b[2], 112, "e") for b in AGE_BUCKETS] +
                     [("invoices", "Invoices", 120, "e"), ("unallocated", "Unallocated", 120, "e"),
                      ("net", "Net owed", 120, "e")])
        self.table = DataTable(self, self.cols, height=18)
        self.table.pack(fill="both", expand=True)
        self.refresh()

    def refresh(self):
        d = parse_date(self.asat.get())
        if not d:
            return toast(self.app, "Date not readable. Use 30-11-2026.", "bad")
        rows = self.app.ledger.ageing(d)
        keys = [c[0] for c in self.cols[1:]]
        for r in rows:
            for k in keys:
                r[k] = c2m(r[k]) if r[k] or k == "net" else None  # blank, not 0.00: easier to scan
            r["_tag"] = "warn" if r["net"] < 0 else None
        total = {"creditor": "TOTAL", "_tag": "bold", **{k: float(round(sum(r[k] or 0 for r in rows), 2)) for k in keys}}
        self.rows = rows
        self.table.load(rows, footer=[total] if rows else [])   # total stays at the bottom whatever the sort
        self.d = d

    def export(self):
        df = pd.DataFrame([{c[1]: r[c[0]] for c in self.cols} for r in self.table.rows()])
        _export(self.app, f"Creditors_ageing_{self.d:%Y-%m-%d}.xlsx", {"Ageing": df},
                f"Creditors age analysis as at {self.d:%d-%b-%Y}")
