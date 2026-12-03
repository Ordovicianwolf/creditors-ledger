"""Creditors side-ledger: all the accounting rules live here, UI-free so they can be tested.

Money is stored as integer cents so allocations always add up exactly.
Balance sign: positive = we owe the creditor. Payments not yet tied to an invoice sit in
the Unallocated bucket (this is what Tally silently turns into 'advances').
"""
import json
import os
from dataclasses import dataclass, field
from datetime import date, datetime

from core import db as cdb
from core.excel_io import parse_amount, parse_date, parse_side, read_mapped

MIGRATIONS = [
    """
    CREATE TABLE settings(key TEXT PRIMARY KEY, value TEXT);
    CREATE TABLE creditors(
        id INTEGER PRIMARY KEY, name TEXT NOT NULL, key TEXT NOT NULL UNIQUE);
    CREATE TABLE imports(
        id INTEGER PRIMARY KEY, kind TEXT NOT NULL, filename TEXT, at TEXT NOT NULL,
        added INTEGER, skipped INTEGER);
    CREATE TABLE invoices(
        id INTEGER PRIMARY KEY,
        creditor_id INTEGER NOT NULL REFERENCES creditors(id),
        inv_no TEXT NOT NULL, inv_date TEXT NOT NULL, amount INTEGER NOT NULL CHECK(amount > 0),
        kind TEXT NOT NULL DEFAULT 'opening', import_id INTEGER REFERENCES imports(id),
        UNIQUE(creditor_id, inv_no));
    CREATE TABLE payments(
        id INTEGER PRIMARY KEY,
        creditor_id INTEGER NOT NULL REFERENCES creditors(id),
        pay_date TEXT NOT NULL, amount INTEGER NOT NULL CHECK(amount > 0), reference TEXT NOT NULL DEFAULT '',
        import_id INTEGER REFERENCES imports(id),
        UNIQUE(creditor_id, pay_date, amount, reference));
    CREATE TABLE allocations(
        id INTEGER PRIMARY KEY,
        payment_id INTEGER NOT NULL REFERENCES payments(id) ON DELETE CASCADE,
        invoice_id INTEGER NOT NULL REFERENCES invoices(id) ON DELETE CASCADE,
        amount INTEGER NOT NULL CHECK(amount > 0), at TEXT NOT NULL);
    CREATE INDEX ix_alloc_pay ON allocations(payment_id);
    CREATE INDEX ix_alloc_inv ON allocations(invoice_id);
    """,
    """
    ALTER TABLE imports ADD COLUMN undone_at TEXT;
    """,
    # Invoice numbers are no longer unique per supplier: a supplier may reuse a number in a later
    # year. Repeats are checked in import_invoices (same number + amount = asked, not skipped).
    """
    PRAGMA foreign_keys = OFF;
    BEGIN;
    CREATE TABLE invoices_new(
        id INTEGER PRIMARY KEY,
        creditor_id INTEGER NOT NULL REFERENCES creditors(id),
        inv_no TEXT NOT NULL, inv_date TEXT NOT NULL, amount INTEGER NOT NULL CHECK(amount > 0),
        kind TEXT NOT NULL DEFAULT 'opening', import_id INTEGER REFERENCES imports(id));
    INSERT INTO invoices_new SELECT id, creditor_id, inv_no, inv_date, amount, kind, import_id FROM invoices;
    DROP TABLE invoices;
    ALTER TABLE invoices_new RENAME TO invoices;
    CREATE INDEX ix_inv_no ON invoices(creditor_id, inv_no);
    COMMIT;
    PRAGMA foreign_keys = ON;
    """,
]

AGE_BUCKETS = [(0, 30, "0-30"), (31, 60, "31-60"), (61, 90, "61-90"),
               (91, 180, "91-180"), (181, 365, "181-365"), (366, 10**6, "Over 1 yr")]


def c2m(cents):  # cents -> money float
    return round((cents or 0) / 100, 2)


def m2c(money):
    return int(round(float(money) * 100))


def _key(name):
    return " ".join(str(name).lower().split())


@dataclass
class ImportResult:
    added: int = 0
    reduced: int = 0  # bills cut down by a debit note
    credits: int = 0  # debit notes with no bill to match, kept as unallocated credits
    advances: int = 0  # Dr opening balances (advances paid), kept in Unallocated
    skipped: list = field(default_factory=list)  # (excel_row, reason)
    repeats: list = field(default_factory=list)  # same supplier + invoice no. + amount, other date: user decides
    import_id: int = None

    def summary(self, what):
        s = f"{self.added} {what} imported"
        if self.reduced:
            s += f", {self.reduced} debit notes knocked off their bills"
        if self.advances:
            s += f" ({self.advances} of them Dr advances, put in Unallocated)"
        if self.credits:
            s += f", {self.credits} debit notes kept as unallocated credits"
        if self.skipped:
            s += f", {len(self.skipped)} rows skipped"
        if self.repeats:
            s += f", {len(self.repeats)} repeated invoice numbers to check"
        return s


class Ledger:
    def __init__(self, db_path, column_map):
        self.con = cdb.connect(db_path)
        cdb.migrate(self.con, MIGRATIONS)
        self.map = column_map

    # ---------- settings ----------
    def get(self, key, default=None):
        r = self.con.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return r[0] if r else default

    def set(self, key, value):
        with self.con:
            self.con.execute("INSERT OR REPLACE INTO settings VALUES(?,?)", (key, str(value)))

    @property
    def cutoff(self):
        v = self.get("cutoff")
        return date.fromisoformat(v) if v else None

    # ---------- creditors ----------
    def creditor_id(self, name, create=True):
        k = _key(name)
        r = self.con.execute("SELECT id FROM creditors WHERE key=?", (k,)).fetchone()
        if r:
            return r[0]
        if not create:
            return None
        return self.con.execute("INSERT INTO creditors(name,key) VALUES(?,?)",
                                (" ".join(str(name).split()), k)).lastrowid

    def creditors(self):
        return [dict(r) for r in self.con.execute("SELECT id, name FROM creditors ORDER BY name")]

    # ---------- imports ----------
    def _new_import(self, kind, path):
        return self.con.execute("INSERT INTO imports(kind, filename, at) VALUES(?,?,?)",
                                (kind, str(path), datetime.now().isoformat(timespec="seconds"))).lastrowid

    # ---------- voucher registers ----------
    TREATMENTS = {"bill": "Bill", "debit_note": "Debit note", "cash": "Cash (skip)", "skip": "Skip"}

    @staticmethod
    def _vch_guess(vtype):
        """First guess at what a Tally voucher type means; the user confirms it on import."""
        t = str(vtype).lower()
        if "debit note" in t:
            return "debit_note"
        if "cash" in t or "payment" in t or "receipt" in t or "contra" in t:
            return "cash"
        if "purchase" in t or "tax invoice" in t or "journal" in t or t in ("bill", "bills"):
            return "bill"
        return "skip"

    @staticmethod
    def _ref(v):
        if v is None or str(v).strip() in ("", "nan"):
            return None
        v = str(v).strip()
        return v[:-2] if v.endswith(".0") else v

    @staticmethod
    def _blank(v):
        return v is None or str(v).strip() == "" or str(v).lower() in ("nan", "grand total", "total")

    def scan_register(self, path):
        """Voucher types in a register file with counts, totals and parties, plus the suggested
        treatment (last choice for this type if there is one, else a guess). [] for a file
        without a voucher-type column, e.g. Bills Payable."""
        df = read_mapped(path, self.map["invoices"])
        if df["vch_type"].isna().all():
            return []
        saved = json.loads(self.get("voucher_choices", "{}"))
        words = self.map.get("voucher_rules", {}).get("journal_skip_words", [])
        out = {}
        for r in df.to_dict("records"):
            if self._blank(r["creditor"]) or self._blank(r["vch_type"]):
                continue
            t, name = str(r["vch_type"]).strip(), " ".join(str(r["creditor"]).split())
            amt = parse_amount(r["amount"]) or parse_amount(r["credit"]) or 0
            o = out.setdefault(t, {"type": t, "count": 0, "amount": 0.0, "parties": {}})
            o["count"] += 1; o["amount"] += amt
            pc = o["parties"].setdefault(name, [0, 0.0]); pc[0] += 1; pc[1] += amt
        for t, o in out.items():
            prev = saved.get(t)
            o["treatment"] = prev["treatment"] if prev else self._vch_guess(t)
            if prev:
                o["excluded"] = sorted(p for p in o["parties"] if _key(p) in set(prev.get("excluded", [])))
            elif "journal" in t.lower():  # journals often hit imprest/cash/bank: leave those out by default
                o["excluded"] = sorted(p for p in o["parties"] if any(w in p.lower() for w in words))
            else:
                o["excluded"] = []
        return sorted(out.values(), key=lambda o: -o["count"])

    def save_voucher_choices(self, scan):
        saved = json.loads(self.get("voucher_choices", "{}"))
        for o in scan:
            saved[o["type"]] = {"treatment": o["treatment"], "excluded": sorted(_key(p) for p in o["excluded"])}
        self.set("voucher_choices", json.dumps(saved))

    def import_invoices(self, path, cutoff: date, scan=None) -> ImportResult:
        """Invoices dated on/before the cut-off become opening balances, later ones are bills.
        Bills Payable: every row is a bill. Voucher register: `scan` (from scan_register, edited
        by the user) says per voucher type whether it is a bill, a debit note, cash or skipped,
        and which parties to leave out. Debit notes go in as credits "DN <no>" and are knocked
        off the bill with the same number."""
        df = read_mapped(path, self.map["invoices"])
        if scan is None:
            scan = self.scan_register(path)
        rule = {o["type"]: (o["treatment"], {_key(p) for p in o["excluded"]}) for o in scan}
        if scan:
            self.save_voucher_choices(scan)
        cash_words = self.map.get("voucher_rules", {}).get("cash_ledger_words", [])
        res = ImportResult()
        notes = []  # debit notes, applied after all bills in the file are in
        with self.con:
            self.set("cutoff", cutoff.isoformat())
            imp = self._new_import("invoices", path)
            for r in df.to_dict("records"):
                row = r["excel_row"]
                name = r["creditor"]
                if self._blank(name):
                    continue  # blank / Tally total lines: not worth reporting
                treat = "bill"
                if rule and not self._blank(r["vch_type"]):
                    vt = str(r["vch_type"]).strip()
                    treat, excluded = rule.get(vt, ("skip", set()))
                    if treat == "cash":
                        if any(w in str(name).lower() for w in cash_words):
                            res.skipped.append((row, f"{vt}: cash purchase, not on a supplier"))
                        else:
                            res.skipped.append((row, f"CHECK: {vt} posted to {name}, not to cash/bank"))
                        continue
                    if treat == "skip":
                        res.skipped.append((row, f"{vt}: skipped as you chose")); continue
                    if _key(name) in excluded:
                        res.skipped.append((row, f"{vt} to {name}: party left out as you chose")); continue
                d, no = parse_date(r["date"]), self._ref(r["invoice_no"])
                amt = parse_amount(r["credit"] if treat == "debit_note" else r["amount"])
                if treat == "debit_note" and not amt:
                    amt = parse_amount(r["amount"])
                if d is None:
                    why = "date hidden by Educational Tally" if str(r["date"]).strip().lower() == "educational" \
                        else "date not readable"
                    res.skipped.append((row, why)); continue
                if not amt:
                    res.skipped.append((row, "amount missing or zero")); continue
                if no is None:
                    res.skipped.append((row, "invoice number missing")); continue
                if treat == "debit_note":
                    notes.append((row, name, no, amt, d)); continue
                cid = self.creditor_id(name)
                kind = "opening" if d <= cutoff else "bill"
                if kind == "opening" and self.con.execute(
                        "SELECT 1 FROM invoices WHERE creditor_id=? AND inv_no LIKE 'OB %'", (cid,)).fetchone():
                    res.skipped.append((row, f"{name} already has a lump opening balance")); continue
                same = self.con.execute("SELECT inv_date FROM invoices WHERE creditor_id=? AND inv_no=? AND amount=?",
                                        (cid, no, m2c(amt))).fetchall()
                if any(x["inv_date"] == d.isoformat() for x in same):   # this very bill again (re-import)
                    res.skipped.append((row, f"invoice {no} already loaded for {name}")); continue
                if same:   # same number and amount on another date: a double-post or a real repeat? ask
                    res.repeats.append({"row": row, "creditor": name, "cid": cid, "inv_no": no, "date": d,
                                        "amount": amt, "kind": kind, "loaded": date.fromisoformat(same[0]["inv_date"])})
                    continue
                self.con.execute("INSERT INTO invoices(creditor_id,inv_no,inv_date,amount,kind,import_id)"
                                 " VALUES(?,?,?,?,?,?)", (cid, no, d.isoformat(), m2c(amt), kind, imp))
                res.added += 1
            # Credits, so a re-import can't count a debit note twice; knocked off the same-numbered bill.
            now = datetime.now().isoformat(timespec="seconds")
            for row, name, no, amt, d in notes:
                cid, cents = self.creditor_id(name), m2c(amt)
                try:
                    pid = self.con.execute("INSERT INTO payments(creditor_id,pay_date,amount,reference,import_id)"
                                           " VALUES(?,?,?,?,?)", (cid, d.isoformat(), cents, f"DN {no}", imp)).lastrowid
                except Exception:
                    res.skipped.append((row, f"debit note {no} already loaded for {name}")); continue
                inv = self.con.execute(f"SELECT * FROM ({self._INV}) WHERE creditor_id=? AND inv_no=? "
                                       "ORDER BY outstanding>=? DESC, inv_date", (cid, no, cents)).fetchone()
                if inv and cents <= inv["outstanding"]:
                    self.con.execute("INSERT INTO allocations(payment_id,invoice_id,amount,at) VALUES(?,?,?,?)",
                                     (pid, inv["id"], cents, now))
                    res.reduced += 1
                else:
                    res.credits += 1
            self.con.execute("UPDATE imports SET added=?, skipped=? WHERE id=?", (res.added, len(res.skipped), imp))
        res.import_id = imp
        return res

    def settle_repeats(self, res, accepted):
        """After the user looked at res.repeats: load the ones in `accepted` (indexes) as part of the
        same import (so Undo removes them too); log the rest as skipped by choice."""
        with self.con:
            for i, r in enumerate(res.repeats):
                if i in accepted:
                    self.con.execute("INSERT INTO invoices(creditor_id,inv_no,inv_date,amount,kind,import_id)"
                                     " VALUES(?,?,?,?,?,?)", (r["cid"], r["inv_no"], r["date"].isoformat(),
                                                              m2c(r["amount"]), r["kind"], res.import_id))
                    res.added += 1
                else:
                    res.skipped.append((r["row"], f"invoice {r['inv_no']} for {r['creditor']}: same number and amount "
                                                  f"as the one dated {r['loaded']:%d-%b-%Y}, left out as you chose"))
            res.repeats = []
            self.con.execute("UPDATE imports SET added=?, skipped=? WHERE id=?",
                             (res.added, len(res.skipped), res.import_id))
        return res

    GROUP_SKIP_WORDS = ("patient", "salary", "salaries", "wage", "staff", "deposit")

    def scan_balances(self, path):
        """Tally Group Summary (Detailed): the group tree, flattened in display order. Each entry
        knows its parent; ledgers are ticked from last time (or on, unless the group name looks
        like patients/salaries/deposits). None for a plain two-column list, which imports as-is."""
        from .tally_groups import read_group_summary, regroup
        gs = read_group_summary(path)
        if gs is None:
            return None
        masters = self.tally_masters()
        if masters:   # sort the parties into Tally's real groups
            regroup(gs, masters)
        saved = json.loads(self.get("group_choices", "{}"))
        entries = []

        def walk(g, parent, path_):
            key = _key(path_)
            prev = saved.get(key)
            up = entries[parent]["on"] if parent is not None else True
            if prev is not None:
                on = prev["on"]
            else:
                on = up and not any(w in g.name.lower() for w in self.GROUP_SKIP_WORDS)
            me = len(entries)
            entries.append({
                "key": key, "type": g.name, "path": path_, "parent": parent,
                "depth": 0 if parent is None else entries[parent]["depth"] + 1,
                "count": len(g.parties), "amount": g.total, "bare": g.bare,
                "parties": {n: (1, a) for n, a in g.parties.items()},
                "on": on,
                "excluded": sorted(n for n in g.parties if prev and _key(n) in set(prev.get("excluded", [])))})
            for c in g.children:
                walk(c, me, f"{path_} > {c.name}")

        for g in gs.groups:
            walk(g, None, g.name)
        return {"label": gs.label, "as_at": gs.as_at, "root": gs.root, "groups": entries,
                "masters": {k: masters[k] for k in ("company", "loaded_at", "file")} if masters else None}

    # ---------- Tally masters (List of Accounts as XML) ----------
    def load_tally_masters(self, path):
        """Remember which group every Tally ledger and group sits in. Loaded once per company;
        load again after new ledgers or groups are added in Tally."""
        from .tally_groups import read_tally_masters
        m = read_tally_masters(path)
        m["loaded_at"] = datetime.now().strftime("%d-%b-%Y")
        m["file"] = os.path.basename(str(path))
        self.set("tally_masters", json.dumps(m))
        return m

    def tally_masters(self):
        raw = self.get("tally_masters", "")
        return json.loads(raw) if raw else None

    @staticmethod
    def _under(groups, j, i):
        """True when group j sits somewhere below group i."""
        p = groups[j].get("parent")
        while p is not None:
            if p == i:
                return True
            p = groups[p].get("parent")
        return False

    def import_opening_balances(self, path, cutoff: date, scan=None) -> ImportResult:
        """Fallback when bill-wise detail isn't available (e.g. a Tally company split by year that
        carried lump balances): one line per creditor at the cut-off. Cr = we owe -> an opening bill
        "OB <date>"; Dr = advance paid -> Unallocated. Creditors that already have bill-wise opening
        invoices are refused so nothing is counted twice.
        Group Summary exports: only ticked sub-groups / parties go in (see scan_balances).
        Plain lists: unsigned numbers take the sign most rows use as Cr."""
        if scan is None:
            scan = self.scan_balances(path)
        res = ImportResult()
        lines = []  # (excel_row, name, signed amount, + = Cr)
        if scan is not None:
            saved = json.loads(self.get("group_choices", "{}"))
            groups = scan["groups"]
            live = []   # a group counts only if it and every group above it are ticked
            for g in groups:
                live.append(g["on"] and (g.get("parent") is None or live[g["parent"]]))
            for i, g in enumerate(groups):
                saved[g.get("key") or _key(g["type"])] = {"on": g["on"],
                                                         "excluded": sorted(_key(p) for p in g["excluded"])}
                name = g.get("path", g["type"])
                if not live[i]:
                    if g.get("parent") is None or live[g["parent"]]:   # say it once, at the top of the branch
                        n = sum(x["count"] for j, x in enumerate(groups) if j == i or self._under(groups, j, i))
                        res.skipped.append(("-", f"{name}: group left out as you chose"
                                                 + (f" ({n} parties)" if n else "")))
                    continue
                if g.get("bare"):
                    res.skipped.append(("-", f"{name}: not itemised in this file ({g['amount']:,.2f}). "
                                             "Its ledgers are needed: export ledger-wise or expand all levels"))
                for n, (_, amt) in g["parties"].items():
                    if n in g["excluded"]:
                        res.skipped.append(("-", f"{g['type']} to {n}: party left out as you chose"))
                    else:
                        lines.append(("-", n, amt))
            self.set("group_choices", json.dumps(saved))
        else:
            df = read_mapped(path, self.map["balances"])
            rows = [r for r in df.to_dict("records") if not self._blank(r["creditor"])
                    and not str(r["creditor"]).strip().lower().startswith(("sundry creditors", "grand total", "total"))]
            sides = [parse_side(r["amount"]) for r in rows]
            signed = [x for x in sides if x in ("+", "-")]
            cr_sign = "-" if signed.count("-") > signed.count("+") else "+"
            for r, side in zip(rows, sides):
                amt = parse_amount(r["amount"]) or 0
                lines.append((r["excel_row"], r["creditor"], amt if (side == "cr" or side == cr_sign) else -amt))
        ref = f"OB {cutoff:%d-%b-%Y}"
        with self.con:
            self.set("cutoff", cutoff.isoformat())
            imp = self._new_import("opening balances", path)
            for row, name, amt in lines:
                name = " ".join(str(name).split())
                if not round(amt, 2):
                    continue  # nil balance: nothing to carry
                cid = self.creditor_id(name)
                has_bills = self.con.execute("SELECT COUNT(*) FROM invoices WHERE creditor_id=? AND kind='opening' "
                                             "AND inv_no NOT LIKE 'OB %'", (cid,)).fetchone()[0]
                other = self.con.execute(
                    "SELECT inv_no FROM invoices WHERE creditor_id=? AND inv_no LIKE 'OB %' AND inv_no<>? UNION ALL "
                    "SELECT reference FROM payments WHERE creditor_id=? AND reference LIKE 'OB % advance (Dr)' "
                    "AND reference<>?", (cid, ref, cid, f"{ref} advance (Dr)")).fetchone()
                if self.con.execute("SELECT 1 FROM invoices WHERE creditor_id=? AND inv_no=?", (cid, ref)).fetchone():
                    res.skipped.append((row, f"opening balance for {name} already loaded")); continue
                if other:   # a lump balance at another date: loading this too would count it twice
                    res.skipped.append((row, f"{name} already has an opening balance ({other[0][:14]}); "
                                             "undo that import first to replace it")); continue
                if has_bills:
                    res.skipped.append((row, f"{name} already has bill-wise opening invoices")); continue
                try:
                    if amt > 0:
                        self.con.execute("INSERT INTO invoices(creditor_id,inv_no,inv_date,amount,kind,import_id)"
                                         " VALUES(?,?,?,?,'opening',?)", (cid, ref, cutoff.isoformat(), m2c(amt), imp))
                    else:
                        self.con.execute("INSERT INTO payments(creditor_id,pay_date,amount,reference,import_id)"
                                         " VALUES(?,?,?,?,?)", (cid, cutoff.isoformat(), m2c(-amt), f"{ref} advance (Dr)", imp))
                        res.advances += 1
                    res.added += 1
                except Exception:
                    res.skipped.append((row, f"opening balance for {name} already loaded"))
            self.con.execute("UPDATE imports SET added=?, skipped=? WHERE id=?", (res.added, len(res.skipped), imp))
        return res

    def import_payments(self, path) -> ImportResult:
        df = read_mapped(path, self.map["payments"])
        cut = self.cutoff
        res = ImportResult()
        with self.con:
            imp = self._new_import("payments", path)
            for r in df.to_dict("records"):
                row, name = r["excel_row"], r["creditor"]
                if name is None or str(name).strip() == "" or str(name).lower() in ("nan", "grand total", "total"):
                    continue
                d, amt = parse_date(r["date"]), parse_amount(r["amount"])
                ref = "" if r.get("reference") is None or str(r.get("reference")) == "nan" else str(r["reference"]).strip()
                if ref.endswith(".0"):
                    ref = ref[:-2]
                if d is None:
                    res.skipped.append((row, "date not readable")); continue
                if not amt:
                    res.skipped.append((row, "amount missing or zero")); continue
                if cut and d <= cut:
                    res.skipped.append((row, f"dated on/before cut-off {cut:%d-%b-%Y} (already in opening balances)")); continue
                cid = self.creditor_id(name)
                try:
                    self.con.execute("INSERT INTO payments(creditor_id,pay_date,amount,reference,import_id)"
                                     " VALUES(?,?,?,?,?)", (cid, d.isoformat(), m2c(amt), ref, imp))
                    res.added += 1
                except Exception:
                    res.skipped.append((row, f"duplicate payment {ref or ''} {d:%d-%b-%Y} for {name}"))
            self.con.execute("UPDATE imports SET added=?, skipped=? WHERE id=?", (res.added, len(res.skipped), imp))
        return res

    # ---------- undo an import ----------
    def import_impact(self, import_id):
        """What undoing this import would remove: rows it added and allocations touching them."""
        q = lambda sql: self.con.execute(sql, (import_id,) * sql.count("?")).fetchone()[0]  # noqa: E731
        return {
            "invoices": q("SELECT COUNT(*) FROM invoices WHERE import_id=?"),
            "payments": q("SELECT COUNT(*) FROM payments WHERE import_id=?"),
            "allocations": q("""SELECT COUNT(*) FROM allocations WHERE
                                invoice_id IN (SELECT id FROM invoices WHERE import_id=?)
                                OR payment_id IN (SELECT id FROM payments WHERE import_id=?)"""),
        }

    def undo_import(self, import_id):
        """Remove everything one import added (bills, opening balances, payments, debit notes) in one
        go. Allocations that touch those rows go too (the other side returns to open/unallocated).
        The import stays in History marked as undone, so there is a trail."""
        imp = self.con.execute("SELECT * FROM imports WHERE id=?", (import_id,)).fetchone()
        if imp is None or imp["undone_at"]:
            raise ValueError("That import was already undone.")
        impact = self.import_impact(import_id)
        with self.con:
            self.con.execute("""DELETE FROM allocations WHERE
                                invoice_id IN (SELECT id FROM invoices WHERE import_id=?)
                                OR payment_id IN (SELECT id FROM payments WHERE import_id=?)""", (import_id, import_id))
            self.con.execute("DELETE FROM invoices WHERE import_id=?", (import_id,))
            self.con.execute("DELETE FROM payments WHERE import_id=?", (import_id,))
            self.con.execute("""DELETE FROM creditors WHERE id NOT IN (SELECT creditor_id FROM invoices)
                                AND id NOT IN (SELECT creditor_id FROM payments)""")
            self.con.execute("UPDATE imports SET undone_at=? WHERE id=?",
                             (datetime.now().isoformat(timespec="seconds"), import_id))
        return impact

    # ---------- reading ----------
    _INV = """SELECT i.id, i.creditor_id, c.name AS creditor, i.inv_no, i.inv_date, i.amount, i.kind,
                     i.amount - COALESCE((SELECT SUM(a.amount) FROM allocations a WHERE a.invoice_id=i.id),0) AS outstanding
              FROM invoices i JOIN creditors c ON c.id=i.creditor_id"""
    _PAY = """SELECT p.id, p.creditor_id, c.name AS creditor, p.pay_date, p.amount, p.reference,
                     p.amount - COALESCE((SELECT SUM(a.amount) FROM allocations a WHERE a.payment_id=p.id),0) AS unallocated
              FROM payments p JOIN creditors c ON c.id=p.creditor_id"""

    def invoices(self, creditor_id=None, open_only=False):
        sql = f"SELECT * FROM ({self._INV}) WHERE 1=1"
        args = []
        if creditor_id:
            sql += " AND creditor_id=?"; args.append(creditor_id)
        if open_only:
            sql += " AND outstanding > 0"
        return [dict(r) for r in self.con.execute(sql + " ORDER BY inv_date, inv_no", args)]

    def payments(self, creditor_id=None, unallocated_only=False):
        sql = f"SELECT * FROM ({self._PAY}) WHERE 1=1"
        args = []
        if creditor_id:
            sql += " AND creditor_id=?"; args.append(creditor_id)
        if unallocated_only:
            sql += " AND unallocated > 0"
        return [dict(r) for r in self.con.execute(sql + " ORDER BY pay_date, id", args)]

    def payment(self, pid):
        return dict(self.con.execute(f"SELECT * FROM ({self._PAY}) WHERE id=?", (pid,)).fetchone())

    def allocations(self, payment_id=None, invoice_id=None):
        sql = """SELECT a.id, a.payment_id, a.invoice_id, a.amount, a.at, i.inv_no, i.inv_date, p.pay_date, p.reference
                 FROM allocations a JOIN invoices i ON i.id=a.invoice_id JOIN payments p ON p.id=a.payment_id WHERE 1=1"""
        args = []
        if payment_id:
            sql += " AND a.payment_id=?"; args.append(payment_id)
        if invoice_id:
            sql += " AND a.invoice_id=?"; args.append(invoice_id)
        return [dict(r) for r in self.con.execute(sql + " ORDER BY i.inv_date", args)]

    def summary(self):
        """One row per creditor (cents)."""
        rows = self.con.execute(f"""
            SELECT c.id, c.name,
              COALESCE((SELECT SUM(outstanding) FROM ({self._INV}) x WHERE x.creditor_id=c.id),0) AS invoices_due,
              COALESCE((SELECT COUNT(*) FROM ({self._INV}) x WHERE x.creditor_id=c.id AND outstanding>0),0) AS open_count,
              COALESCE((SELECT SUM(unallocated) FROM ({self._PAY}) y WHERE y.creditor_id=c.id),0) AS unallocated
            FROM creditors c ORDER BY c.name""")
        out = []
        for r in rows:
            d = dict(r)
            d["balance"] = d["invoices_due"] - d["unallocated"]
            out.append(d)
        return out

    # ---------- allocation ----------
    def fifo_suggestion(self, payment_id):
        """Oldest invoice first until the payment's unallocated amount is used up."""
        p = self.payment(payment_id)
        left = p["unallocated"]
        plan = []
        for inv in self.invoices(p["creditor_id"], open_only=True):
            if left <= 0:
                break
            take = min(left, inv["outstanding"])
            plan.append((inv["id"], take))
            left -= take
        return plan

    def allocate(self, payment_id, plan):
        """plan = [(invoice_id, cents)]. All-or-nothing; validates every line."""
        p = self.payment(payment_id)
        plan = [(i, int(a)) for i, a in plan if int(a) > 0]
        total = sum(a for _, a in plan)
        if total > p["unallocated"]:
            raise ValueError(f"Allocating {c2m(total):,.2f} but only {c2m(p['unallocated']):,.2f} of the payment is unallocated.")
        open_inv = {i["id"]: i for i in self.invoices(p["creditor_id"])}
        now = datetime.now().isoformat(timespec="seconds")
        with self.con:
            for inv_id, amt in plan:
                inv = open_inv.get(inv_id)
                if inv is None:
                    raise ValueError("Invoice belongs to a different creditor.")
                if amt > inv["outstanding"]:
                    raise ValueError(f"Invoice {inv['inv_no']} only has {c2m(inv['outstanding']):,.2f} outstanding.")
                self.con.execute("INSERT INTO allocations(payment_id,invoice_id,amount,at) VALUES(?,?,?,?)",
                                 (payment_id, inv_id, amt, now))
        return total

    def unallocate(self, payment_id):
        with self.con:
            return self.con.execute("DELETE FROM allocations WHERE payment_id=?", (payment_id,)).rowcount

    def auto_allocate_all(self, creditor_id=None):
        """FIFO every unallocated payment (oldest payment first). Returns cents allocated."""
        total = 0
        for p in self.payments(creditor_id, unallocated_only=True):
            plan = self.fifo_suggestion(p["id"])
            if plan:
                total += self.allocate(p["id"], plan)
        return total

    # ---------- reports ----------
    def statement(self, creditor_id):
        """Chronological lines with running balance (positive = we owe)."""
        lines = []
        for i in self.invoices(creditor_id):
            lines.append({"date": i["inv_date"], "type": ("Opening balance" if i["inv_no"].startswith("OB ") else "Opening invoice")
                          if i["kind"] == "opening" else "Bill",
                          "ref": i["inv_no"], "credit": i["amount"], "debit": 0,
                          "note": "Paid" if i["outstanding"] == 0 else
                                  (f"Part paid, {c2m(i['outstanding']):,.2f} due" if i["outstanding"] < i["amount"] else "Unpaid"),
                          "_tag": "muted" if i["outstanding"] == 0 else None, "_o": 0})
        for p in self.payments(creditor_id):
            allocs = self.allocations(payment_id=p["id"])
            note = ", ".join(a["inv_no"] for a in allocs) if allocs else ""
            if p["unallocated"] > 0:
                note = (note + "; " if note else "") + f"UNALLOCATED {c2m(p['unallocated']):,.2f}"
            lines.append({"date": p["pay_date"], "type": "Debit note" if p["reference"].startswith("DN ") else "Payment", "ref": p["reference"], "credit": 0,
                          "debit": p["amount"], "note": note,
                          "_tag": "warn" if p["unallocated"] > 0 else None, "_o": 1})
        lines.sort(key=lambda x: (x["date"], x["_o"]))
        bal = 0
        for ln in lines:
            bal += ln["credit"] - ln["debit"]
            ln["balance"] = bal
        return lines

    def ageing(self, as_at: date):
        """Outstanding per creditor by invoice age, as at a date. Only payments dated on or
        before as_at count, so you can re-run it for any past month-end."""
        asat = as_at.isoformat()
        inv = self.con.execute("""
            SELECT i.creditor_id, i.inv_date,
                   i.amount - COALESCE((SELECT SUM(a.amount) FROM allocations a JOIN payments p ON p.id=a.payment_id
                                        WHERE a.invoice_id=i.id AND p.pay_date<=?),0) AS due
            FROM invoices i WHERE i.inv_date<=?""", (asat, asat)).fetchall()
        unal = dict(self.con.execute("""
            SELECT p.creditor_id, SUM(p.amount - COALESCE((SELECT SUM(a.amount) FROM allocations a JOIN invoices i ON i.id=a.invoice_id
                                                           WHERE a.payment_id=p.id AND i.inv_date<=?),0))
            FROM payments p WHERE p.pay_date<=? GROUP BY p.creditor_id""", (asat, asat)).fetchall())
        # A payment used later on a bill dated after as_at was still unallocated (an advance) on as_at.
        names = {c["id"]: c["name"] for c in self.creditors()}
        rows = {cid: {"creditor": n, **{b[2]: 0 for b in AGE_BUCKETS}} for cid, n in names.items()}
        for cid, d, due in inv:
            if due <= 0:
                continue
            days = (as_at - date.fromisoformat(d)).days
            for lo, hi, label in AGE_BUCKETS:
                if lo <= days <= hi:
                    rows[cid][label] += due
                    break
        out = []
        for cid, r in rows.items():
            r["invoices"] = sum(r[b[2]] for b in AGE_BUCKETS)
            r["unallocated"] = unal.get(cid, 0) or 0
            r["net"] = r["invoices"] - r["unallocated"]
            if r["invoices"] or r["unallocated"]:
                out.append(r)
        return sorted(out, key=lambda r: -r["net"])

    def reset(self):
        with self.con:
            for t in ("allocations", "payments", "invoices", "imports", "creditors", "settings"):
                self.con.execute(f"DELETE FROM {t}")
