"""Read a Tally 'Group Summary' (Detailed) Excel export and keep its group tree.

Tally marks the tree with formatting, not with columns: a top sub-group is bold, a ledger
(party) is italic, a nested sub-group that was not expanded is a plain row with only its
subtotal. We read that with openpyxl. Amounts sit in Debit / Credit columns under an
'Opening Balance' or 'Closing Balance' heading (or one column with 'Cr'/'Dr' text).
"""
import re
from dataclasses import dataclass, field

import openpyxl

from core.excel_io import parse_amount, parse_date, parse_side


@dataclass
class Group:
    name: str
    indent: int = 0
    own: float = 0.0                                  # the amount on the group's own row
    parties: dict = field(default_factory=dict)       # name -> signed amount (+ = Cr, we owe)
    children: list = field(default_factory=list)      # nested sub-groups (Group)

    @property
    def bare(self):
        """A sub-group Tally exported as one total, without its ledgers."""
        return not self.parties and not self.children

    @property
    def total(self):
        if self.bare:
            return self.own
        return sum(self.parties.values()) + sum(c.total for c in self.children)


@dataclass
class GroupSummary:
    root: str = ""
    label: str = ""          # 'Opening Balance' / 'Closing Balance'
    as_at: object = None     # date the balances are at (period start for opening, end for closing)
    groups: list = field(default_factory=list)   # top-level sub-groups; each may hold nested ones


def _norm(s):
    return re.sub(r"[^a-z]", "", str(s or "").lower())


def read_group_summary(path):
    """Returns a GroupSummary, or None when the file isn't a Tally group summary."""
    try:
        ws = openpyxl.load_workbook(path, read_only=False, data_only=True).active
    except Exception:
        return None
    rows = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 40)))
    hdr = next((r for r in rows if _norm(r[0].value) == "particulars"), None)
    if hdr is None:
        return None
    gs = GroupSummary()
    head = rows[:hdr[0].row - 1]
    titled = [r[1].value for r in head if len(r) > 1 and r[1].value]
    gs.root = str(titled[0]) if titled else ""
    period = None
    debit_col = credit_col = amount_col = None
    for r in rows[hdr[0].row - 1: hdr[0].row + 3]:
        for c in r[1:]:
            v = str(c.value or "").strip()
            if " to " in v and period is None:
                period = [parse_date(x.strip()) for x in v.split(" to ", 1)]
            if _norm(v) in ("openingbalance", "closingbalance"):
                gs.label = v
                amount_col = c.column - 1
            if _norm(v) == "debit" and debit_col is None:
                debit_col = c.column - 1
            if _norm(v) == "credit" and credit_col is None:
                credit_col = c.column - 1
    if not gs.label:
        return None
    if period:
        gs.as_at = period[0] if gs.label.lower().startswith("opening") else period[1]
    start = max(r[0].row for r in rows[hdr[0].row - 1: hdr[0].row + 3]
                if any(_norm(c.value) in ("debit", "credit", "openingbalance", "closingbalance") for c in r[1:]))

    def signed(r):
        if debit_col is not None and credit_col is not None:
            return (parse_amount(r[credit_col].value) or 0) - (parse_amount(r[debit_col].value) or 0)
        v = r[amount_col].value
        side = parse_side(v)
        amt = parse_amount(v) or 0
        return -amt if side in ("dr", "-") else amt

    # Tree by indent: a bold row (or a plain indented row) is a group; italic rows are ledgers.
    # Each row belongs to the nearest open group with a smaller indent.
    direct = Group(f"Directly under {gs.root or 'the group'}")
    stack = []   # open groups, outermost first
    for r in ws.iter_rows(min_row=start + 1):
        a = r[0]
        name = " ".join(str(a.value or "").split())
        if not name:
            continue
        if name.lower() == "grand total":
            break
        bold, ital = bool(a.font and a.font.b), bool(a.font and a.font.i)
        indent = int((a.alignment.indent or 0) if a.alignment else 0)
        indent += (len(str(a.value)) - len(str(a.value).lstrip(" "))) // 2   # some exports indent with spaces
        while stack and stack[-1].indent >= indent:
            stack.pop()
        if ital:
            (stack[-1] if stack else direct).parties[name] = signed(r)
        elif bold or (indent > 0 and stack):
            g = Group(name, indent, signed(r))
            (stack[-1].children if stack else gs.groups).append(g)
            stack.append(g)
        else:
            stack.clear()
            direct.parties[name] = signed(r)   # a ledger sitting straight under the main group
    if not gs.groups and (debit_col is None or not direct.parties):
        return None  # plain list with one amount column: read it by column names instead
    # Ledger-wise export (Alt+F5, no sub-group rows): every party lands in the one 'direct' group.
    if direct.parties:
        gs.groups.append(direct)
    return gs



# ---------------------------------------------------------------- Tally masters (XML)
_BAD_REFS = re.compile(r"&#(?:[0-8]|1[0-9]|2[0-9]|3[01]);")   # control characters Tally writes but XML forbids


def is_tally_xml(path):
    with open(path, "rb") as fh:
        head = fh.read(400)
    for enc in ("utf-16", "utf-8"):
        try:
            if "<ENVELOPE" in head.decode(enc, errors="ignore").upper():
                return True
        except Exception:
            pass
    return False


def read_tally_masters(path):
    """Tally 'List of Accounts' exported as XML (All Masters). Returns
    {"company", "groups": {group: parent group}, "ledgers": {ledger: parent group}}."""
    import xml.etree.ElementTree as ET
    raw = open(path, "rb").read()
    text = raw.decode("utf-16") if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else raw.decode("utf-8", errors="replace")
    root = ET.fromstring(_BAD_REFS.sub("", text))
    out = {"company": (root.findtext(".//SVCURRENTCOMPANY") or "").strip(), "groups": {}, "ledgers": {}}
    for tag, key in (("GROUP", "groups"), ("LEDGER", "ledgers")):
        for e in root.iter(tag):
            if e.get("NAME"):
                out[key][" ".join(e.get("NAME").split())] = " ".join((e.findtext("PARENT") or "").split())
    if not out["ledgers"]:
        raise ValueError("No ledgers in this XML. In Tally export the List of Accounts as XML (All Masters).")
    return out


def regroup(gs, masters):
    """Put the parties of a balances file into Tally's real groups (from the masters XML), below
    gs.root. Parties Tally doesn't list stay where the file had them. Groups the file only gave as
    a total (bare) are kept, at their Tally place, so the 'not itemised' warning still shows."""
    low = lambda s: " ".join(str(s).lower().split())   # noqa: E731
    gparent = {low(g): p for g, p in masters["groups"].items()}
    gname = {low(g): g for g in masters["groups"]}
    lparent = {low(n): p for n, p in masters["ledgers"].items()}
    root = low(gs.root)
    if root not in gname:   # no title to go by: use the deepest group all the parties share
        paths = []
        for g in gs.groups:
            for name in g.parties:
                p, up, seen = low(lparent.get(low(name), "")), [], set()
                while p and p not in seen:
                    seen.add(p); up.append(p); p = low(gparent.get(p, ""))
                if up:
                    paths.append(up[::-1])
        common = []
        for level in zip(*paths) if paths else []:
            if len(set(level)) != 1:
                break
            common.append(level[0])
        root = common[-1] if common else ""
        gs.root = gname.get(root, gs.root)

    def chain(group):
        """Group names from just below the root down to group."""
        out, g, seen = [], low(group), set()
        while g and g != root and g not in seen:
            seen.add(g); out.append(gname.get(g, g)); g = low(gparent.get(g, ""))
        return out[::-1] if g == root else None   # None: not under this root

    top = {}   # name -> Group
    direct = Group(f"Directly under {gs.root or 'the group'}")
    leftover = Group("Not in the List of Accounts")

    def node(names):
        level, parent = top, None
        for n in names:
            kids = level if parent is None else {c.name: c for c in parent.children}
            g = kids.get(n)
            if g is None:
                g = Group(n, indent=(parent.indent + 2) if parent else 0)
                (top.__setitem__(n, g) if parent is None else parent.children.append(g))
            parent = g
        return parent

    def walk(g, original):
        for name, amt in g.parties.items():
            p = lparent.get(low(name))
            names = chain(p) if p else None
            if names is None:
                (original or leftover).parties[name] = amt
            elif not names:
                direct.parties[name] = amt
            else:
                node(names).parties[name] = amt
        for c in g.children:
            if c.bare:
                names = chain(c.name)
                if names:
                    n = node(names); n.own = c.own
                else:
                    leftover.children.append(c)
            else:
                walk(c, None)

    for g in gs.groups:
        if g.name.startswith("Directly under"):
            walk(g, None)
        elif g.bare:
            names = chain(g.name)
            if names:
                node(names).own = g.own
            else:
                leftover.children.append(g)
        else:
            walk(g, None)
    groups = sorted(top.values(), key=lambda g: g.name.lower())

    def tidy(g):
        g.children.sort(key=lambda c: c.name.lower())
        for c in g.children:
            tidy(c)
    for g in groups:
        tidy(g)
    if direct.parties:
        groups.append(direct)
    if leftover.parties or leftover.children:
        groups.append(leftover)
    gs.groups = groups
    return gs
