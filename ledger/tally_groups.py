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
