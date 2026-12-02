"""Excel in and out.

Import works with exports that have title rows on top (Tally puts company name, report
name and period above the real header). We scan the first rows for the one that contains
every required column, using the aliases in the JSON column map. To support a new export
layout, add its header text to config/column_map.json. No code change needed.
"""
import json
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd


class MappingError(Exception):
    pass


def load_map(path: Path) -> dict:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def _norm(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def read_raw(path) -> pd.DataFrame:
    """Tally often saves real .xlsx content under a .xls name; pick the engine by content."""
    if str(path).lower().endswith(".csv"):
        return pd.read_csv(path, header=None, dtype=object, encoding_errors="replace")
    with open(path, "rb") as fh:
        zipped = fh.read(2) == b"PK"
    return pd.read_excel(path, header=None, dtype=object, engine="openpyxl" if zipped else None)


def read_mapped(path, fields: dict, scan_rows: int = 30) -> pd.DataFrame:
    """fields = {"creditor": {"aliases": [...], "required": true}, ...}
    Returns a DataFrame with exactly the canonical field names as columns, plus 'excel_row'."""
    raw = read_raw(path)
    wanted = {f: [_norm(a) for a in spec["aliases"]] for f, spec in fields.items()}
    required = [f for f, spec in fields.items() if spec.get("required", True)]

    for r in range(min(scan_rows, len(raw))):
        cells = [_norm(c) for c in raw.iloc[r].tolist()]
        found = {}
        for f, names in wanted.items():
            # Alias order is priority: "Supplier Invoice No" beats "Vch No." when both exist.
            for a in names:
                ci = next((i for i, c in enumerate(cells) if c == a and i not in found.values()), None)
                if ci is not None:
                    found[f] = ci
                    break
        if all(f in found for f in required):
            body = raw.iloc[r + 1:]
            out = pd.DataFrame({f: body.iloc[:, ci].values for f, ci in found.items()})
            for f in fields:
                if f not in out:
                    out[f] = None
            out["excel_row"] = [i + 1 for i in body.index]  # 1-based like Excel
            return out.reset_index(drop=True)

    need = ", ".join(f"{f} (one of: {', '.join(fields[f]['aliases'])})" for f in required)
    raise MappingError(f"Could not find a header row with: {need}. "
                       f"Add your column names to config/column_map.json.")


def guess_header(path, fields: dict, scan_rows: int = 30):
    """For the 'match columns' step when read_mapped fails: the likeliest header row (the one with
    the most text cells, ties to the one matching most aliases), its headers, what already
    matches, and a sample value under each header.
    Returns (headers, {field: header or None}, {header: sample})."""
    raw = read_raw(path)
    wanted = {f: [_norm(a) for a in spec["aliases"]] for f, spec in fields.items()}
    best, best_score = 0, (-1, -1)
    for r in range(min(scan_rows, len(raw))):
        vals = raw.iloc[r].tolist()
        texts = [v for v in vals if isinstance(v, str) and v.strip() and not parse_amount(v)]
        hits = sum(any(_norm(v) in names for v in texts) for names in wanted.values())
        score = (hits, len(texts))
        if score > best_score:
            best, best_score = r, score
    row = raw.iloc[best].tolist()
    headers, sample = [], {}
    for i, v in enumerate(row):
        h = " ".join(str(v).split()) if v is not None and not (isinstance(v, float) and pd.isna(v)) else ""
        if not h or h in headers:
            continue
        headers.append(h)
        below = raw.iloc[best + 1: best + 12, i].dropna().tolist()
        sample[h] = next((x for x in below if str(x).strip()), "")
    auto = {}
    for f, names in wanted.items():
        auto[f] = next((h for a in names for h in headers if _norm(h) == a and h not in auto.values()), None)
    return headers, auto, sample


def remember_headers(map_path, kind: str, chosen: dict, auto: dict = None, save_to=None) -> dict:
    """Add the user's header names to the column map so the next file like this imports straight
    away. A header picked over one the app would have found goes first (alias order = priority).
    Returns the updated map."""
    m = load_map(map_path)
    for f, h in chosen.items():
        if not h or (auto or {}).get(f) == h:
            continue   # nothing picked, or the app found it already: leave the order alone
        al = m[kind][f]["aliases"]
        if any(_norm(a) == _norm(h) for a in al):
            al[:] = [h] + [a for a in al if _norm(a) != _norm(h)]
        else:
            al.append(h)
    out = Path(save_to or map_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(m, indent=2, ensure_ascii=False), encoding="utf-8")
    return m


def parse_amount(v):
    """'12,500.00 Cr' / '(1,000)' / 1500 -> float. Returns None for blanks/text."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return abs(float(v))
    s = str(v).strip()
    if not s:
        return None
    s = re.sub(r"\b(cr|dr)\.?$", "", s, flags=re.I).strip()
    s = s.replace(",", "").replace("(", "").replace(")", "").replace("-", "")
    try:
        return abs(float(s))
    except ValueError:
        return None


def parse_side(v):
    """'12,500.00 Cr' -> 'cr', '(300) Dr' -> 'dr', -5 -> '-', 5 -> '+', blank -> None.
    Tally writes Dr/Cr as text in some exports and as a sign in others."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return "-" if v < 0 else "+"
    s = str(v).strip().lower().rstrip(".")
    if s.endswith("cr"):
        return "cr"
    if s.endswith("dr"):
        return "dr"
    return "-" if s.startswith("-") or s.startswith("(") else "+"


def parse_date(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    for fmt in ("%d-%b-%y", "%d-%b-%Y", "%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    try:
        return pd.to_datetime(s, dayfirst=True).date()
    except (ValueError, TypeError):
        return None


def export(path, sheets: dict, title: str = "") -> Path:
    """sheets = {"Sheet name": DataFrame}. Bold header, frozen header row, sized columns,
    number format on numeric columns."""
    from openpyxl.styles import Alignment, Font, PatternFill

    path = Path(path)
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, df in sheets.items():
            start = 2 if title else 0
            df.to_excel(xw, sheet_name=name[:31], index=False, startrow=start)
            ws = xw.sheets[name[:31]]
            if title:
                ws.cell(row=1, column=1, value=title).font = Font(bold=True, size=13)
            hdr = start + 1
            for c in ws[hdr]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="142A50")
                c.alignment = Alignment(vertical="center")
            ws.freeze_panes = ws.cell(row=hdr + 1, column=1)
            for i, col in enumerate(df.columns, start=1):
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
                ws.column_dimensions[ws.cell(row=hdr, column=i).column_letter].width = min(width, 45)
                if pd.api.types.is_numeric_dtype(df[col]):
                    for row in ws.iter_rows(min_row=hdr + 1, min_col=i, max_col=i):
                        row[0].number_format = "#,##0.00;(#,##0.00)"
    return path
