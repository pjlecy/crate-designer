"""Read-only measurements on an open Designer workbook, shared by the pack verify
scripts and tests/run_crate_tests.py."""
from __future__ import annotations

from collections import Counter, defaultdict

DES = "Designer Calculator"
XL_ERRORS = {
    -2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!",
    -2146826252: "#NUM!", -2146826265: "#REF!", -2146826273: "#VALUE!", -2146826220: "#SPILL!",
    -2146826215: "#CALC!",
}


def _rows(ws, addr):
    v = ws.Range(addr).Value
    if not isinstance(v, tuple):
        return [(v,)]
    return [r if isinstance(r, tuple) else (r,) for r in v]


def _last_row(ws, col: str, start: int) -> int:
    r = ws.Cells(ws.Rows.Count, col).End(-4162).Row  # xlUp
    return max(r, start)


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def cut_list_boards(wb) -> dict[str, Counter]:
    """{profile: Counter(stock_len -> boards)} from Cut List BOARD rows (A:H)."""
    cl = wb.Worksheets("Cut List")
    last = _last_row(cl, "A", 6)
    out: dict[str, Counter] = defaultdict(Counter)
    for r in _rows(cl, f"A6:H{last}"):
        if r[0] == "BOARD":
            out[str(r[2]).strip()][num(r[5])] += 1
    return dict(out)


def purchase_boards(wb) -> dict[str, Counter]:
    ps = wb.Worksheets("Purchase Summary")
    out: dict[str, Counter] = defaultdict(Counter)
    for a, b, _c, d, *_ in _rows(ps, "A40:I139"):
        q = num(d)
        if a and q and q > 0:
            out[str(a).strip()][num(b)] += int(q)
    return dict(out)


def fmt_boards(d: dict[str, Counter]) -> str:
    parts = []
    for prof in sorted(d):
        for ln, n in sorted(d[prof].items(), key=lambda kv: kv[0] or 0):
            parts.append(f"{prof} {n}@{ln:g}" if ln is not None else f"{prof} {n}@?")
    return ", ".join(parts)


def total(d: dict[str, Counter]) -> int:
    return sum(sum(c.values()) for c in d.values())


def panel_nest(wb) -> dict:
    """Parse Cut List J:S. Returns sheets, pieces, worst overhang past the sheet edge,
    and minimum gap between neighbouring pieces on the same shelf."""
    cl = wb.Worksheets("Cut List")
    last = _last_row(cl, "J", 5)
    sheets = pieces = 0
    over = 0.0
    sw = sh = None
    cur: list[tuple] = []
    overlaps = 0
    kerf = num(cl.Range("K3").Value) or 0.0

    def close(cur):
        n = 0
        for i in range(len(cur)):
            for j in range(i + 1, len(cur)):
                x1, y1, w1, h1 = cur[i]
                x2, y2, w2, h2 = cur[j]
                if (x1 < x2 + w2 + kerf - 1e-6 and x2 < x1 + w1 + kerf - 1e-6 and
                        y1 < y2 + h2 + kerf - 1e-6 and y2 < y1 + h1 + kerf - 1e-6):
                    n += 1
        return n

    for r in _rows(cl, f"J5:S{last}"):
        t = r[0]
        if t in (None, ""):
            break
        if t == "SHEET":
            overlaps += close(cur)
            cur = []
            sheets += 1
            sw, sh = num(r[4]), num(r[5])
        elif t == "CUT" and sw:
            pieces += 1
            w, h, x, y = num(r[4]) or 0, num(r[5]) or 0, num(r[8]) or 0, num(r[9]) or 0
            over = max(over, x + w - sw, y + h - sh)
            cur.append((x, y, w, h))
    overlaps += close(cur)
    return {"sheets": sheets, "pieces": pieces, "overhang": round(over, 4), "kerf_violations": overlaps}


def error_cells(wb, limit: int = 20) -> list[str]:
    found = []
    for ws in wb.Worksheets:
        ur = ws.UsedRange
        v = ur.Value
        if v is None:
            continue
        if not isinstance(v, tuple):
            v = ((v,),)
        r0, c0 = ur.Row, ur.Column
        for i, row in enumerate(v):
            for j, x in enumerate(row):
                if isinstance(x, int) and x in XL_ERRORS:
                    found.append(f"{ws.Name}!{ws.Cells(r0 + i, c0 + j).Address(False, False)} {XL_ERRORS[x]}")
                    if len(found) >= limit:
                        return found
    return found


def dv_summary(rng) -> str:
    v = rng.Validation
    try:
        f2 = v.Formula2
    except Exception:
        f2 = ""
    try:
        return f"type={v.Type} op={v.Operator} f1={v.Formula1} f2={f2}"
    except Exception:
        return "none"
