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
                    found.append(f"{ws.Name}!{ws.Cells(r0 + i, c0 + j).GetAddress(False, False)} {XL_ERRORS[x]}")
                    if len(found) >= limit:
                        return found
    return found


# ---------------------------------------------------------------- sw_placement.csv geometry
BASE_GROUPS = {"stringer", "bottomdeck", "bottomend", "topdeck", "panelfloor"}
LID_GROUPS = {"lidbrace", "panellid"}
LEGACY_T = {"1x4": 0.75, "1x6": 0.75, "2x3": 1.5, "2x4": 1.5, "2x6": 1.5, "4x4": 3.5, "4x6": 3.5}
LEGACY_F = {"1x4": 3.5, "1x6": 5.5, "2x3": 2.5, "2x4": 3.5, "2x6": 5.5, "4x4": 3.5, "4x6": 5.5}


def read_placement(path) -> list[dict]:
    import csv
    rows = []
    with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
        for rec in csv.DictReader(fh):
            if not rec.get("MemberID"):
                continue
            m = {k: rec.get(k, "") for k in rec}
            for k in ("X1", "Y1", "Z1", "X2", "Y2", "Z2", "Length"):
                m[k] = float(m[k] or 0)
            m["group"] = (m.get("Group") or "").lower()
            prof = (m.get("ProfileKey") or "").lower()
            face, thick, axis = num(m.get("FaceIn")), num(m.get("ThickIn")), (m.get("ThickAxis") or "").upper()
            m["legacy"] = face is None
            if face is None:
                face, thick = LEGACY_F.get(prof, 3.5), LEGACY_T.get(prof, 1.5)
            m["face"], m["thick"], m["axis"] = face, thick, axis
            m["box"] = member_box(m)
            rows.append(m)
    return rows


def member_box(m) -> tuple:
    p1 = (m["X1"], m["Y1"], m["Z1"])
    p2 = (m["X2"], m["Y2"], m["Z2"])
    ext = [abs(b - a) for a, b in zip(p1, p2)]
    axis = m["axis"]
    if not axis:
        # legacy rows: guess the thin direction (2x4 frame treated as 1.5 thick toward the nearest wall)
        axis = "Z" if m["group"] in BASE_GROUPS | LID_GROUPS else ("Y" if ext[0] > 0.01 else "X")
    box = []
    for i, ax in enumerate("XYZ"):
        a, b = sorted((p1[i], p2[i]))
        if ext[i] > 0.01:
            box.append((a, b))
        else:
            h = (m["thick"] if ax == axis else m["face"]) / 2
            box.append((a - h, a + h))
    return tuple(box)


def placement_geometry(rows: list[dict]) -> dict:
    """Clear opening measured between frame faces, clear height, deck support and intrusions."""
    if not rows:
        return {"members": 0}
    X0 = min(m["box"][0][0] for m in rows); X1 = max(m["box"][0][1] for m in rows)
    Y0 = min(m["box"][1][0] for m in rows); Y1 = max(m["box"][1][1] for m in rows)
    cx, cy = (X0 + X1) / 2, (Y0 + Y1) / 2
    frame = [m for m in rows if m["group"] not in BASE_GROUPS | LID_GROUPS]
    res = {"members": len(rows), "outside": (round(X1 - X0, 3), round(Y1 - Y0, 3),
                                            round(max(m["box"][2][1] for m in rows) - min(m["box"][2][0] for m in rows), 3))}
    def band(axis_i: int, ax: str, lo: float, hi: float):
        out_lo, out_hi = [], []
        for m in frame:
            a, b = m["box"][axis_i]
            thin = (b - a) < 4.0
            ok_axis = (m["axis"] == ax) if m["axis"] else thin
            if not (ok_axis and thin):
                continue
            if a - lo < 8.0:
                out_lo.append(b)
            elif hi - b < 8.0:
                out_hi.append(a)
        return out_lo, out_hi

    lo_x, hi_x = band(0, "X", X0, X1)
    lo_y, hi_y = band(1, "Y", Y0, Y1)
    if lo_x and hi_x and lo_y and hi_y:
        cx0, cx1, cy0, cy1 = max(lo_x), min(hi_x), max(lo_y), min(hi_y)
        res["clear_L"], res["clear_W"] = round(cx1 - cx0, 3), round(cy1 - cy0, 3)
        res["clear_box"] = (cx0, cx1, cy0, cy1)
        base = [m for m in rows if m["group"] in BASE_GROUPS]
        lid = [m for m in rows if m["group"] in LID_GROUPS]
        z0 = max(m["box"][2][1] for m in base) if base else 0.0
        z1 = min(m["box"][2][0] for m in lid) if lid else max(m["box"][2][1] for m in frame)
        res["clear_H"] = round(z1 - z0, 3)
        eps = 1e-3
        intr = []
        for m in rows:
            (a0, a1), (b0, b1), (c0, c1) = m["box"]
            if a0 < cx1 - eps and a1 > cx0 + eps and b0 < cy1 - eps and b1 > cy0 + eps and c0 < z1 - eps and c1 > z0 + eps:
                intr.append(m["MemberID"])
        res["intrusions"] = intr
    else:
        res["clear_L"] = res["clear_W"] = res["clear_H"] = None
        res["intrusions"] = []

    # top deck support: each TopDeck board must rest on >= 2 headers (crate) or stringers (pallet)
    heads = [m for m in rows if m["group"] == "bottomend"] or [m for m in rows if m["group"] == "stringer"]
    worst = None
    for d in (m for m in rows if m["group"] == "topdeck"):
        (a0, a1), (b0, b1), (c0, _c1) = d["box"]
        n = sum(1 for h in heads if h["box"][0][0] < a1 - 1e-3 and h["box"][0][1] > a0 + 1e-3
                and h["box"][1][0] < b1 - 1e-3 and h["box"][1][1] > b0 + 1e-3 and abs(h["box"][2][1] - c0) < 0.02)
        worst = n if worst is None else min(worst, n)
    res["deck_min_supports"] = worst
    res["zero_size_rows"] = [m["MemberID"] for m in rows if not (m["face"] > 0 and m["thick"] > 0)]
    res["legacy_csv"] = any(m["legacy"] for m in rows)
    return res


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
