"""Pure-Python stand-in for the Rev T.4 SolidWorks macro rules.

The T.3 checker that lived at %TEMP%\\swcheck\\sw_build_u.py is not in this repo.
This module mirrors the cut-list key, notch-row skip, notch-target exclusion,
volume gate and 0.01 in tool oversize from sw_macros/ExportCrateWeldment.bas.
It does not call SolidWorks.
"""
from __future__ import annotations

import csv
import math
from pathlib import Path

NOTCH_OVERSIZE = 0.01
NOTCH_VOL_TOL = 0.01
BUILT_NONE = 0
BUILT_STRUCT = 1
BUILT_BOX = 2

SHORT_SHEATH = ("OSB 7/16", "Plywood 1/2", "Plywood 3/4", "(none)")
STOCKED_SHEETS = (
    "OSB 7/16", "Plywood 1/2", "Plywood 3/4", "Plywood 1/4", "Plywood 3/8", "Plywood 5/8", "OSB 1/2",
)


def num_txt(v: float) -> str:
    """Match VBA NumTxt: round to 4 decimals, strip trailing zeros, decimal point is '.'. """
    s = f"{round(float(v) + 0.0, 4):.4f}".rstrip("0").rstrip(".")
    if s in ("-0", ""):
        s = "0"
    return s.replace(",", ".")


def norm_key(key: str) -> str:
    return str(key).strip().lower().replace(" ", "").replace("\u00d7", "x")


def canonical_sheet(mat: str) -> str:
    u = norm_key(mat)
    if u in ("ply1/2", "plywood1/2"):
        return "Plywood 1/2"
    if u in ("ply3/4", "plywood3/4"):
        return "Plywood 3/4"
    return str(mat).strip()


def canonical_panel(prof: str) -> str:
    return canonical_sheet(prof)


def panel_label(prof: str) -> str:
    if norm_key(prof).startswith("osb"):
        return "OSB"
    s = str(prof).strip().upper()
    while s and s[-1] in '0123456789/.-" ':
        s = s[:-1]
    return s or str(prof).strip().upper()


def run_axis(p: list[float]) -> str:
    dx, dy, dz = p[3] - p[0], p[4] - p[1], p[5] - p[2]
    length = math.sqrt(dx * dx + dy * dy + dz * dz)
    if length < 0.0001:
        return "D"
    if abs(dx) / length > 0.9999:
        return "X"
    if abs(dy) / length > 0.9999:
        return "Y"
    if abs(dz) / length > 0.9999:
        return "Z"
    return "D"


def notch_span_in(m: dict) -> float:
    """Notch opening width along the member (Y extent in placement CSV)."""
    w = abs(m["p"][4] - m["p"][1])
    return w if w > 0 else m["length"]


def apply_notched_cut_keys(members: list[dict], assume_ok: bool = True) -> None:
    """Match VBA ApplyNotchedCutKeys: split plain vs notched bodies in the cut list."""
    by_id = {m["id"]: m for m in members if not m["is_notch"]}
    tallies: dict[str, list[dict]] = {}
    for m in members:
        if m["is_notch"] and m["notch_target"] and (assume_ok or m.get("notch_ok")):
            tallies.setdefault(m["notch_target"], []).append(m)
    for tid, notches in tallies.items():
        target = by_id.get(tid)
        if not target:
            continue
        n = len(notches)
        nw, nd = notch_span_in(notches[0]), notches[0]["thick"]
        length = target["length"]
        if length <= 0:
            length = math.dist(target["p"][:3], target["p"][3:])
        suffix = f"notched {n}@{num_txt(nw)}x{num_txt(nd)}"
        target["cut_key"] = f"{norm_key(target['prof'])}|{num_txt(length)}|{suffix}"
        target["cut_txt"] = f"{target['prof']} x {num_txt(length)} notched"


def set_cut_info(m: dict) -> None:
    m["cut_key"] = ""
    m["cut_txt"] = ""
    if m["is_notch"]:
        return
    if m["is_panel"]:
        ext = [abs(m["p"][3 + j] - m["p"][j]) for j in range(3)]
        ax = (m["thick_ax"] or " ")[:1]
        ta = "XYZ".find(ax)
        if ta < 0:
            ta = min(range(3), key=lambda j: ext[j])
        sides = [ext[j] for j in range(3) if j != ta]
        size = f"{num_txt(min(sides))}x{num_txt(max(sides))}"
        prof = m["prof"]
        m["cut_key"] = f"panel|{norm_key(canonical_panel(prof))}|{num_txt(m['thick'])}|{size}"
        if "ply" in norm_key(prof):
            m["cut_txt"] = f"{canonical_panel(prof)} {size}"
        else:
            m["cut_txt"] = f"{panel_label(prof)} {size}"
    else:
        length = m["length"]
        if length <= 0:
            length = math.dist(m["p"][:3], m["p"][3:])
        m["cut_key"] = f"{norm_key(m['prof'])}|{num_txt(length)}"
        m["cut_txt"] = f"{m['prof']} x {num_txt(length)}"


def load_members(path: Path) -> list[dict]:
    with open(path, newline="", encoding="utf-8-sig") as fh:
        rows = list(csv.DictReader(fh))
    members = []
    for r in rows:
        grp = (r.get("Group") or "").strip()
        p = [float(r[k] or 0) for k in ("X1", "Y1", "Z1", "X2", "Y2", "Z2")]
        m = {
            "id": (r.get("MemberID") or "").strip(),
            "grp": grp,
            "prof": (r.get("ProfileKey") or "").strip(),
            "p": p,
            "thick": float(r.get("ThickIn") or 0),
            "face": float(r.get("FaceIn") or 0),
            "thick_ax": (r.get("ThickAxis") or "").strip(),
            "length": float(r.get("Length") or 0),
            "is_panel": grp.lower().startswith("panel"),
            "is_notch": grp.lower() == "notch",
            "notch_target": (r.get("SpliceID") or "").strip(),
            "built": BUILT_NONE,
        }
        set_cut_info(m)
        members.append(m)
    apply_notched_cut_keys(members)
    return members


def exp_groups(members: list[dict], skip_notch: bool = True) -> dict[str, int]:
    """Expected cut-list groups. skip_notch is the T.4 rule (also drops an empty cut key)."""
    qty: dict[str, int] = {}
    for m in members:
        if skip_notch and (m["is_notch"] or not m["cut_key"]):
            continue
        if m.get("built", BUILT_NONE) == BUILT_STRUCT:
            continue
        key = m["cut_key"]
        qty[key] = qty.get(key, 0) + 1
    return qty


def notch_targets(members: list[dict]) -> set[str]:
    return {m["notch_target"] for m in members if m["is_notch"] and m["notch_target"]}


def struct_plan(members: list[dict]) -> list[tuple[str, list[str], bool]]:
    """(group key, drawn member ids, sketch opened). An empty draw does not open a sketch."""
    targets = notch_targets(members)
    groups: dict[str, list[dict]] = {}
    for m in members:
        if m["is_notch"]:
            continue
        if m["is_panel"]:
            key = "|panel|"
        else:
            key = f"{norm_key(m['prof'])}|{run_axis(m['p'])}|{(m['thick_ax'] or ' ')[:1]}"
        groups.setdefault(key, []).append(m)
    plan = []
    for key, ms in groups.items():
        if key == "|panel|" or "|D|" in key:
            continue
        draw = [m["id"] for m in ms if m["id"] not in targets]
        plan.append((key, draw, bool(draw)))
    return plan


def orphan_counts_failure(built: int, notch_ok: bool, fail_counted: bool) -> bool:
    """True when the orphan pass should increment gNotchFail."""
    if built == BUILT_BOX and notch_ok:
        return False
    return not fail_counted


def notch_cut_ok(err: int, n_bodies: int, vol_before: float, vol_after: float, tool_vol: float,
                 tol: float = NOTCH_VOL_TOL) -> bool:
    if err != 0 or n_bodies != 1:
        return False
    if vol_before < 0 or vol_after < 0 or tool_vol < 0:
        return False
    drop = vol_before - vol_after
    return drop > tol and drop <= tool_vol + tol


def notch_tool(face: float, thick: float, z_center: float, y0: float, y1: float):
    """Open-face oversize: width grows both ways, bottom drops, top and Y extent stay."""
    z = z_center - NOTCH_OVERSIZE / 2.0
    thick2 = thick + NOTCH_OVERSIZE
    face2 = face + 2.0 * NOTCH_OVERSIZE
    bottom = z - thick2 / 2.0
    top = z + thick2 / 2.0
    return {
        "face": face2, "thick": thick2, "z": z, "bottom": bottom, "top": top, "y0": y0, "y1": y1,
    }


def has_abs_addr(refers: str, addr: str) -> bool:
    """True when RefersTo contains addr and the next character is not another digit."""
    u = refers.lower().replace(" ", "")
    addr = addr.lower()
    n = len(addr)
    p = u.find(addr)
    while p >= 0:
        end = p + n
        if end >= len(u):
            return True
        ch = u[end]
        if ch < "0" or ch > "9":
            return True
        p = u.find(addr, p + 1)
    return False


def sheath_value(raw: str, stocked: tuple[str, ...] = STOCKED_SHEETS):
    """Listed option, alias, or stocked sheet. None means reject (caller uses the OSB default)."""
    if str(raw).strip() == "":
        return "OSB 7/16"
    u = str(raw).lower().replace(" ", "")
    if u in ("(none)", "none", "-", "n/a"):
        return ""
    canon = canonical_sheet(raw)
    for item in SHORT_SHEATH:
        if item.lower().replace(" ", "") == "(none)":
            continue
        if norm_key(canonical_sheet(item)) == norm_key(canon) or norm_key(item) == norm_key(raw):
            return canonical_sheet(item)
    if canon.lower() in {canonical_sheet(s).lower() for s in stocked}:
        return canon
    return None


def tbd_note(rows: list[tuple[str, float, str]]) -> str:
    """rows are (sku, qty, extended). Only qty > 0 and extended 'TBD' are named."""
    seen: list[str] = []
    for name, qty, extended in rows:
        if str(extended).strip().upper() == "TBD" and qty > 0:
            nm = canonical_sheet(name)
            if nm and nm not in seen:
                seen.append(nm)
    if not seen:
        return ""
    return f"this job's total excludes {len(seen)} TBD item(s): {', '.join(seen)}"


def csv_to_sw(x: float, y: float, z: float) -> tuple[float, float, float]:
    """CSV (x length, y width, z up) -> SolidWorks (x length, y up, z = -width)."""
    return (x, z, -y)


def _unit(v: list[float]) -> float:
    n = math.sqrt(v[0] * v[0] + v[1] * v[1] + v[2] * v[2])
    if n > 1e-7:
        v[0] /= n
        v[1] /= n
        v[2] /= n
    return n


def _cross(a: list[float], b: list[float]) -> list[float]:
    return [
        a[1] * b[2] - a[2] * b[1],
        a[2] * b[0] - a[0] * b[2],
        a[0] * b[1] - a[1] * b[0],
    ]


def _csv_to_sw_vec(v: list[float]) -> None:
    t = v[1]
    v[1] = v[2]
    v[2] = -t


def member_body_frame(is_panel: bool, x1: float, y1: float, z1: float,
                      x2: float, y2: float, z2: float,
                      face_in: float, thick_in: float, thick_axis: str):
    """Match ExportCrateWeldment.bas MemberBody frame (origin o, axes e1/e2/e3, sizes sz) in SW inches."""
    p1 = [x1, y1, z1]
    p2 = [x2, y2, z2]
    ta = "XYZ".find((thick_axis or " ")[:1].upper())

    if is_panel:
        if ta < 0:
            ta = min(range(3), key=lambda i: abs(p2[i] - p1[i]))
        ext = [abs(p2[i] - p1[i]) for i in range(3)]
        o = [min(p1[i], p2[i]) for i in range(3)]
        for i in range(3):
            if i == ta:
                ext[i] = thick_in
                o[i] = (p1[i] + p2[i]) / 2.0 - thick_in / 2.0
        if any(e <= 1e-4 for e in ext):
            return None
        e1, e2, e3 = [1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]
        sz = ext
    else:
        e1 = [p2[i] - p1[i] for i in range(3)]
        length = _unit(e1)
        if length < 1e-4 or face_in <= 0 or thick_in <= 0:
            return None
        if ta < 0:
            ta = 2
        e3 = [0.0, 0.0, 0.0]
        e3[ta] = 1.0
        if abs(e1[ta]) > 0.999:
            e3 = [0.0, 0.0, 0.0]
            e3[1 if ta == 0 else 0] = 1.0
        dot = sum(e3[i] * e1[i] for i in range(3))
        e3 = [e3[i] - dot * e1[i] for i in range(3)]
        _unit(e3)
        e2 = _cross(e3, e1)
        run_len = math.sqrt((x2 - x1) ** 2 + (y2 - y1) ** 2 + (z2 - z1) ** 2)
        o = [p1[i] - e2[i] * face_in / 2.0 - e3[i] * thick_in / 2.0 for i in range(3)]
        sz = [run_len, face_in, thick_in]

    for vec in (e1, e2, e3, o):
        _csv_to_sw_vec(vec)
    return o, e1, e2, e3, sz


def member_sw_corners(m: dict) -> list[tuple[float, float, float]]:
    """Eight axis-aligned box corners in SolidWorks inches (MemberBody transform)."""
    p = m["p"]
    frame = member_body_frame(m["is_panel"], p[0], p[1], p[2], p[3], p[4], p[5],
                              m["face"], m["thick"], m["thick_ax"])
    if not frame:
        return []
    o, e1, e2, e3, sz = frame
    corners = []
    for u in (0.0, sz[0]):
        for v in (0.0, sz[1]):
            for w in (0.0, sz[2]):
                corners.append(tuple(o[i] + u * e1[i] + v * e2[i] + w * e3[i] for i in range(3)))
    return corners


def _grp(m: dict) -> str:
    return (m.get("grp") or "").strip().lower()


def _is_base(m: dict) -> bool:
    g = _grp(m)
    return g.startswith(("skid", "stringer", "deck"))


def _is_wall(m: dict) -> bool:
    g = _grp(m)
    return g.startswith(("side", "end", "panelside", "panelend"))


def _is_lid(m: dict) -> bool:
    g = _grp(m)
    return g.startswith(("lid", "panellid", "lidjoist", "lidcleat", "lidcross"))


def sw_upright_summary(members: list[dict], od_l: float, od_w: float, od_h: float,
                       tol: float = 0.01) -> dict:
    """Check SW Y-up placement against OD length/width/height. Returns pass flags and detail strings."""
    bodies = [m for m in members if not m["is_notch"]]
    all_corners: list[tuple[float, float, float]] = []
    by_id: dict[str, list[tuple[float, float, float]]] = {}
    for m in bodies:
        cs = member_sw_corners(m)
        all_corners.extend(cs)
        by_id[m["id"]] = cs
    if not all_corners:
        return {"ok": False, "detail": "no member corners"}

    xs = [c[0] for c in all_corners]
    ys = [c[1] for c in all_corners]
    zs = [c[2] for c in all_corners]
    x_ext, y_ext, z_ext = max(xs) - min(xs), max(ys) - min(ys), max(zs) - min(zs)
    y_min, z_min, z_max = min(ys), min(zs), max(zs)

    checks: list[tuple[str, bool, str]] = []
    checks.append(("SW-Y extent = OD height", abs(y_ext - od_h) <= tol, f"{y_ext:g} vs {od_h:g}"))
    checks.append(("SW-X extent = OD length", abs(x_ext - od_l) <= tol, f"{x_ext:g} vs {od_l:g}"))
    checks.append(("SW-Z extent = OD width", abs(z_ext - od_w) <= tol, f"{z_ext:g} vs {od_w:g}"))
    checks.append(("min SW-Y = 0 (base on Top Plane)", abs(y_min) <= tol, f"min Y {y_min:g}"))
    checks.append(("SW-Z in [-W, 0]", abs(z_min + od_w) <= tol and abs(z_max) <= tol,
                   f"Z {z_min:g}..{z_max:g}, want -{od_w:g}..0"))

    deck_top = max((max(c[1] for c in by_id[m["id"]]) for m in bodies if _grp(m).startswith("deck")), default=None)
    if deck_top is None:
        deck_top = max((max(c[1] for c in by_id[m["id"]]) for m in bodies if _is_base(m)), default=0.0)

    base_bad = []
    for m in bodies:
        if not _is_base(m):
            continue
        cs = by_id[m["id"]]
        my = [c[1] for c in cs]
        mx = [c[0] for c in cs]
        mz = [c[2] for c in cs]
        if min(my) < -tol or max(my) > deck_top + tol:
            base_bad.append(f"{m['id']} Y {min(my):g}..{max(my):g} deck {deck_top:g}")
        if min(mx) < -tol or max(mx) > od_l + tol or min(mz) < -od_w - tol or max(mz) > tol:
            base_bad.append(f"{m['id']} footprint X {min(mx):g}..{max(mx):g} Z {min(mz):g}..{max(mz):g}")
    checks.append(("Base bodies on floor inside footprint", not base_bad, "; ".join(base_bad[:4]) or "ok"))

    skid_tops = [max(c[1] for c in by_id[m["id"]]) for m in bodies if _grp(m).startswith("skid")]
    wall_bottoms = [min(c[1] for c in by_id[m["id"]]) for m in bodies if _is_wall(m)]
    lid_bottoms = [min(c[1] for c in by_id[m["id"]]) for m in bodies if _is_lid(m)]
    wall_tops = [max(c[1] for c in by_id[m["id"]]) for m in bodies if _is_wall(m)]
    if skid_tops and wall_bottoms:
        st = max(skid_tops)
        wb = min(wall_bottoms)
        checks.append(("Skid top <= wall bottom", st <= wb + tol, f"skid {st:g} wall bottom {wb:g}"))
    if skid_tops and lid_bottoms:
        st = max(skid_tops)
        lb = min(lid_bottoms)
        checks.append(("Skid top <= lid bottom", st <= lb + tol, f"skid {st:g} lid bottom {lb:g}"))
    if wall_tops and lid_bottoms:
        wt = max(wall_tops)
        lb = min(lid_bottoms)
        checks.append(("Lid bottom >= wall top - 0.001", lb >= wt - 0.001 - tol,
                       f"lid bottom {lb:g} wall top {wt:g}"))

    lid_bottom = min(lid_bottoms) if lid_bottoms else None
    if deck_top is not None and lid_bottom is not None:
        checks.append(("Deck top < lid bottom", deck_top < lid_bottom - tol,
                       f"deck {deck_top:g} lid {lid_bottom:g}"))

    def _centroid(ms, pred):
        pts = []
        for m in bodies:
            if pred(m):
                cs = by_id[m["id"]]
                pts.append(tuple(sum(c[i] for c in cs) / len(cs) for i in range(3)))
        if not pts:
            return None
        return tuple(sum(p[i] for p in pts) / len(pts) for i in range(3))

    c_base = _centroid(bodies, _is_base)
    c_wall = _centroid(bodies, _is_wall)
    c_lid = _centroid(bodies, _is_lid)
    if c_base and c_wall and c_lid:
        checks.append(("Base Y < wall Y < lid Y (centroids)",
                       c_base[1] < c_wall[1] < c_lid[1],
                       f"base {c_base[1]:g} wall {c_wall[1]:g} lid {c_lid[1]:g}"))

    ok = all(c[1] for c in checks)
    failed = [f"{n} ({d})" for n, passed, d in checks if not passed]
    return {"ok": ok, "checks": checks, "detail": "; ".join(failed[:6])}
