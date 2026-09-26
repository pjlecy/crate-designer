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
