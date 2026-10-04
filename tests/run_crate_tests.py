"""Crate Designer regression harness.

Opens a temporary COPY of the Rev T workbook (the original is never saved), runs
Generate silently for every row of tests/cases.csv, measures the result from the
sheets and from the copy's Exports/sw_placement.csv, and writes
tests/results/<timestamp>.md with a PASS/FAIL table. The temporary copy is left in
%TEMP% (files are never deleted).

Usage: python tests/run_crate_tests.py [workbook.xlsm] [--only regex]
Exit code 0 = all PASS, 1 = at least one FAIL.
"""
from __future__ import annotations

import csv
import hashlib
import re
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))
from crate_checks import (DES, cut_list_boards, error_cells, fmt_boards, num, panel_nest,  # noqa: E402
                          purchase_boards, read_placement, total)
from pack4_checks import lumber_lines, panel_lines  # noqa: E402
from pack5_checks import (count_checks, cut_checks, group_checks, house_geometry, house_splice_checks,  # noqa: E402
                          hw_checks, panel_bom_checks, reference_positions, structure_checks, t10_checks)
from sw_macro_port import csv_to_sw, load_members, member_sw_corners, sw_upright_summary  # noqa: E402
from xl_safe import excel_app, export_modules, run_macro as _run_macro_raw  # noqa: E402

# Rev AB: CutRound (1/4 in rounding) is on in the shipped workbook. The legacy cases below were written for the
# unrounded geometry, so every SetTestInputOverrides call starts with "CutRound=" (off) unless the spec sets
# CutRound itself (later keys win). The Rev AB cases set CutRound=0.25 explicitly.
LEGACY_ROUND_OFF = False


def run_macro(xl, name, *args, **kw):
    if name == "SetTestInputOverrides" and LEGACY_ROUND_OFF:
        spec = str(args[0] if args else "")
        args = (";".join(p for p in ("CutRound=", spec) if p),) + tuple(args[1:])
    if name == "SetTestInputOverrides" and REV_ORDER.get(REV, 0) >= REV_ORDER["AD"]:
        # Rev AD: the generic house-style cases run with deck snapping, load sizing and the cost-optimal lumber nest off
        # (NestStockLens=off = Rev AC next-fit) and without the Rev AD 16 ft stock rows; the rev AD cases turn them on.
        spec = str(args[0] if args else "")
        args = (";".join(p for p in ("SnapTol=;LoadSizing=;NestStockLens=off", spec) if p),) + tuple(args[1:])
    return _run_macro_raw(xl, name, *args, **kw)

sys.path.insert(0, str(HERE / "build"))
import rev_scan  # noqa: E402
import sync_vba  # noqa: E402

OLD_REVS = ROOT / "_archive" / "old_revs"
DEFAULT_WB = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAD.xlsm"
REV = "AD"
REV_ORDER = {"W": 23, "X": 24, "Y": 25, "Z": 26, "AA": 27, "AB": 28, "AC": 29, "AD": 30, "AE": 31, "AF": 32}


def rev_workbook(filename: str) -> Path:
    archived = OLD_REVS / filename
    return archived if archived.exists() else ROOT / filename


def workbook_rev(path: Path) -> str:
    m = re.search(r"Calculator_Rev([A-Z]{1,2})(?:_|\.|$)", path.stem, re.I)
    return (m.group(1).upper() if m else "U")


def rev_at_least(letter: str) -> bool:
    return REV_ORDER.get(REV, 0) >= REV_ORDER.get(letter.upper(), 0)
FIXTURES = HERE / "fixtures"
INPUTS = ["K2", "M2", "K3", "M3", "N4", "N5", "D3", "M10", "K11", "M11"]
BASE = {"K2": 48, "M2": 40, "K3": 36, "M3": 0, "N4": "OSB 7/16", "N5": "OSB 7/16", "D3": 0.125, "M10": "No",
        "K11": None, "M11": 0}
SHEET_DV = ("N4", "N5")
TOL = 0.01

# RETIRED (pack 5) harness checks, kept in pack4_checks.py for history and no longer called:
RETIRED = [
    ("pack4_checks.sheathing_checks", "wall lap over the base / GroundClear: house-style side sheathing bears on the skids "
                                      "and end sheathing on the stringers (pack5_checks.structure_checks)"),
    ("pack4_checks.splice_checks", "2 scabs per splice and 4x4-skid / top-deck / rail layers of the old frame; replaced by "
                                   "pack5_checks.house_splice_checks (plies, over-support joints, 1 scab on sheathed frames)"),
    ("pack4_checks.lam_checks", "laminated 2x4 skid layers (LamLayerProf retired; skids are 2x6 plies)"),
    ("pack4_checks.hardware_checks 'Nails' row", "BaseNailSpacing retired; sheathing fasteners use FastType / FastSpacing"),
    ("crate_checks.placement_geometry", "clear box from 4x4 skid / header / lid-brace groups; replaced by pack5_checks.house_geometry"),
    ("K4 / K5 / K6 / K7 dropdowns", "stringer / deck / floor-sheet inputs retired; K4:M7 are house-style outputs"),
    ("exp_lines / exp_walls / exp_lam columns", "old 4x4 / 1x4 / 2x3 BOM lines and wall-lap panels"),
]
HOUSE_DEFAULTS = {"SkidBuild": "2-ply 2x6", "ForkHMin": None, "ForkGapMin": None, "PSkidMax": 27.25, "SStrMax": 12.8125,
                  "SVertMax": 53, "HRailMax": 29, "SLidMax": 56.125, "SLidShortMax": 28, "DeckGapMin": 0.1,
                  "DeckGapMax": None, "DeckFit": 0, "DiagBracing": "No", "StackLid": "No", "LidJoistMaxSp": None,
                  "TierWA": None, "TierWB": None, "TierWC": None, "TierTB": None, "TierTC": None, "FastType": None,
                  "FastSpacing": None, "SpeciesGrade": None, "NotchWidth": 9, "NotchDepth": 1.5}
HOUSE_DEFAULTS_Z = dict(HOUSE_DEFAULTS, ForkHMin=3)
DESIGN_RULE_DEFAULTS = {"PanelSpanMax": 24, "ForkTineW": 6, "ForkTineClear": 1, "ForkSpreadMax": 42,
                        "FourWayOver": 72, "TipRatioMax": 1.5, "LidFb": 875, "LumberPcf": 35, "SheathPsf": 1.4,
                        "DoNotStack": None}
HOUSE_LOCKED = {"SkidBuild"}  # greyed in Rev U; kept for old jobs
HOUSE_LISTS = {"DiagBracing": ("No", "Yes"), "StackLid": ("No", "Yes")}
OPTION_LISTS = {
    "opt_Skid": ("2x6 stacked flat x2", "2x6 on edge", "4x4", "4x6 flat", "4x6 on edge", "6x6", "2x6 stacked flat x3"),
    "opt_StrProf": ("2x6", "2x4", "2x8"), "opt_StrOrient": ("flat", "on edge"),
    "opt_Deck": ("2x6 boards", "2x4 boards", "2x8 boards", "Plywood 3/4 solid", "Plywood 1/2 solid"),
    "opt_WallFrame": ("2x4 flat", "2x4 on edge", "2x6 flat"), "opt_LidCleat": ("2x4", "2x6"),
    "opt_ForkEntry": ("2-way", "4-way"),
}
OPTION_CELLS = {"opt_Skid": "AF64", "opt_StrProf": "AF66", "opt_StrOrient": "AF68", "opt_Deck": "AF70",
                "opt_WallFrame": "AF74", "opt_LidCleat": "AF78", "opt_ForkEntry": "AF80"}
RETIRED_INPUTS = ("K4", "M4", "K5", "M5", "K6", "M6", "K7", "K10")


class Case:
    def __init__(self, name: str):
        self.name = name
        self.checks: list[tuple[str, bool, str]] = []

    def check(self, label: str, ok: bool, detail: str = "") -> None:
        self.checks.append((label, bool(ok), detail))

    @property
    def ok(self) -> bool:
        return all(c[1] for c in self.checks)


def g(v) -> str:
    if isinstance(v, float):
        return f"{v:g}"
    if isinstance(v, tuple):
        return " x ".join(g(x) for x in v)
    return str(v)


def load_cases(rev: str = REV) -> list[dict]:
    """Rows of cases.csv; rows whose case starts with '#' are comments (hand calculations)."""
    with open(HERE / "cases.csv", newline="", encoding="utf-8-sig") as fh:
        rows = [r for r in csv.DictReader(fh) if (r.get("case") or "").strip() and not r["case"].lstrip().startswith("#")]
    out = []
    for r in rows:
        want = (r.get("revs") or "").strip().upper()
        if want and not _rev_matches(rev, want):
            continue
        out.append(r)
    return out


def _rev_matches(rev: str, want: str) -> bool:
    """revs column: comma list of letters, or '<AC' / '>=AC' (by REV_ORDER; letters before W count as older)."""
    for tok in (x.strip() for x in want.split(",")):
        if tok.startswith(">="):
            if REV_ORDER.get(rev, 0) >= REV_ORDER.get(tok[2:], 99):
                return True
        elif tok.startswith("<"):
            if REV_ORDER.get(rev, 0) < REV_ORDER.get(tok[1:], 99):
                return True
        elif tok == rev:
            return True
    return False


def export_bodies(rows: list[dict]) -> list[dict]:
    return [m for m in rows if m.get("group") != "notch"]


def compare_csv_to_revt(xl, vals: dict, revu_csv: Path) -> tuple[bool, str]:
    """Generate the same inputs on a throwaway RevT copy and compare placement CSVs (notch rows excluded)."""
    revt = rev_workbook("Lumber_Efficiency_Designer_Calculator_RevT.xlsm")
    tmp = Path(tempfile.mkdtemp(prefix="revt_csv_"))
    shutil.copy2(revt, tmp / revt.name)
    tcsv = tmp / "Exports" / "sw_placement.csv"
    tcsv.parent.mkdir(parents=True, exist_ok=True)
    wb = xl.Workbooks.Open(str(tmp / revt.name), UpdateLinks=0)
    try:
        ws = wb.Worksheets(DES)
        set_inputs(xl, ws, vals)
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
    finally:
        wb.Close(False)
    if not revu_csv.exists() or not tcsv.exists():
        return False, f"RevU {revu_csv.exists()} RevT {tcsv.exists()}"
    ub, tb = revu_csv.read_bytes(), tcsv.read_bytes()
    if ub == tb:
        return True, f"{len(tb)} bytes identical"
    u = revu_csv.read_text(encoding="utf-8-sig", errors="replace").splitlines()
    if rev_at_least("AB"):  # Rev AB adds column 17 (Color); compare the RevT columns only
        u = [ln[:ln.rfind(",")] if ln.count(",") == 16 else ln for ln in u]
        t = tcsv.read_text(encoding="utf-8-sig", errors="replace").splitlines()
        if u == t:
            return True, f"{len(t)} lines identical (RevT columns; Rev AB Color column ignored)"
    t = tcsv.read_text(encoding="utf-8-sig", errors="replace").splitlines()
    for i, (a, b) in enumerate(zip(u, t)):
        if a != b:
            return False, f"line {i + 1}: RevU {a[:80]} vs RevT {b[:80]}"
    return False, f"line count {len(u)} vs {len(t)}"


def apply_cells(ws, spec: str) -> None:
    for part in (spec or "").split(";"):
        if "=" not in part:
            continue
        k, v = part.split("=", 1)
        k, v = k.strip(), v.strip()
        if k in OPTION_CELLS:
            ws.Range(OPTION_CELLS[k]).Value = v
        elif k in ("N4", "N5"):
            ws.Range(k).Value = v
        else:
            ws.Range(k).Value = num(v) if num(v) is not None else v


def parse_overrides(spec: str) -> dict:
    out = {}
    for part in (spec or "").split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            out[k.strip()] = num(v.strip()) if num(v.strip()) is not None else v.strip()
    return out


def parse_pairs(spec: str) -> dict:
    """'side 52.5x43.5; end 43x43.5' -> {'side': '52.5x43.5', 'end': '43x43.5'}"""
    out = {}
    for part in (spec or "").split(";"):
        part = part.strip()
        if part:
            k, _, v = part.partition(" ")
            out[k.strip().lower()] = v.strip()
    return out


def dims(text: str) -> tuple:
    return tuple(float(x) for x in text.lower().split("x"))


SHOP_CELLS = {"GroundClear": "$AH$14", "BaseNailSpacing": "$AH$15", "ScabLenFactor": "$AH$16", "GussetThick": "$AH$17",
              "SpliceFastPerSide": "$AH$18", "SpliceFastType": "$AH$19", "SpliceKeepOut": "$AH$20",
              "SpliceStagger": "$AH$21", "LiftPoints": "$AH$22", "LamLayerProf": "$AH$23"}


def case_inputs(row: dict) -> dict:
    vals = dict(BASE)
    for k in INPUTS:
        raw = (row.get(k) or "").strip()
        if raw == "":
            continue
        if raw == "-":
            vals[k] = None
            continue
        n = num(raw)
        vals[k] = n if n is not None and not re.fullmatch(r"\d+x\d+", raw) else raw
    return vals


def set_inputs(xl, ws, vals: dict) -> None:
    ws.Unprotect("")
    xl.EnableEvents = False
    try:
        for addr, v in vals.items():
            ws.Range(addr).Value = "" if v is None else v
    finally:
        xl.EnableEvents = True


def designer_bom(ws) -> list[tuple]:
    rows = ws.Range("B13:E42").Value
    return [tuple(r) for r in rows if any(x not in (None, "") for x in r)]


def board_checks(c: Case, wb, ws) -> None:
    cb, pb = cut_list_boards(wb), purchase_boards(wb)
    e6 = num(ws.Range("E6").Value) or 0
    c.check("Cut List boards = Designer E6 = Purchase", total(cb) == e6 == total(pb),
            f"Cut List {total(cb)}, E6 {g(e6)}, Purchase {total(pb)}")
    c.check("Cut List stock lengths = Purchase", cb == pb, fmt_boards(cb) if cb == pb else
            f"Cut List [{fmt_boards(cb)}] vs Purchase [{fmt_boards(pb)}]")
    eff = num(ws.Range("I6").Value)
    waste = None if eff is None else round((1 - eff) * 100, 2)
    c.check("Lumber waste % between 0 and 100", waste is not None and 0 <= waste <= 100 and (num(ws.Range("G6").Value) or 0) >= 0,
            f"{waste}% ({ws.Range('G6').Text} in)")


def panel_checks(c: Case, wb, ws) -> None:
    pn = panel_nest(wb)
    status = str(ws.Range("P7").Value or "")
    c.check("Panel nest ran", status.startswith("Nest OK"), status)
    c.check("No panel piece past the sheet edge", pn["overhang"] <= 1e-6 and pn["kerf_violations"] == 0,
            f"{pn['sheets']} sheet(s), {pn['pieces']} piece(s), overhang {pn['overhang']}, kerf overlaps {pn['kerf_violations']}")


def generate_case(xl, wb, csv_path: Path, row: dict) -> Case:
    c = Case(row["case"])
    ws = wb.Worksheets(DES)
    vals = case_inputs(row)
    gap = vals["M3"] or 0
    expect = {e.strip() for e in (row.get("expect") or "").split(";") if e.strip()}
    ov_spec = (row.get("overrides") or "").strip()
    if rev_at_least("Z") and "PanelSpanMax" not in ov_spec and not row["case"].lower().startswith("revz"):
        ov_spec = ";".join(p for p in (ov_spec, "PanelSpanMax=") if p)
    ov = parse_overrides(ov_spec)
    set_inputs(xl, ws, vals)
    apply_cells(ws, row.get("cells") or "")
    run_macro(xl, "SetTestInputOverrides", ov_spec)
    try:
        return _generate_case(xl, wb, ws, csv_path, row, c, vals, expect, {**ov, "_gap": gap})
    finally:
        run_macro(xl, "SetTestInputOverrides", "")
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""


def _generate_case(xl, wb, ws, csv_path: Path, row: dict, c: Case, vals: dict, expect: set, ov: dict) -> Case:

    if "input_error" in expect:
        before = designer_bom(ws)
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        c.check("Invalid input rejected with a message", t10.startswith("INPUT ERROR"), t10)
        c.check("Old BOM cleared (no stale rows look current)", not designer_bom(ws), f"{len(designer_bom(ws))} line(s) left, had {len(before)}")
        return c

    before = (designer_bom(ws), [r for r in panel_lines(ws)])
    run_macro(xl, "GenerateCrate", True)
    xl.Calculate()
    t10 = str(ws.Range("T10").Value or "")

    if "design_fail" in expect:
        c.check("Design rule failure reported (T10 DESIGN FAIL)", t10.startswith("DESIGN FAIL"), t10[:180])
        c.check("Old BOM cleared (lumber and panels)", not designer_bom(ws) and not list(panel_lines(ws)),
                f"{len(designer_bom(ws))} lumber / {len(list(panel_lines(ws)))} panel line(s) left, had {len(before[0])} / {len(before[1])}")
        p10 = str(ws.Range("P10").Value or "")
        c.check("Outside cell P10 says DESIGN FAIL", p10.startswith("DESIGN FAIL"), p10)
        reason = str(run_macro(xl, "ExportStaleReason") or "")
        c.check("SW export marked stale (design failed)", "design failed" in reason, reason)
        t10_checks(c, t10, row.get("exp_t10") or "")
        return c

    c.check("Generate ran (no INPUT ERROR, no DESIGN FAIL)", not t10.startswith(("INPUT ERROR", "DESIGN FAIL")) and bool(designer_bom(ws)),
            t10[:160])

    L, W, H, gap = vals["K2"], vals["M2"], vals["K3"], vals["M3"] or 0
    top_gap = vals["K11"] if vals["K11"] is not None else gap
    cushion = vals["M11"] or 0
    entered = (L, W, H)
    L, W, H = expected_orientation(L, W, H, str(vals.get("M10") or "").lower() == "yes")
    Lx, Wy = max(L, W), min(L, W)
    has_walls = "pallet" not in expect and str(vals.get("N4") or "") != "(none)"
    has_lid = "pallet" not in expect and str(vals.get("N5") or "") != "(none)"

    rows = read_placement(csv_path) if csv_path.exists() else []
    bodies = export_bodies(rows)
    geo = house_geometry(bodies)
    c.check("sw_placement.csv rows all nonzero size", rows and not geo.get("zero_size_rows"),
            f"{len(rows)} member(s), zero-size {geo.get('zero_size_rows')}")

    if "pallet" in expect:
        walls = [m["MemberID"] for m in rows if m["group"] not in ("skid", "stringer", "deck", "deckfiller")]
        c.check("Pallet: skids, stringers and deck only (no walls, no lid)", not walls, ", ".join(walls)[:120])
    elif "deck_ply" in expect:
        c.check("Clear inside (plywood deck layout)", True, "skipped for solid plywood deck")
    else:
        need = (Lx + 2 * gap, Wy + 2 * gap, H + top_gap + cushion)
        got = geo.get("clear")
        exact = got is not None and all(abs(a - b) <= TOL for a, b in zip(got, need))
        c.check("Clear inside = product + 2 x gap, long side on X (height + top gap + cushion)", exact,
                f"clear {g(got) if got else 'not measured'} vs {g(need)}")
        if "laydown" in expect:
            c.check("Lay-down reorients the part (expected size computed by the test)", exact and (L, W, H) != entered,
                    f"entered {g(entered)} -> {g((L, W, H))}")
        sheet = tuple(num(ws.Range(a).Value) for a in ("Q11", "R11", "S11"))
        c.check("Designer clear box Q11:S11 = measured layout", got is not None and all(abs((a or 0) - b) <= TOL for a, b in zip(sheet, got)),
                f"Designer {g(sheet)}")
        c.check("Nothing intrudes into the clear box", got is not None and not geo.get("intrusions"),
                ", ".join(geo.get("intrusions") or [])[:120])
    structure_checks(c, bodies, geo, has_walls, has_lid)
    if "ref_positions" in expect:
        reference_positions(c, bodies)
    if "filler" in expect:
        filler_check(c, ws, bodies, ov)

    has_splice = "needs a splice" in t10
    c.check("Splice warning" if "splice" in expect else "No false splice warning",
            has_splice == ("splice" in expect), re.search(r"[^|]*needs a splice", t10).group(0).strip() if has_splice else "")
    hw_checks(c, ws, parse_pairs(row.get("exp_hw")))
    exp_n = num(row.get("exp_splices"))
    if exp_n is not None:
        house_splice_checks(c, bodies, ws, ov, has_walls, exp_n, parse_pairs(row.get("exp_joints")))
    if exp_n is not None or "longer_stock" in expect:
        want = "longer_stock" in expect
        lines = [r[0] for r in lumber_lines(ws) if "[needs longer stock]" in str(r[0])]
        c.check("'Needs longer stock' flagged" if want else "No 'needs longer stock' line",
                (bool(lines) and "needs longer stock" in t10) if want else not lines,
                f"{len(lines)} line(s): {', '.join(lines)[:120]}" if lines else "")

    cut_checks(c, ws, (row.get("exp_cuts") or "").strip())
    ep = (row.get("exp_panels") or "").strip()
    if ep == "-":
        c.check("No panel lines", not panel_lines(ws), f"{len(panel_lines(ws))} line(s)")
    else:
        panel_bom_checks(c, ws, ep)
    count_checks(c, ws, row.get("exp_counts") or "", REV)
    group_checks(c, bodies, row.get("exp_groups") or "")
    if "notch_rows" in expect:
        notches = [m for m in rows if m.get("group") == "notch"]
        want = num(row.get("exp_notches"))
        c.check("CSV has notch rows for solid-skid 4-way", want is not None and len(notches) == want
                and all(m.get("SpliceID") for m in notches),
                f"{len(notches)} notch row(s), targets {[m.get('SpliceID') for m in notches][:8]}")
    t10_checks(c, t10, row.get("exp_t10") or "", [str(r[0]) for r in lumber_lines(ws)])
    epc = num(row.get("exp_pieces"))
    if epc is not None:
        pcs = (num(ws.Range("C6").Value) or 0) + (num(ws.Range("P6").Value) or 0)
        c.check("Pieces (lumber C6 + panels P6) = hand calc = SW bodies", pcs == epc and len(bodies) == epc,
                f"C6 {ws.Range('C6').Value} + P6 {ws.Range('P6').Value} = {pcs:g}, SW bodies {len(bodies)}, want {epc:g}")
    if "csv_match_revt" in expect:
        ok, detail = compare_csv_to_revt(xl, vals, csv_path)
        c.check("sw_placement.csv matches RevT (default options, no notch rows)", ok, detail)

    board_checks(c, wb, ws)
    kerf_remnant_check(c, wb, vals["D3"] if vals["D3"] is not None else 0.125)
    exceeds_check(c, wb, ws)
    hardcoded_checks(c, wb, ws, geo, row)
    panel_checks(c, wb, ws)
    err = error_cells(wb, 10)
    c.check("No #REF / #NAME / #VALUE (or other error) cells", not err, ", ".join(err))
    return c


def expected_orientation(L, W, H, lay_down: bool) -> tuple:
    """Lay-down rule (README): if the part may lie down, its shortest side goes up - L < H and L <= W swaps
    L and H, else W < H swaps W and H. Pallets (H = 0) never reorient."""
    if not lay_down or not H or H <= 0:
        return L, W, H
    if L < H and L <= W:
        return H, W, L
    if W < H:
        return L, H, W
    return L, W, H


def kerf_remnant_check(c: Case, wb, kerf: float) -> None:
    """Every Cut List board: remnant = stock - sum(cuts) - kerf x (cuts - 1). The Cut List prints the remnant on
    the board header and on the board's last cut only; any remnant shown on a cut must match the running value."""
    cl = wb.Worksheets("Cut List")
    boards = []
    for r in cl.Range("A6:H400").Value:
        if r[0] == "BOARD":
            boards.append({"id": r[1], "stock": num(r[5]) or 0, "final": num(r[7]), "cuts": [], "rems": []})
        elif r[0] == "CUT" and boards:
            boards[-1]["cuts"].append(num(r[4]) or 0)
            boards[-1]["rems"].append(num(r[7]))
    bad = []
    for b in boards:
        for k in range(1, len(b["cuts"]) + 1):
            want = b["stock"] - sum(b["cuts"][:k]) - kerf * (k - 1)
            if b["rems"][k - 1] is not None and abs(b["rems"][k - 1] - want) > 1e-6:
                bad.append(f"{b['id']} after cut {k}: {b['rems'][k - 1]} vs {want:g}")
        want = b["stock"] - sum(b["cuts"]) - kerf * (len(b["cuts"]) - 1)
        if not b["cuts"] or b["final"] is None or abs(b["final"] - want) > 1e-6:
            bad.append(f"{b['id']} remnant {b['final']} vs {want:g} ({len(b['cuts'])} cut(s))")
    c.check(f"Cut List remnants = stock - cuts - kerf {kerf:g} x (cuts - 1)", boards and not bad,
            "; ".join(bad)[:200] or f"{len(boards)} board(s), {sum(len(b['cuts']) for b in boards)} cut(s)")


def active_stock(wb) -> dict:
    out = {}
    for r in wb.Worksheets("Stock Lumber").Range("A5:C103").Value:
        if r[0] and str(r[2]).strip().lower() == "yes" and num(r[1]):
            p = str(r[0]).strip()
            out[p] = max(out.get(p, 0), num(r[1]))
    return out


def exceeds_check(c: Case, wb, ws) -> None:
    """BOM lines longer than the longest active stock (or with no stock) are listed as EXCEEDS, none dropped."""
    stock = active_stock(wb)
    want = set()
    for i, r in enumerate(ws.Range("B13:E42").Value, start=1):
        cut, qty = num(r[2]), num(r[3])
        if r[1] not in (None, "") and cut and cut > 0 and qty and qty > 0 and cut > stock.get(str(r[1]).strip(), 0):
            want.add(i)
    cl = wb.Worksheets("Cut List")
    got = {int(num(r[5])) for r in cl.Range("A6:H400").Value if r[0] == "EXCEEDS"}
    h3 = num(cl.Range("H3").Value)
    c.check("Lines longer than stock listed as EXCEEDS on the Cut List (none dropped)", got == want and h3 == len(want),
            f"EXCEEDS lines {sorted(got)}, expected {sorted(want)}, H3 {h3}")


def hardcoded_checks(c: Case, wb, ws, geo: dict, row: dict) -> None:
    """Hand-calculated expectations from cases.csv (see the # rows there for the math)."""
    eb = (row.get("exp_boards") or "").strip()
    if eb:
        got = fmt_boards(cut_list_boards(wb))
        c.check("Boards = hand calc", got == eb, f"got [{got}]")
    ek = num(row.get("exp_k13"))
    if ek is not None:
        k13 = num(ws.Range("K13").Value)
        c.check("K13 waste % (first line) = hand calc", k13 is not None and abs(k13 - ek) < 5e-5, f"K13 {k13}, want {ek:g}")
    eo = (row.get("exp_outside") or "").strip()
    if eo:
        want = dims(eo)
        meas = geo.get("outside")
        sheet = tuple(num(ws.Range(a).Value) for a in ("Q10", "R10", "S10"))
        ok = meas and all(abs(a - b) <= TOL for a, b in zip(meas, want)) and all(abs((a or 0) - b) <= TOL for a, b in zip(sheet, want))
        c.check("Outside size = hand calc (layout and Designer Q10:S10)", ok, f"layout {g(meas)}, Designer {g(sheet)}, want {g(want)}")
    ee = num(row.get("exp_exceeds"))
    if ee is not None:
        h3 = num(wb.Worksheets("Cut List").Range("H3").Value)
        c.check("Cut List EXCEEDS count = hand calc", h3 == ee, f"H3 {h3}, want {ee:g}")


def filler_check(c: Case, ws, rows: list[dict], ov: dict) -> None:
    """g_max set below the deck gap (rules §1.4): gaps drop to g_min with one ripped filler; the boards and the filler
    cover the clear length exactly, every gap within [g_min, g_max], filler its own BOM line of 1."""
    gmin, gmax = ov.get("DeckGapMin", 0.1), ov.get("DeckGapMax")
    deck = sorted((m["box"][0] for m in rows if m["group"] in ("deck", "deckfiller")))
    ends = [m for m in rows if m["group"] == "panelend"]
    x0 = max(m["box"][0][1] for m in ends if m["box"][0][0] < 10)
    x1 = min(m["box"][0][0] for m in ends if m["box"][0][0] > 10)
    gaps = [b[0] - a[1] for a, b in zip(deck, deck[1:])]
    ok = deck and abs(deck[0][0] - x0) <= TOL and abs(deck[-1][1] - x1) <= TOL and \
        all(gmin - TOL <= gp <= (gmax or 99) + TOL for gp in gaps)
    c.check("Deck + filler cover the clear length, gaps within g_min..g_max", ok,
            f"x {deck[0][0]:g}..{deck[-1][1]:g} vs {x0:g}..{x1:g}, gaps {min(gaps):g}..{max(gaps):g}" if deck else "no deck")
    fl = [r for r in lumber_lines(ws) if str(r[0]).startswith("Deck filler ripped to")]
    c.check("Filler is its own BOM line (qty 1, ripped width in the description)", len(fl) == 1 and num(fl[0][3]) == 1,
            "; ".join(f"{r[0]} x {r[3]}" for r in fl) or "no line")


def stock_rows(wb, sheet: str) -> set[str]:
    sh = wb.Worksheets(sheet)
    hdr = [str(x or "").strip().lower() for x in sh.Range("A4:L4").Value[0]]
    act = next(i for i, h in enumerate(hdr) if h.startswith("active"))
    out = set()
    for r in sh.Range("A5:L104").Value:
        if r[0] not in (None, "") and str(r[act]).strip().lower() == "yes":
            out.add(str(r[0]).strip().lower())
    return out


def dropdown_case(wb) -> Case:
    c = Case("Dropdowns vs stock tables")
    ws = wb.Worksheets(DES)
    lumber, sheets = stock_rows(wb, "Stock Lumber"), stock_rows(wb, "Stock Sheets")
    want_sheets = ("Plywood 1/4", "Plywood 3/8", "Plywood 1/2", "Plywood 5/8", "Plywood 3/4", "OSB 7/16", "OSB 1/2", "(none)")
    for addr in SHEET_DV:
        items = [s.strip() for s in str(ws.Range(addr).Validation.Formula1).split(",")]
        missing = [s for s in items if s.lower() != "(none)" and s.lower() not in sheets]
        c.check(f"{addr} dropdown items all have active stock", not missing,
                ("missing: " + ", ".join(missing)) if missing else ", ".join(items))
        lost = [w for w in want_sheets if w.lower() not in {s.lower() for s in items}]
        c.check(f"{addr} offers the choices the cases use", not lost, ("missing: " + ", ".join(lost)) if lost else ", ".join(want_sheets))
    need = {"2x4", "2x6", "2x8", "4x4", "4x6", "6x6"}
    c.check("Option lumber profiles have active stock", need <= lumber, ", ".join(sorted(need - lumber)) or "ok")
    c.check("Plywood 1/2 and Plywood 3/4 are active stock", {"plywood 1/2", "plywood 3/4", "osb 7/16"} <= sheets,
            ", ".join(sorted({"plywood 1/2", "plywood 3/4", "osb 7/16"} - sheets)))
    aliases = sorted(s for s in sheets if s in {"ply 1/2", "ply 3/4"})
    c.check("PLY 1/2 and PLY 3/4 are not a second stock SKU", not aliases, ", ".join(aliases))
    for name, want in HOUSE_LISTS.items():
        try:
            rng = wb.Names(name).RefersToRange
            items = tuple(s.strip() for s in str(rng.Validation.Formula1).split(","))
        except Exception as e:
            items = (f"no list ({type(e).__name__})",)
        c.check(f"{name} dropdown = {', '.join(want)}", items == want, ", ".join(items))
    for name, want in OPTION_LISTS.items():
        try:
            rng = wb.Names(name).RefersToRange
            items = tuple(s.strip() for s in str(rng.Validation.Formula1).split(","))
        except Exception as e:
            items = (f"no list ({type(e).__name__})",)
        c.check(f"{name} dropdown", items == want, ", ".join(items))
    if REV == "U":
        try:
            sb = wb.Names("SkidBuild").RefersToRange
            c.check("SkidBuild (AH35) greyed and locked", sb.Locked and sb.Interior.Color == 0xF4EFEC,
                    f"locked={sb.Locked} color={sb.Interior.Color}")
        except Exception as e:
            c.check("SkidBuild (AH35) greyed and locked", False, str(e))
    live = []
    for a in RETIRED_INPUTS:
        try:
            live.append(f"{a} DV type {ws.Range(a).Validation.Type}")
        except Exception:
            pass
        if not ws.Range(a).Locked:
            live.append(f"{a} unlocked")
    c.check("Retired inputs K4:K7, M4:M6, K10 have no dropdown and are locked", not live, "; ".join(live))
    return c


def job_roundtrip_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Job save / load round trip")
    ws = wb.Worksheets(DES)
    job = {"AE2": "T-1001", "AE3": "Test Co & Sons", "AE4": 'Pump "A" skid', "AE6": "harness", "AE7": 1250}
    house = {"AH35": "3-ply 2x6", "AH47": "Yes", "AH48": "Yes"}
    vals = dict(BASE, K2=72, M2=30, K3=24, M3=1.5, N4="Plywood 1/2", **house)
    try:
        return _job_roundtrip(c, xl, wb, ws, tmpdir, job, vals)
    finally:
        set_inputs(xl, ws, {"AE7": None, "AH35": "2-ply 2x6", "AH47": "No", "AH48": "No"})
        try:
            run_macro(xl, "ShowSkidBuildSuperseded")
        except Exception:
            pass


def _job_roundtrip(c: Case, xl, wb, ws, tmpdir: Path, job: dict, vals: dict) -> Case:
    set_inputs(xl, ws, {**vals, **job})
    ws.Unprotect("")
    ws.Range("AE5").Value = "2026-09-25"
    path = tmpdir / "job_test.json"
    run_macro(xl, "SaveJobToFile", str(path))
    c.check("Job file written", path.exists(), path.name)
    text = path.read_text(encoding="utf-8-sig") if path.exists() else ""
    c.check("Job file is crate-designer JSON", '"crate-designer-job"' in text, f"{len(text)} bytes")
    set_inputs(xl, ws, {**BASE, **{k: None for k in job}, "AH35": "2-ply 2x6", "AH47": "No", "AH48": "No"})
    ws.Range("AE5").Value = ""
    n = run_macro(xl, "LoadJobFromFile", str(path))
    ws.Unprotect("")
    got = {a: ws.Range(a).Value for a in list(job) + list(vals)}
    want = {**{k: v for k, v in vals.items()}, **job}
    diff = []
    for a in want:
        gv, wv = got[a], want[a]
        if a == "AH35":
            shown = str(gv or "")
            if ("superseded" in shown.lower() and "opt_skid" in shown.lower()) or "retired" in shown.lower():
                continue
            if gv == wv:
                continue
        if gv == wv or (num(gv) is not None and num(wv) is not None and abs(num(gv) - num(wv)) < 1e-9) \
                or (wv in (None, "") and gv in (None, "")):
            continue
        diff.append(f"{a}: {gv!r} != {wv!r}")
    c.check("Loaded values match what was saved", not diff, f"{n} field(s) loaded" if not diff else "; ".join(diff)[:200])
    c.check("Job date restored", str(ws.Range("AE5").Text) == "2026-09-25", ws.Range("AE5").Text)
    c.check("Title shows the job", "T-1001" in str(ws.Range("A1").Text), ws.Range("A1").Text)
    run_macro(xl, "UpdatePrintHeaders")
    hdr = wb.Worksheets("Cut List").PageSetup.LeftHeader
    c.check("Job header carried onto printouts", "T-1001" in hdr, hdr[:120])
    return c


def job_edited_bom_case(xl, wb, tmpdir: Path) -> Case:
    """Generate, hand-edit the BOM (events on, like a user), save the job, clear, load: the edited BOM comes back."""
    c = Case("Job save / load keeps a hand-edited BOM")
    ws = wb.Worksheets(DES)
    set_inputs(xl, ws, BASE)
    run_macro(xl, "GenerateCrate", True)
    ws.Unprotect("")
    xl.EnableEvents = True
    r = 13 + len(designer_bom(ws))
    ws.Range("E14").Value = 9
    ws.Range(f"B{r}:F{r}").Value = ("Manual brace", "2x4", 30.25, 2, "hand added")
    xl.Calculate()
    c.check("Hand edit sets BOM source 'edited'", run_macro(xl, "GetNameText", "BomSource") == "edited",
            str(run_macro(xl, "GetNameText", "BomSource")))
    lum = ws.Range("B13:F42").Value
    pan = ws.Range("O13:T42").Value
    path = tmpdir / "job_edited.json"
    run_macro(xl, "SaveJobToFile", str(path))
    text = path.read_text(encoding="utf-8-sig") if path.exists() else ""
    c.check("Job file stores the BOM and its source", '"bom_source": "edited"' in text and '"L14_qty": 9' in text
            and f'"L{r}_desc": "Manual brace"' in text, f"{len(text)} bytes")
    c.check("Job file has a blank (null) header field in a merged cell (AE7:AH7)", '"product_weight_lb": null' in text, "")
    run_macro(xl, "ClearDesignerBOMSilent")
    c.check("BOM cleared before load", not designer_bom(ws), "")
    run_macro(xl, "LoadJobFromFile", str(path), timeout=60)
    xl.Calculate()
    c.check("Loaded lumber BOM = saved (edited) BOM", ws.Range("B13:F42").Value == lum,
            f"E14={ws.Range('E14').Value}, row {r}: {ws.Range(f'B{r}:F{r}').Value[0]}")
    c.check("Hand-edited values restored (E14 = 9, manual 2x4 30.25 x 2)",
            num(ws.Range("E14").Value) == 9 and ws.Range(f"B{r}:E{r}").Value[0] == ("Manual brace", "2x4", 30.25, 2.0), "")
    c.check("Loaded panel BOM = saved panel BOM", ws.Range("O13:T42").Value == pan, "")
    reason = str(run_macro(xl, "ExportStaleReason") or "")
    c.check("Loaded job: source 'edited', export marked stale", run_macro(xl, "GetNameText", "BomSource") == "edited" and "job loaded" in reason,
            reason)
    return c


def stale_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Hand edits mark Layout and SW export stale")
    ws, lay = wb.Worksheets(DES), wb.Worksheets("Layout")
    set_inputs(xl, ws, BASE)
    run_macro(xl, "GenerateCrate", True)
    b3 = str(lay.Range("B3").Value or "")
    c.check("After Generate: not stale", not run_macro(xl, "ExportStaleReason") and not b3.startswith("STALE"), b3[:80])
    ws.Unprotect("")
    xl.EnableEvents = True
    for addr, val, want in (("E13", 4, "lumber BOM edited by hand"), ("S13", 3, "panel BOM edited by hand"), ("D3", 0.25, "kerf changed")):
        run_macro(xl, "GenerateCrate", True)
        ws.Unprotect("")
        ws.Range(addr).Value = val
        reason = str(run_macro(xl, "ExportStaleReason") or "")
        b3, p8 = str(lay.Range("B3").Value or ""), str(ws.Range("P8").Value or "")
        c.check(f"Edit {addr} -> Layout and export STALE", want in reason and b3.startswith("STALE") and "STALE" in p8,
                f"reason '{reason}', B3 '{b3[:60]}', P8 '{p8[:60]}'")
    ws.Range("D3").Value = 0.125
    run_macro(xl, "GenerateCrate", True)
    b3 = str(lay.Range("B3").Value or "")
    c.check("Generate clears the stale flag", not run_macro(xl, "ExportStaleReason") and not b3.startswith("STALE"), b3[:80])
    return c


def rev_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("One revision constant, no stale Rev text")
    try:
        ref = wb.Names("AppRev").RefersTo
    except Exception:
        ref = ""
    c.check(f"AppRev name = \"Rev {REV}\"", ref == f'="Rev {REV}"', ref)
    hits = rev_scan.scan(wb)
    stale = rev_scan.stale_hits(hits, REV)
    c.check("No other Rev letter in cells, formulas, shapes, headers or VBA", not stale, "; ".join(stale)[:220] or f"{len(hits)} Rev {REV} hit(s)")
    xl.Calculate()
    ws = wb.Worksheets(DES)
    if rev_at_least("W"):
        if REV == "W":
            j8 = "1 Size  >  2 Options  >  3 Generate  >  4 Export to SolidWorks  >  5 Cut List / Purchase"
        elif rev_at_least("AA"):
            j8 = ""
        else:
            j8 = "Size > Options > Generate > Export > Cut List"
        want = {(DES, "J8"): j8,
                ("Cut List", "J1"): f"Panel Cut List \u2014 Rev {REV} (sheets)"}
    else:
        want = {(DES, "J8"): f"Rev {REV}: Generate, then Export to SolidWorks",
                ("Cut List", "J1"): f"Panel Cut List \u2014 Rev {REV} (sheets)"}
    for (sh, a), w in want.items():
        v = str(wb.Worksheets(sh).Range(a).Value or "")
        c.check(f"{sh}!{a} title", v == w, v)
    c.check("Designer title built from AppRev", "AppRev" in str(ws.Range("A1").Formula) and f"Rev {REV}" in str(ws.Range("A1").Value), str(ws.Range("A1").Value)[:80])
    col_a = [str(x or "") for row in (ws.Range("A1:AH130").Value or ()) for x in row]
    a58 = next((s for s in col_a if "README" in s), "")
    c.check("Kerf/README note (column A) does not point to a missing Instructions sheet",
            all("Instructions sheet" not in s for s in col_a) and "README" in a58, a58[:100])
    dv = []
    for a in ("AE9", "AE10"):
        try:
            dv.append(f"{a} type {ws.Range(a).Validation.Type}")
        except Exception:
            pass
    c.check("AE9 / AE10 dropdowns removed", not dv, "; ".join(dv))
    docs = [ROOT / "README.md"] + sorted((ROOT / "docs").glob("*.md"))
    bad = [f"{p.name}: {m.group(0)}" for p in docs if p.exists()
           for m in re.finditer(r"\bRev\.?\s*[OM]\b", p.read_text(encoding="utf-8", errors="replace"))]
    c.check("No 'Rev O' / 'Rev M' in README or docs", not bad, "; ".join(bad)[:200])
    return c


def kerf_validation_case(xl, wb, tmpdir: Path) -> Case:
    """Type kerf values with events and validation ON (as a user would). K13 = waste % of the 2x6 pool of case (b)
    (skid plies 43.875 x 6, stringers 51.875 x 4, deck 40 x 8) on seven 144 in boards, next-fit longest first:
    [51.875x2] x 2, [43.875x3] x 2, [40x3] x 2, [40x2]; 11 kerfs -> remnant = 1008 - 790.75 - 11 x kerf."""
    c = Case("Kerf validation (D3) with events on, and K13")
    ws = wb.Worksheets(DES)
    set_inputs(xl, ws, BASE)
    run_macro(xl, "GenerateCrate", True)
    ws.Unprotect("")
    xl.EnableEvents = True
    k13_want = {k: (1008 - 790.75 - 11 * k) / 1008 for k in (0, 0.125, 0.5)}
    ws.Range("D3").Value = 0.125
    for v in (-0.1, 0.51, "abc"):
        ws.Range("D3").Value = v
        xl.Calculate()
        d3, t10 = ws.Range("D3").Value, str(ws.Range("T10").Value or "")
        c.check(f"Kerf {v!r} rejected, 0.125 kept", d3 == 0.125 and t10.startswith("INPUT ERROR: Kerf"), f"D3 {d3!r}; {t10[:90]}")
    for v in (0, 0.125, 0.5):
        ws.Range("D3").Value = v
        xl.Calculate()
        d3, t10 = ws.Range("D3").Value, str(ws.Range("T10").Value or "")
        k13 = num(ws.Range("K13").Value)
        c.check(f"Kerf {v:g} accepted", d3 == v and not t10.startswith("INPUT ERROR: Kerf"), f"D3 {d3!r}")
        c.check(f"Kerf {v:g}: K13 = hand calc {k13_want[v]:.6f}", k13 is not None and abs(k13 - k13_want[v]) < 1e-6, f"K13 {k13}")
        kerf_remnant_check(c, wb, v)
    ws.Range("D3").Value = 0.125
    return c


def cutlist_mixed_case(xl, wb, tmpdir: Path) -> Case:
    """Manual 2x4 140 + 90 (G = Mixed), 2x4 150 (longer than the 144 stock) and 3x8 (no stock).
    Designer mixed packing: 140 on the smallest stock >= 140 (144, rem 4); 90 + kerf does not fit 4, new board
    on the smallest stock >= 90 = 96 -> 2 boards 144 + 96 = 240 in (single 144 would be 2 x 144 = 288), waste
    4 + 6 = 10 in, efficiency 1 - 10/240. The 150 and 3x8 lines cannot be cut from stock -> 2 EXCEEDS rows."""
    c = Case("Cut List follows the Designer's Mixed stock plan; over-length lines flagged")
    ws = wb.Worksheets(DES)
    set_inputs(xl, ws, BASE)
    run_macro(xl, "ClearDesignerBOMSilent")
    ws.Unprotect("")
    xl.EnableEvents = False
    ws.Range("B13:E16").Value = (("Mixed A", "2x4", 140, 1), ("Mixed B", "2x4", 90, 1), ("Too long", "2x4", 150, 1),
                                 ("No stock", "3x8", 50, 1))
    xl.EnableEvents = True
    xl.Calculate()
    c.check("Designer G13 = Mixed", ws.Range("G13").Value == "Mixed", str(ws.Range("G13").Value))
    cb, pb = fmt_boards(cut_list_boards(wb)), fmt_boards(purchase_boards(wb))
    c.check("Cut List boards = hand calc 2x4 1@96, 1@144", cb == "2x4 1@96, 2x4 1@144", cb)
    c.check("Purchase = Cut List", pb == cb, pb)
    e6, g6, i6 = (num(ws.Range(a).Value) for a in ("E6", "G6", "I6"))
    c.check("Designer E6 2 boards, waste 10 in, efficiency 95.83%", e6 == 2 and abs((g6 or 0) - 10) < 1e-6
            and abs((i6 or 0) - (1 - 10 / 240)) < 1e-6, f"E6 {e6}, G6 {g6}, I6 {i6}")
    cl = wb.Worksheets("Cut List")
    ex = [r for r in cl.Range("A6:H40").Value if r[0] == "EXCEEDS"]
    texts = sorted(str(r[1]) for r in ex)
    c.check("2 EXCEEDS rows with the reason", texts == ["exceeds stock, splice or longer stock (longest 144 in)",
                                                         "no active stock for this profile"], "; ".join(texts))
    c.check("Cut List H3 counts them", num(cl.Range("H3").Value) == 2 and cl.Range("G3").Value == "Exceeds stock",
            f"{cl.Range('G3').Value} {cl.Range('H3').Value}")
    kerf_remnant_check(c, wb, 0.125)
    run_macro(xl, "ClearDesignerBOMSilent")
    return c


def shop_inputs_case(wb, when: str) -> Case:
    """Shop-standard INPUT cells exist at their documented addresses and stay blank (tests never write them)."""
    c = Case(f"Shop-standard INPUT cells blank ({when})")
    for name, addr in SHOP_CELLS.items():
        try:
            rng = wb.Names(name).RefersToRange
            got = f"'{rng.Worksheet.Name}'!{rng.Address}"
            ok = rng.Worksheet.Name == DES and rng.Address == addr and rng.Value in (None, "")
            detail = got + ("" if rng.Value in (None, "") else f" = {rng.Value!r}")
        except Exception as e:
            ok, detail = False, f"name missing ({type(e).__name__})"
        c.check(f"{name} at {DES}!{addr} and blank", ok, detail)
    defaults = HOUSE_DEFAULTS_Z if rev_at_least("Z") else HOUSE_DEFAULTS
    for k, (name, want) in enumerate(defaults.items()):
        addr = f"$AH${35 + k}"
        try:
            rng = wb.Names(name).RefersToRange
            v = rng.Value
            if name == "SkidBuild":
                shown = str(v or "")
                same = v == want or ("superseded" in shown.lower() and "opt_skid" in shown.lower()) \
                    or "retired" in shown.lower() \
                    or (rev_at_least("AA") and v in (None, "") and rng.Locked)  # Rev AA: AH35 neutral
            else:
                same = (v in (None, "")) if want is None else (v == want or (num(v) is not None and num(want) is not None
                                                                              and abs(num(v) - num(want)) < 1e-9))
            locked_ok = rng.Locked if name in HOUSE_LOCKED else not rng.Locked
            ok = rng.Worksheet.Name == DES and rng.Address == addr and same and locked_ok
            detail = f"'{rng.Worksheet.Name}'!{rng.Address} = {v!r} locked={rng.Locked}"
        except Exception as e:
            ok, detail = False, f"name missing ({type(e).__name__})"
        lock = "locked" if name in HOUSE_LOCKED else "unlocked"
        c.check(f"HOUSE STYLE INPUT {name} at {DES}!{addr} = {'blank' if want is None else want} ({lock})", ok, detail)
    if rev_at_least("Z"):
        for name, want in DESIGN_RULE_DEFAULTS.items():
            try:
                rng = wb.Names(name).RefersToRange
                v = rng.Value
                same = (v in (None, "")) if want is None else (v == want or (num(v) is not None and num(want) is not None
                                                                      and abs(num(v) - num(want)) < 1e-9))
                ok = rng.Worksheet.Name == DES and same
                detail = f"'{rng.Worksheet.Name}'!{rng.Address} = {v!r}"
            except Exception as e:
                ok, detail = False, f"name missing ({type(e).__name__})"
            c.check(f"DESIGN RULE {name} = {'blank' if want is None else want}", ok, detail)
    return c


def vba_master_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Workbook VBA = vba/ master source")
    out = tmpdir / "vba_export"
    export_modules(wb, out)
    bad = sync_vba.diff_against_master(out)
    c.check("Every vba/ module matches the workbook", not bad, "; ".join(bad) or f"{len(list(out.iterdir()))} module(s)")
    return c


def import_clear_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Import SW BOM, then Clear All")
    ws = wb.Worksheets(DES)
    src = FIXTURES / "Example_Crate_SW_BOM_Combined.csv"
    if not src.exists():
        c.check("Fixture present", False, str(src))
        return c
    set_inputs(xl, ws, BASE)
    run_macro(xl, "GenerateCrate", True)
    run_macro(xl, "ImportSolidWorksBOMFromFile", str(src), True)
    xl.Calculate()
    t10 = str(ws.Range("T10").Value or "")
    c.check("Import summary shown", "Imported" in t10, t10[:160])
    c.check("Lumber and panels imported", bool(designer_bom(ws)) and ws.Range("O13").Value not in (None, ""), "")
    lum = designer_bom(ws)
    pan = [r for r in ws.Range("O13:T42").Value if r[0] not in (None, "")]
    pcs = sum(num(r[3]) or 0 for r in lum)
    c.check("Fixture counts: 11 lumber lines / 32 pieces, 6 panel lines", len(lum) == 11 and pcs == 32 and len(pan) == 6,
            f"{len(lum)} lines / {pcs:g} pieces, {len(pan)} panel lines")
    c.check("Import marks the BOM source 'imported'", run_macro(xl, "GetNameText", "BomSource") == "imported",
            str(run_macro(xl, "GetNameText", "BomSource")))
    lay = str(wb.Worksheets("Layout").Range("B3").Value or "")
    c.check("Import resets the layout (no stale crate)", lay.startswith("No layout"), lay[:100])
    csv_path = tmpdir / "Exports" / "sw_placement.csv"
    c.check("Import empties sw_placement.csv", csv_path.exists() and not read_placement(csv_path), "")
    board_checks(c, wb, ws)
    kerf_remnant_check(c, wb, 0.125)
    exceeds_check(c, wb, ws)
    panel_checks(c, wb, ws)

    run_macro(xl, "ClearDesignerBOMSilent")
    xl.Calculate()
    cl = wb.Worksheets("Cut List")
    c.check("Clear All empties the BOM", not designer_bom(ws) and ws.Range("O13").Value in (None, ""), "")
    c.check("Clear All empties the Cut List", cl.Range("A6").Value in (None, "", "—") and cl.Range("A7").Value in (None, "")
            and cl.Range("J5").Value in (None, ""),
            f"A6={cl.Range('A6').Value!r} J5={cl.Range('J5').Value!r}")
    c.check("Clear All empties Purchase", total(purchase_boards(wb)) == 0, "")
    lay = str(wb.Worksheets("Layout").Range("B3").Value or "")
    c.check("Clear All resets the layout", lay.startswith("Cleared"), lay[:100])
    c.check("Clear All empties sw_placement.csv", csv_path.exists() and not read_placement(csv_path), "")
    err = error_cells(wb, 10)
    c.check("No error cells after Clear All", not err, ", ".join(err))
    return c


def manual_overlength_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Manual 150 in 2x4 line (longer than stock)")
    ws = wb.Worksheets(DES)
    set_inputs(xl, ws, BASE)
    run_macro(xl, "GenerateCrate", True)
    ws.Unprotect("")
    r = 13 + len(designer_bom(ws))
    ws.Range(f"B{r}:E{r}").Value = ("Manual long rail", "2x4", 150, 1)
    xl.Calculate()
    c.check("Designer flags the line", str(ws.Range(f"D{r}").DisplayFormat.Interior.Color) != str(ws.Range("D13").DisplayFormat.Interior.Color),
            f"D{r} fill {ws.Range(f'D{r}').DisplayFormat.Interior.Color}")
    msg = run_macro(xl, "SpliceWarnings", ws)
    c.check("Splice warning names the row", f"Row {r}" in str(msg) and "needs a splice" in str(msg), str(msg)[:160])
    board_checks(c, wb, ws)
    exceeds_check(c, wb, ws)
    ws.Range(f"B{r}:E{r}").ClearContents()
    return c


def print_setup_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Print traveler page setup")
    run_macro(xl, "SetupTravelerPrint")
    for name, rows, orient in (("Cut List", "$1:$5", 2), ("Purchase Summary", "$1:$2", 1), (DES, "", 2), ("Layout", "", 2)):
        ps = wb.Worksheets(name).PageSetup
        ok = ps.FitToPagesWide == 1 and ps.Orientation == orient and (ps.PrintTitleRows or "") == rows and bool(ps.PrintArea)
        c.check(f"{name}: fit to 1 page wide, repeating header rows", ok,
                f"area {ps.PrintArea}, titles {ps.PrintTitleRows or '-'}, wide {ps.FitToPagesWide}, orient {ps.Orientation}")
    names = str(run_macro(xl, "TravelerSheetNames"))
    c.check("Traveler prints Designer, Cut List, Purchase Summary, Layout",
            names == "Designer Calculator|Cut List|Purchase Summary|Layout", names)
    area = str(wb.Worksheets(DES).PageSetup.PrintArea)
    m = re.fullmatch(r"\$A\$1:\$([A-Z]+)\$(\d+)", area)
    min_row = 103 if rev_at_least("AA") else 42
    c.check("Designer print area covers job header and side section", bool(m) and len(m.group(1)) == 2 and m.group(1) >= "AN"
            and int(m.group(2)) >= min_row, area)
    btn = [s.Name for s in wb.Worksheets(DES).Shapes if s.Name == "btnPrintTraveler"]
    c.check("Print traveler button present", bool(btn), "")
    return c


def headline(wb, wb_path: Path) -> list[tuple[str, str]]:
    """Headline numbers of the saved workbook, read from the byte-identical copy before any test touches it."""
    ws, cl = wb.Worksheets(DES), wb.Worksheets("Cut List")
    t = lambda sh, a: str(sh.Range(a).Text)
    try:
        rev = wb.Names("AppRev").RefersTo
    except Exception:
        rev = "(missing)"
    return [
        ("File", f"{wb_path.name}, {wb_path.stat().st_size} bytes, saved {datetime.fromtimestamp(wb_path.stat().st_mtime):%Y-%m-%d %H:%M:%S}"),
        ("SHA-256", hashlib.sha256(wb_path.read_bytes()).hexdigest().upper()),
        ("AppRev", rev),
        ("Product L x W x H (K2, M2, K3)", f"{t(ws, 'K2')} x {t(ws, 'M2')} x {t(ws, 'K3')}"),
        ("Clear inside (P11)", t(ws, "P11")),
        ("Outside (P10)", t(ws, "P10")),
        ("Skids / fork gap / stringers / deck boards / deck gap / skid height / tier (K4, M4, K5, M5, K6, M6, K7)",
         " / ".join(t(ws, a) for a in ("K4", "M4", "K5", "M5", "K6", "M6", "K7"))),
        ("SW Export sheet bodies (rows below the header)",
         str(int(wb.Application.WorksheetFunction.CountA(wb.Worksheets("SW Export").Range("A:A"))) - 1)),
        ("T10", t(ws, "T10")[:300]),
        ("Lumber: BOM lines / pieces / boards (A6, C6, E6)", f"{t(ws, 'A6')} / {t(ws, 'C6')} / {t(ws, 'E6')}"),
        ("Lumber waste / efficiency (G6, I6)", f"{t(ws, 'G6')} in / {t(ws, 'I6')}"),
        ("K13 (first line waste %)", t(ws, "K13")),
        ("Cut List boards", fmt_boards(cut_list_boards(wb))),
        ("Cut List EXCEEDS lines (H3)", t(cl, "H3")),
        ("Panels: lines / pieces / sheets / efficiency (O6, P6, T6, X6)", f"{t(ws, 'O6')} / {t(ws, 'P6')} / {t(ws, 'T6')} / {t(ws, 'X6')}"),
        ("Combined material $ (C7)", t(ws, "C7")),
        ("Hardware BOM rows (AD27:AF32)", "; ".join(f"{r[0]}: {r[2] if r[2] not in (None, '') else 'blank'}"
                                                   for r in ws.Range("AD27:AF32").Value if r[0]) or "(none)"),
        ("Kerf (D3)", t(ws, "D3")),
    ]


def write_report(cases: list[Case], wb_path: Path, started: datetime, partial: bool = False,
                 head: list | None = None) -> Path:
    out_dir = HERE / "results" / ("partial" if partial else "")
    out_dir.mkdir(parents=True, exist_ok=True)
    npass = sum(1 for c in cases if c.ok)
    lines = [f"# Crate Designer test run {started:%Y-%m-%d %H:%M}", "",
             f"Workbook: `{wb_path.name}` (temporary copy, not saved)", ""]
    if head:
        lines += ["## Headline numbers (saved workbook, read before any test changed the copy)", "",
                  "| Item | Value |", "|---|---|"] + [f"| {k} | {str(v).replace('|', '/')} |" for k, v in head] + [""]
    lines += [f"**{npass} of {len(cases)} cases PASS**", "",
              "| Case | Result | Failed checks |", "|---|---|---|"]
    for c in cases:
        failed = "; ".join(f"{l} ({d})" if d else l for l, ok, d in c.checks if not ok)
        lines.append(f"| {c.name} | {'PASS' if c.ok else 'FAIL'} | {failed.replace('|', '/')} |")
    lines += ["", "## RETIRED (pack 5) harness checks (not run)", "", "| Check | Reason |", "|---|---|"]
    lines += [f"| {n} | {r} |" for n, r in RETIRED]
    lines += ["", "Retired cases.csv rows are kept under `# RETIRED (pack 5)` comment rows.", ""]
    lines += ["", "## Details", ""]
    for c in cases:
        lines += [f"### {c.name} - {'PASS' if c.ok else 'FAIL'}", "", "| Check | Result | Detail |", "|---|---|---|"]
        for l, ok, d in c.checks:
            lines.append(f"| {l} | {'PASS' if ok else 'FAIL'} | {str(d).replace('|', '/')} |")
        lines.append("")
    path = out_dir / f"{started:%Y%m%d_%H%M%S}.md"
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def sw_direct_module_case() -> Case:
    """SWDirectBuild.bas must match the generator output from ExportCrateWeldment.bas."""
    import subprocess

    c = Case("SWDirectBuild.bas generator up to date")
    try:
        r = subprocess.run([sys.executable, str(HERE / "build" / "make_sw_excel_module.py"), "check"],
                           capture_output=True, text=True, cwd=ROOT)
        ok = r.returncode == 0
        detail = (r.stdout or r.stderr or "").strip()
    except Exception as e:
        ok, detail = False, f"{type(e).__name__}: {e}"[:200]
    c.check("make_sw_excel_module.py check", ok, detail)
    return c


def revv_fixes_case(xl, wb) -> Case:
    """Upgrade the temporary copy only. A missing macro is a FAIL, not a silent skip."""
    c = Case("RevV workbook fixes on this copy")
    try:
        run_macro(xl, "ApplyRevVWorkbookFixes")
    except Exception as e:
        c.check("ApplyRevVWorkbookFixes is in the workbook", False,
                f"{type(e).__name__}: {e}"[:160] + " — rebuild with tests\\build\\revv_build.py or sync_vba.py push")
        return c
    wall = str(wb.Names("opt_WallSheath").RefersTo or "")
    lid = str(wb.Names("opt_LidSheath").RefersTo or "")
    c.check("opt_WallSheath refers to absolute $N$4", "$N$4" in wall.replace(" ", ""), wall)
    c.check("opt_LidSheath refers to absolute $N$5", "$N$5" in lid.replace(" ", ""), lid)
    return c


def revw_fixes_case(xl, wb) -> Case:
    """Rev W / Rev X / Rev Y layout fixes on the temporary copy (includes Rev V sheathing fixes)."""
    if REV == "W":
        title, rebuild = "RevW workbook fixes on this copy", "tests\\build\\revw_build.py"
    elif REV == "Y":
        title, rebuild = "RevW+RevX workbook fixes on this copy", "tests\\build\\revy_build.py"
    elif rev_at_least("AD"):
        title, rebuild = "RevW+RevX+RevZ+RevAA+RevAB+RevAC+RevAD workbook fixes on this copy", "tests\\build\\revad_build.py"
    elif rev_at_least("AC"):
        title, rebuild = "RevW+RevX+RevZ+RevAA+RevAB+RevAC workbook fixes on this copy", "tests\\build\\revac_build.py"
    elif rev_at_least("AB"):
        title, rebuild = "RevW+RevX+RevZ+RevAA+RevAB workbook fixes on this copy", "tests\\build\\revab_build.py"
    elif rev_at_least("AA"):
        title, rebuild = "RevW+RevX+RevZ+RevAA workbook fixes on this copy", "tests\\build\\revaa_build.py"
    else:
        title, rebuild = "RevW+RevX workbook fixes on this copy", "tests\\build\\revx_build.py"
    c = Case(title)
    try:
        run_macro(xl, "ApplyRevWWorkbookFixes")
        if rev_at_least("X"):
            run_macro(xl, "ApplyRevXTextFit")
        if rev_at_least("AA"):
            run_macro(xl, "ApplyRevAAPolish")
        if rev_at_least("AB"):
            run_macro(xl, "ApplyRevABSetup")
            errs = str(run_macro(xl, "RevABLastErrors") or "")
            c.check("ApplyRevABSetup ran without step errors", not errs, errs[:160])
        if rev_at_least("AC"):
            run_macro(xl, "ApplyRevACSetup")
            errs = str(run_macro(xl, "RevACLastErrors") or "")
            c.check("ApplyRevACSetup ran without step errors", not errs, errs[:160])
        if rev_at_least("AD"):
            run_macro(xl, "ApplyRevADSetup")
            errs = str(run_macro(xl, "RevADLastErrors") or "")
            c.check("ApplyRevADSetup ran without step errors", not errs, errs[:160])
            _ad_stock16(wb, False)
    except Exception as e:
        c.check("ApplyRevWWorkbookFixes is in the workbook", False,
                f"{type(e).__name__}: {e}"[:160] + f" — rebuild with {rebuild} or sync_vba.py push")
        return c
    wall = str(wb.Names("opt_WallSheath").RefersTo or "")
    lid = str(wb.Names("opt_LidSheath").RefersTo or "")
    c.check("opt_WallSheath refers to absolute $N$4", "$N$4" in wall.replace(" ", ""), wall)
    c.check("opt_LidSheath refers to absolute $N$5", "$N$5" in lid.replace(" ", ""), lid)
    return c


ROW8_BUTTONS = ("btnImportSWBom", "btnClearBom", "btnViewLumber", "btnViewPanels", "btnViewBoth", "btnCutList",
                "btnPurchase", "btnGenerate", "btnRecalcTiny", "btnExportSW", "btnSaveJob", "btnLoadJob", "btnPrintTraveler")
RETIRED_VISIBLE = ("J10", "K10", "AD14", "AD15", "AD23", "AD35")
FORBIDDEN_DESIGNER = ("pack 5", "pack 7", "rev v:")


def _shape_rect(shp) -> tuple[float, float, float, float]:
    return float(shp.Left), float(shp.Top), float(shp.Width), float(shp.Height)


def _rects_overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float], tol: float = 2) -> bool:
    ax2, ay2 = a[0] + a[2], a[1] + a[3]
    bx2, by2 = b[0] + b[2], b[1] + b[3]
    return a[0] < bx2 - tol and b[0] < ax2 - tol and a[1] < by2 - tol and b[1] < ay2 - tol


def _status_line_text(wb) -> str:
    try:
        ws = wb.Worksheets(DES)
        ref = str(wb.Names("StatusLine").RefersTo or "")
        ref = ref.replace(f"='{DES}'!", "").replace("=", "")
        rng = ws.Range(ref) if ref else ws.Range("J9:M9")
        val = rng.MergeArea.Value
        if isinstance(val, tuple):
            parts: list[str] = []
            for row in val:
                if isinstance(row, tuple):
                    parts.extend(str(x) for x in row if x not in (None, ""))
                elif row not in (None, ""):
                    parts.append(str(row))
            return " ".join(parts)
        return str(val or "")
    except Exception:
        return str(wb.Worksheets(DES).Range("J9").Value or "")


def revx_textfit_case(xl, wb) -> Case:
    c = Case("RevX text-fit checks")
    ws = wb.Worksheets(DES)
    status = _status_line_text(wb)
    max_status = 160 if rev_at_least("AA") else (120 if rev_at_least("Z") else 70)
    c.check(f"status line is short (<={max_status} chars)", len(status) <= max_status, status[:80])
    detail = str(ws.Range("A100").Value or "")
    c.check("status detail cell has full text", len(detail) > len(status), detail[:80] or status[:60])
    t10_full = str(ws.Range("T10").Value or "")
    if t10_full.startswith("Geometry OK"):
        c.check("T10 value still holds full geometry message", "NOTE:" in t10_full or "no warnings" in t10_full, t10_full[:120])
        if not rev_at_least("AA"):
            ab10 = str(ws.Range("AB10").Value or "")
            c.check("T10 display summary is short", len(ab10) <= 65, ab10[:80])
        else:
            c.check("AB10 display removed (Rev AA)", str(ws.Range("AB10").Value or "") == "", str(ws.Range("AB10").Value))
    row_heights = ((9, 42), (10, 16), (11, 18)) if rev_at_least("AA") else ((9, 32), (10, 16), (11, 18))
    for r, h in row_heights:
        got = float(ws.Rows(r).RowHeight)
        c.check(f"row {r} height ({h})", abs(got - h) < 0.1, str(got))
    if rev_at_least("Z"):
        c.check("J9:M9 WrapText on", bool(ws.Range("J9").WrapText), str(ws.Range("J9").WrapText))
    else:
        c.check("J9:M9 WrapText off", not ws.Range("J9:M9").WrapText, str(ws.Range("J9:M9").WrapText))
    if rev_at_least("AA"):
        labels = (
            ("J2", "Length (in) *", 20),
            ("L2", "Width (in) *", 20),
            *((("J6", "Deck gap (in)", 16),) if not rev_at_least("AD") else ()),
            ("L11", "Cushion (in)", 14),
            ("Q5", "Panel lines", 14),
        )
    else:
        labels = (
            ("J2", "Length (in) *", 20),
            ("L2", "Width (in) *", 20),
            ("J8", "Size > Options > Generate > Export > Cut List", 45),
            ("E10", "Enter size", 12),
            ("L11", "Cushion (in)", 14),
            ("Q5", "Panels", 12),
        )
    if rev_at_least("AD"):
        # Rev AD: J6 is the Runners dropdown; the deck gap value K6 carries its own "Deck gap" label (number format)
        c.check("J6 = Runners dropdown (No / Yes)", str(ws.Range("J6").Validation.Formula1) == "No,Yes", str(ws.Range("J6").Validation.Formula1))
        c.check("K6 labelled Deck gap", "Deck gap" in str(ws.Range("K6").NumberFormat), str(ws.Range("K6").NumberFormat))
    for addr, text, max_len in labels:
        val = str(ws.Range(addr).Value or "")
        c.check(f"{addr} label", val == text, val)
        c.check(f"{addr} label fits cell (len<={max_len})", len(val) <= max_len, val)
    if rev_at_least("AA"):
        flow = str(ws.Range("A83").Value or "")
        c.check("flow hint in notes A83", "Size > Options > Generate > Export > Cut List" in flow, flow[:80])
    return c


def revw_harness_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("RevW layout harness")
    ws = wb.Worksheets(DES)
    try:
        fresh = tmpdir / "open_check.xlsm"
        wb.SaveCopyAs(str(fresh))
        wbo = xl.Workbooks.Open(str(fresh), UpdateLinks=0)
        try:
            c.check("Designer Calculator is the active sheet on open", xl.ActiveSheet.Name == DES, xl.ActiveSheet.Name)
            c.check("A1 is selected on open", xl.ActiveCell.Address.replace("$", "") == "A1", xl.ActiveCell.Address)
            c.check("Designer sheet protected on open", bool(wbo.Worksheets(DES).ProtectContents), "")
        finally:
            wbo.Close(False)
            wb.Activate()
        hidden = [r for r in range(48, 56) if ws.Rows(r).Hidden]
        c.check("rows 48-55 are visible (live inputs)", not hidden, f"hidden rows {hidden}")
        placements, rects, missing = {}, [], []
        for name in ROW8_BUTTONS:
            try:
                shp = ws.Shapes(name)
                placements[name] = int(shp.Placement)
                rects.append((name, _shape_rect(shp)))
            except Exception:
                missing.append(name)
        c.check("row-8 buttons exist", not missing, ", ".join(missing))
        c.check("row-8 buttons are free-floating (Placement = 3)",
                not placements or all(p == 3 for p in placements.values()), str(placements))
        overlaps = []
        for i, (n1, r1) in enumerate(rects):
            for n2, r2 in rects[i + 1:]:
                if _rects_overlap(r1, r2):
                    overlaps.append(f"{n1}/{n2}")
        c.check("no row-8 button overlaps", not overlaps, ", ".join(overlaps))
        hits = []
        for r in range(1, 120):
            for col in range(1, 40):
                v = str(ws.Cells(r, col).Value or "").lower()
                for bad in FORBIDDEN_DESIGNER:
                    if bad in v:
                        hits.append(f"{ws.Cells(r, col).Address}:{v[:50]}")
        c.check("no pack 5 / pack 7 / Rev V: in visible Designer text", not hits, "; ".join(hits[:6]))
        if rev_at_least("AA"):
            retired_bad = []
            for addr in RETIRED_VISIBLE:
                txt = str(ws.Range(addr).Value or "").lower()
                if "retired" in txt:
                    retired_bad.append(addr)
            c.check("retired cells cleared (Rev AA declutter)", not retired_bad, "; ".join(retired_bad))
            gen_left = float(ws.Shapes("btnGenerate").Left)
            clear_left = float(ws.Shapes("btnClearBom").Left)
            c.check("Clear All separated from Generate", clear_left - gen_left > 80 or clear_left < gen_left,
                    f"generate {gen_left:g} clear {clear_left:g}")
        else:
            retired_bad = []
            for addr in RETIRED_VISIBLE:
                cell = ws.Range(addr)
                txt = str(cell.Value or "").lower()
                if "retired" not in txt:
                    retired_bad.append(f"{addr} text")
                if not cell.Font.Italic:
                    retired_bad.append(f"{addr} not italic")
            c.check("retired cells use Retired style text", not retired_bad, "; ".join(retired_bad))
        swmacro_hits = []
        for i in range(1, wb.VBProject.VBComponents.Count + 1):
            comp = wb.VBProject.VBComponents(i)
            code = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines) if comp.CodeModule.CountOfLines else ""
            if "c:\\swmacro" in code.lower() or "c:/swmacro" in code.lower():
                swmacro_hits.append(comp.Name)
        c.check("no C:\\swmacro path in workbook VBA", not swmacro_hits, ", ".join(swmacro_hits))
        set_inputs(xl, ws, BASE)
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        for macro in ("ShowViewLumber", "ShowViewPanels", "ShowViewBoth"):
            run_macro(xl, macro)
            status = _status_line_text(wb)
            try:
                sl = wb.Names("StatusLine").RefersToRange
                hidden_sl = sl.EntireRow.Hidden or sl.MergeArea.EntireRow.Hidden
            except Exception:
                hidden_sl = ws.Rows(9).Hidden
            c.check(f"status line visible after {macro}", not hidden_sl and len(status.strip()) > 0, status[:120])
    except Exception as e:
        c.check("RevW layout harness ran", False, f"{type(e).__name__}: {e}"[:200])
    return c



def sw_upright_harness_case(xl, wb, tmpdir: Path) -> Case:
    """Rev Y: SW model stands upright (CSV Z-up mapped to SolidWorks Y-up via MemberBody / SwUpAxisPoint)."""
    c = Case("SW model stands upright: base below walls, inside footprint")
    ws = wb.Worksheets(DES)
    csv_path = tmpdir / "Exports" / "sw_placement.csv"
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    samples = [(0.0, 10.0, 5.0), (60.0, 35.0, 40.9375), (1.5, 2.5, 3.5)]
    vba_bad = []
    for x, y, z in samples:
        py = csv_to_sw(x, y, z)
        for i in range(3):
            got = num(run_macro(xl, "SwUpAxisPoint", x, y, z, i))
            if got is None or abs(got - py[i]) > 1e-6:
                vba_bad.append(f"({x},{y},{z})[{i}] py {py[i]:g} vba {got!r}")
    c.check("Python CsvToSw matches VBA SwUpAxisPoint", not vba_bad, "; ".join(vba_bad[:4]) or "3 sample points")

    subcases = [
        ("reference", {**BASE, "K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}, "", (60.0, 35.0, 40.9375)),
        ("Peter 66x51x28", {**BASE, "K2": 66, "M2": 51, "K3": 28, "M3": 0}, "", (69.875, 54.875, 35.9375)),
        ("pallet H=0", {**BASE, "K2": 48, "M2": 40, "K3": 0, "M3": 0}, "", (48.0, 40.0, 6.0)),
        ("U5 4x4 4-way", {**BASE, "K2": 48, "M2": 40, "K3": 36, "M3": 0},
         "opt_Skid=4x4;opt_ForkEntry=4-way", (51.875, 43.875, 44.4375)),
    ]
    try:
        for label, vals, cells, (od_l, od_w, od_h) in subcases:
            set_inputs(xl, ws, vals)
            apply_cells(ws, cells)
            run_macro(xl, "SetTestInputOverrides", "")
            run_macro(xl, "GenerateCrate", True)
            xl.Calculate()
            if not csv_path.exists():
                c.check(f"{label}: sw_placement.csv written", False, str(csv_path))
                continue
            members = load_members(csv_path)
            sheet_od = tuple(num(ws.Range(a).Value) for a in ("Q10", "R10", "S10"))
            if sheet_od[0] and abs(sheet_od[0] - od_l) <= TOL:
                od_l, od_w, od_h = sheet_od
            summary = sw_upright_summary(members, od_l, od_w, od_h, tol=TOL)
            c.check(f"{label}: upright placement", summary["ok"], summary.get("detail", ""))
    except Exception as e:
        c.check("SW upright harness ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        try:
            run_macro(xl, "SetTestInputOverrides", "")
        except Exception:
            pass
    return c


def purchase_live_case(xl, wb, tmpdir: Path) -> Case:
    """Rev X text-fit must not break Purchase Summary: A3 stays a formula, the BUY LIST spill works."""
    c = Case("Purchase Summary buy list and price warning stay live")
    ws = wb.Worksheets(DES)
    try:
        set_inputs(xl, ws, {**BASE, "K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        ps = wb.Worksheets("Purchase Summary")
        a9 = str(ps.Range("A9").Text or "")
        c.check("BUY LIST (A9) is not an error (#SPILL! etc.)", not a9.startswith("#"), a9)
        rows = [str(ps.Cells(r, 1).Text or "") for r in range(9, 21)]
        c.check("BUY LIST shows the lumber lines (2x4, 2x6)", "2x4" in rows and "2x6" in rows, ", ".join(x for x in rows if x))
        c.check("Purchase Summary A3 is still a formula", bool(ps.Range("A3").HasFormula), str(ps.Range("A3").Formula)[:80])
        bad = [f"I{r}" for r in range(40, 140) if not ps.Cells(r, 9).HasFormula]
        c.check("Helper notes I40:I139 are still formulas", not bad, ", ".join(bad[:8]))
        c.check("Buy list header I8 = Notes", str(ps.Range("I8").Value) == "Notes", str(ps.Range("I8").Value))
        xl.CalculateFull()
        if rev_at_least("AA"):
            run_macro(xl, "ApplyRevAAPolish")
            xl.CalculateFull()
            c.check("G4 grand total label", str(ps.Range("G4").Value or "") == "Grand total (lumber + sheets)",
                    str(ps.Range("G4").Value))
            g5, c22 = num(ps.Range("G5").Value), num(ps.Range("C22").Value)
            c.check("G5 equals C22 combined cost", g5 is not None and c22 is not None and abs(g5 - c22) < 0.02,
                    f"G5={g5} C22={c22}")
    except Exception as e:
        c.check("purchase live case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
    return c

def revz_reference_case(xl, wb, tmpdir: Path) -> Case:
    """Rev Z reference: default rules 57 pieces; rule off matches Rev Y (44 pieces, same BOM)."""
    c = Case("revz_reference_default_and_rule_off")
    ws = wb.Worksheets(DES)
    csv_path = tmpdir / "Exports" / "sw_placement.csv"
    ref = {**BASE, "K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}
    try:
        set_inputs(xl, ws, ref)
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        pcs = (num(ws.Range("C6").Value) or 0) + (num(ws.Range("P6").Value) or 0)
        price = num(ws.Range("C7").Value)
        od = str(ws.Range("P10").Value or "")
        status = _status_line_text(wb)
        # Rev AC: rule 1 adds verticals OR rails per wall only where a bay's short side is over the limit (side walls +2
        # verticals, end walls +1 vertical, lid unchanged +7) instead of capping both directions
        ref_pcs, ref_add, ref_price = (57, 13, 313.50) if rev_at_least("AC") else (67, 23, 326.40)
        c.check(f"default rules: {ref_pcs} pieces", pcs == ref_pcs, f"got {pcs:g}")
        c.check("default rules: price C7", price is not None and abs(price - ref_price) < 0.05, f"C7={price}")
        c.check("default rules: OD 60 x 35 x 40.9375", "60" in od and "35" in od and "40.9375" in od, od)
        c.check("status has weight unknown phrase", "weight unknown" in status.lower(), status[:160])
        c.check("all three rules OK on status", "Cleats" in status and "Fork OK" in status, status[:160])
        ah95 = str(ws.Range("AH95").Value or "")
        want95 = f"OK, +{ref_add} pcs" if rev_at_least("AA") else f"OK +{ref_add} pcs"
        c.check(f"rule 1 status counts the added pieces (+{ref_add})", ah95 == want95, ah95)
        c.check(f"status short text shows Cleats +{ref_add}", f"Cleats +{ref_add}" in status, status[:160])
        note = str(ws.Range("A100").Value or "")
        c.check("fork spread range 17.5-42 in (tines at the inner / outer opening edges)", "set tines 17.5-42 in" in note, note[:400])
        run_macro(xl, "SetTestInputOverrides", "PanelSpanMax=")
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        pcs_off = (num(ws.Range("C6").Value) or 0) + (num(ws.Range("P6").Value) or 0)
        c.check("rule off: 44 pieces", pcs_off == 44, f"got {pcs_off:g}")
        c.check("rule off: rule 1 status off", str(ws.Range("AH95").Value or "") == "off", str(ws.Range("AH95").Value))
        price_off = num(ws.Range("C7").Value)
        c.check("rule off: price", price_off is not None and abs(price_off - 287.70) < 0.05,
                str(ws.Range("C7").Value))
    except Exception as e:
        c.check("revz reference case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        run_macro(xl, "SetTestInputOverrides", "")
        set_inputs(xl, ws, BASE)
    return c


def revz_small_long_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revz_small_and_long_crate_rule1")
    ws = wb.Worksheets(DES)
    csv_path = tmpdir / "Exports" / "sw_placement.csv"
    try:
        for label, vals, ov in (
            ("small 24x18x12", {**BASE, "K2": 24, "M2": 18, "K3": 12, "M3": 0}, ""),
            ("small rule off", {**BASE, "K2": 24, "M2": 18, "K3": 12, "M3": 0}, "PanelSpanMax="),
        ):
            set_inputs(xl, ws, vals)
            run_macro(xl, "SetTestInputOverrides", ov)
            run_macro(xl, "GenerateCrate", True)
            xl.Calculate()
            pcs = (num(ws.Range("C6").Value) or 0) + (num(ws.Range("P6").Value) or 0)
            if label.startswith("small 24"):
                small_on = pcs
                c.check("small crate: rule 1 status OK (nothing added)", str(ws.Range("AH95").Value or "") == "OK",
                        str(ws.Range("AH95").Value))
            else:
                c.check("small crate: rule on equals rule off", small_on == pcs, f"on {small_on:g} off {pcs:g}")
        vals = {**BASE, "K2": 96, "M2": 40, "K3": 40, "M3": 0}
        set_inputs(xl, ws, vals)
        run_macro(xl, "SetTestInputOverrides", "PanelSpanMax=")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        pcs_off = (num(ws.Range("C6").Value) or 0) + (num(ws.Range("P6").Value) or 0)
        lum_off = num(ws.Range("C6").Value) or 0
        bodies_off = export_bodies(read_placement(csv_path)) if csv_path.exists() else []
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        pcs_on = (num(ws.Range("C6").Value) or 0) + (num(ws.Range("P6").Value) or 0)
        lum_on = num(ws.Range("C6").Value) or 0
        bodies_on = export_bodies(read_placement(csv_path)) if csv_path.exists() else []
        c.check("long crate: rule on adds members", pcs_on > pcs_off, f"on {pcs_on:g} off {pcs_off:g}")
        if rev_at_least("AC"):  # Rev AC: rule 1 counts frame / cleat pieces; turning the sheets can change the panel pieces
            pcs_on, pcs_off = lum_on, lum_off
        want_delta = f"OK, +{int(pcs_on - pcs_off)} pcs" if rev_at_least("AA") else f"OK +{int(pcs_on - pcs_off)} pcs"
        c.check("long crate: rule 1 status = actual BOM delta", str(ws.Range("AH95").Value or "") == want_delta,
                f"{ws.Range('AH95').Value} vs delta {pcs_on - pcs_off:g}")
        c.check("long crate: CSV row count increases", len(bodies_on) > len(bodies_off),
                f"on {len(bodies_on)} off {len(bodies_off)}")
        t10 = str(ws.Range("T10").Value or "")
        c.check("long crate: 4-way suggested note", "4-way" in t10.lower(), t10[:200])
        od = tuple(num(ws.Range(a).Value) for a in ("Q10", "R10", "S10"))
        if od[0] and csv_path.exists():
            bad = []
            off_ids = {m["MemberID"] for m in bodies_off}
            for m in load_members(csv_path):
                if m["id"] in off_ids:
                    continue
                if m["grp"] not in ("sidevert", "siderail", "endvert", "endrail", "lidcleat", "lidcross"):
                    continue
                for x, y, z in member_sw_corners(m):
                    if x < -TOL or y < -TOL or z < -TOL or x > od[0] + TOL or y > od[1] + TOL or z > od[2] + TOL:
                        bad.append(m["id"])
            c.check("added members inside OD box", not bad, ", ".join(bad[:6]))
    except Exception as e:
        c.check("revz small/long case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        run_macro(xl, "SetTestInputOverrides", "")
        set_inputs(xl, ws, BASE)
    return c


def revz_tip_weight_fork_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revz_tip_weight_fork_status")
    ws = wb.Worksheets(DES)
    ref = {**BASE, "K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}
    jobs = tmpdir / "revz_job.json"
    try:
        set_inputs(xl, ws, {**BASE, "K2": 24, "M2": 18, "K3": 48, "M3": 0})
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        c.check("tall narrow: tip-over warning", "tip-over" in t10.lower(), t10[:220])
        set_inputs(xl, ws, ref)
        ws.Range("AE7").Value = ""
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        status = _status_line_text(wb)
        c.check("blank weight: stack unknown note", "stackable: unknown" in t10.lower(), t10[:200])
        c.check("blank weight: status phrase", "weight unknown" in status.lower(), status[:160])
        if rev_at_least("AA"):
            c.check("blank weight: stacking not checked on status", "stacking not checked" in status.lower(), status[:200])
            c.check("K7 shows dash when weight blank", str(ws.Range("K7").Value or "") in ("\u2013", "-"), str(ws.Range("K7").Value))
            c.check("AH97 stack not checked", "stack not checked" in str(ws.Range("AH97").Value or "").lower(),
                    str(ws.Range("AH97").Value))
        ws.Range("AE7").Value = "under 500 lb"
        ws.Range("AH93").Value = ""
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        stack_stat = str(ws.Range("AH97").Value or "")
        c.check("under 500 lb: stack OK", "stack OK" in stack_stat, stack_stat)
        c.check("under 500 lb: no WARNING from blank tier limits", not str(ws.Range("T10").Value or "").startswith("WARNING"),
                str(ws.Range("T10").Value)[:200])
        c.check("under 500 lb: status shows the class", "weight under 500 lb" in _status_line_text(wb), _status_line_text(wb)[:160])
        ws.Range("AE7").Value = "<500 lb"
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        c.check("'<500 lb' spelling parses as the class", "stack OK" in str(ws.Range("AH97").Value or ""), str(ws.Range("AH97").Value))
        ws.Range("AE7").Value = 3000
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        c.check("3000 lb: stack needs attention", "lid not rated" in t10.lower() or "needs attention" in t10.lower(), t10[:220])
        ws.Range("AE7").Value = "over 1,500 lb"
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        c.check("over 1,500 lb class: needs attention", "over 1,500" in t10.lower() or "needs attention" in t10.lower(), t10[:220])
        ws.Range("AE7").Value = ""
        ws.Range("AH93").Value = "Yes"
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        c.check("Do not stack: status", str(ws.Range("AH97").Value or "") == "Do not stack",
                str(ws.Range("AH97").Value))
        c.check("Do not stack: note", "DO NOT STACK" in str(ws.Range("T10").Value or "").upper(),
                str(ws.Range("T10").Value)[:200])
        set_inputs(xl, ws, {**BASE, "K2": 24, "M2": 18, "K3": 48, "M3": 0})
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        c.check("Do not stack still checks tip-over (tall narrow)", str(ws.Range("AH97").Value or "") == "needs attention"
                and "tip-over" in str(ws.Range("T10").Value or "").lower(), str(ws.Range("AH97").Value))
        set_inputs(xl, ws, ref)
        ws.Range("AE7").Value = ""
        ws.Range("AH93").Value = ""
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        note = str(ws.Range("A100").Value or "")
        c.check("fork: opening 21.75 x 3 in hover detail", "21.75" in note and "3" in note, note[:200])
        c.check("fork: no not-checked gap note", "fork gaps" not in t10.lower() or "not checked" not in t10.lower(), t10[:220])
        c.check("fork: rule 2 OK", str(ws.Range("AH96").Value or "").startswith("OK"), str(ws.Range("AH96").Value))
        ws.Range("AE7").Value = "under 500 lb"
        run_macro(xl, "SaveJobToFile", str(jobs))
        ws.Range("AE7").Value = ""
        run_macro(xl, "LoadJobFromFile", str(jobs))
        got = str(ws.Range("AE7").Value or "")
        c.check("job round-trip weight class", got == "under 500 lb", repr(got))
    except Exception as e:
        c.check("revz tip/weight/fork case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        ws.Range("AH93").Value = ""
        ws.Range("AE7").Value = ""
        run_macro(xl, "SetTestInputOverrides", "")
        set_inputs(xl, ws, BASE)
    return c


def revz_status_line_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revz_status_line_readable")
    ws = wb.Worksheets(DES)
    try:
        set_inputs(xl, ws, {**BASE, "K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        status = _status_line_text(wb)
        note = str(ws.Range("A100").Value or "")
        c.check("status line has no hash error", "#" not in status, status[:120])
        c.check("status mentions three rules", "Cleats" in status and "Fork" in status, status[:120])
        c.check("hover has rule 1 line", "Rule 1 cleats:" in note, note[:200])
        c.check("hover has rule 2 line", "Rule 2 fork:" in note, note[:200])
        c.check("hover has rule 3 line", "Rule 3 stack" in note, note[:200])
    except Exception as e:
        c.check("revz status line case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        run_macro(xl, "SetTestInputOverrides", "")
        set_inputs(xl, ws, BASE)
    return c


def revaa_polish_case(xl, wb, tmpdir: Path) -> Case:
    """Rev AA layout polish checks (fix pack 12 items)."""
    c = Case("revaa_polish_layout")
    ws = wb.Worksheets(DES)
    ps = wb.Worksheets("Purchase Summary")
    try:
        ws.Unprotect("")
        ws.Range("AE6").Value = ""
        run_macro(xl, "ApplyRevAAPolish")
        xl.Calculate()
        c.check("AE6 blank", ws.Range("AE6").Value in (None, ""), str(ws.Range("AE6").Value))
        c.check("AD7 weight label", str(ws.Range("AD7").Value or "").startswith("Weight (lb or class)"),
                str(ws.Range("AD7").Value))
        c.check("G5 Waste header", str(ws.Range("G5").Value or "") == "Waste (in)", str(ws.Range("G5").Value))
        c.check("I5 Efficiency header", str(ws.Range("I5").Value or "") == "Efficiency", str(ws.Range("I5").Value))
        c.check("notes header", str(ws.Range("A82").Value or "") == "NOTES & REFERENCE", str(ws.Range("A82").Value))
        c.check("colour key cream", "Cream = input" in str(ws.Range("A84").Value or ""), str(ws.Range("A84").Value))
        c.check("N3 sheathing header", "Sheathing" in str(ws.Range("N3").Value or ""), str(ws.Range("N3").Value))
        c.check("AD83 design rules header visible", "DESIGN RULES" in str(ws.Range("AD83").Value or ""),
                str(ws.Range("AD83").Value)[:80])
        c.check("AD84 rule 1 label short", "blank = off" in str(ws.Range("AD84").Value or ""), str(ws.Range("AD84").Value))
        c.check("settings link J10", "design rules" in str(ws.Range("J10").Value or "").lower(), str(ws.Range("J10").Value))
        c.check("AH84 cream input", int(ws.Range("AH84").Interior.Color) == 15005180, str(ws.Range("AH84").Interior.Color))
        def _val_type(addr: str):
            try:
                return int(ws.Range(addr).Validation.Type)
            except Exception:
                return 0

        c.check("AF72 no validation", _val_type("AF72") == 0, str(_val_type("AF72")))
        c.check("AF76 no validation", _val_type("AF76") == 0, str(_val_type("AF76")))
        c.check("AF74 keeps validation", _val_type("AF74") == 3, str(_val_type("AF74")))
        hint = str(ws.Range("AI64").Formula or "")
        c.check("AI64 default hint", "default:" in hint and "2x6 stacked flat x2" in hint, hint[:120])
        sl = wb.Worksheets("Stock Lumber")
        st = wb.Worksheets("Stock Sheets")
        c.check("Stock Lumber cream wording", "Cream = editable" in str(sl.Range("A2").Value or ""),
                str(sl.Range("A2").Value)[:80])
        c.check("Stock Sheets cream wording", "Cream = editable" in str(st.Range("A2").Value or ""),
                str(st.Range("A2").Value)[:80])
        c.check("Stock Sheets N4/N5 note", "N4/N5" in str(st.Range("A2").Value or ""), str(st.Range("A2").Value)[:120])
        c.check("Purchase A2 nest wording", "automatically on Generate" in str(ps.Range("A2").Text or ps.Range("A2").Value or ""),
                str(ps.Range("A2").Text or ps.Range("A2").Value)[:120])
        c.check("AD12 shop settings band", "SHOP SETTINGS" in str(ws.Range("AD12").Value or ""), str(ws.Range("AD12").Value))
        c.check("columns AA hidden", ws.Columns("AA").Hidden, str(ws.Columns("AA").Hidden))
    except Exception as e:
        c.check("revaa polish case ran", False, f"{type(e).__name__}: {e}"[:200])
    return c


def revaa_apprev_ordinal_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revaa_apprev_ordinal")
    try:
        z = num(run_macro(xl, "AppRevOrdinalFromText", "Rev Z"))
        aa = num(run_macro(xl, "AppRevOrdinalFromText", "Rev AA"))
        cur = num(run_macro(xl, "AppRevOrdinal"))
        c.check("AppRevOrdinal Rev Z < Rev AA", z is not None and aa is not None and z < aa, f"z={z} aa={aa}")
        want = num(run_macro(xl, "AppRevOrdinalFromText", f"Rev {REV}"))
        c.check(f"current AppRev is {REV} ordinal", cur == want and cur >= aa, f"cur={cur} want={want} aa={aa}")
        if rev_at_least("AB"):
            c.check("LayoutRevAtLeastAB true", bool(run_macro(xl, "LayoutRevAtLeastAB")), "")
        if rev_at_least("AC"):
            c.check("LayoutRevAtLeastAC true", bool(run_macro(xl, "LayoutRevAtLeastAC")), "")
        c.check("LayoutRevAtLeastAA true", bool(run_macro(xl, "LayoutRevAtLeastAA")), "")
        c.check("LayoutRevAtLeastZ true for AA", bool(run_macro(xl, "LayoutRevAtLeastZ")), "")
    except Exception as e:
        c.check("apprev ordinal case ran", False, f"{type(e).__name__}: {e}"[:200])
    return c


def revaa_peter_job_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revaa_peter_66x51x28")
    ws = wb.Worksheets(DES)
    try:
        ws.Unprotect("")
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        set_inputs(xl, ws, {**BASE, "K2": 66, "M2": 51, "K3": 28, "M3": 0})
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        pcs = (num(ws.Range("C6").Value) or 0) + (num(ws.Range("P6").Value) or 0)
        price = num(ws.Range("C7").Value)
        pj_price = 492.90 if rev_at_least("AC") else 541.80  # Rev AC: side walls need no extra verticals (sheets vertical)
        c.check("Peter job 63 pieces", pcs == 63, f"got {pcs:g}")
        c.check("Peter job price", price is not None and abs(price - pj_price) < 0.05, f"C7={price}")
    except Exception as e:
        c.check("peter job case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
    return c


def revaa_sw_placement_unchanged_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revaa_sw_placement_matches_revz_reference")
    ws = wb.Worksheets(DES)
    z_path = rev_workbook("Lumber_Efficiency_Designer_Calculator_RevZ.xlsm")
    csv_aa = tmpdir / "Exports" / "sw_aa.csv"
    csv_z = tmpdir / "Exports" / "sw_z.csv"
    # Rev AC changes the rule-1 wall joinery and member counts, so it compares the rule-1-off reference
    # (Peter's 44-body weldment), which must still match Rev Z member for member.
    ovr = "PanelSpanMax=" if rev_at_least("AC") else ""
    try:
        if not z_path.exists():
            c.check("Rev Z workbook present for compare", False, str(z_path))
            return c
        set_inputs(xl, ws, {**BASE, "K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        run_macro(xl, "SetTestInputOverrides", ovr)
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        shutil.copy2(tmpdir / "Exports" / "sw_placement.csv", csv_aa)
        z_tmp = tmpdir / "revz_compare.xlsm"
        shutil.copy2(z_path, z_tmp)
        z_wb = xl.Workbooks.Open(str(z_tmp), UpdateLinks=0)
        try:
            z_ws = z_wb.Worksheets(DES)
            set_inputs(xl, z_ws, {**BASE, "K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
            run_macro(xl, "SetTestInputOverrides", ovr)
            run_macro(xl, "GenerateCrate", True)
            xl.Calculate()
            z_csv_dir = tmpdir / "Exports_z"
            z_csv_dir.mkdir(exist_ok=True)
            z_csv = z_csv_dir / "sw_placement.csv"
            if (tmpdir / "Exports" / "sw_placement.csv").exists():
                shutil.copy2(tmpdir / "Exports" / "sw_placement.csv", z_csv)
            aa_rows = read_placement(csv_aa) if csv_aa.exists() else []
            z_rows = read_placement(z_csv) if z_csv.exists() else []
            c.check("CSV row count matches Rev Z", len(aa_rows) == len(z_rows), f"aa {len(aa_rows)} z {len(z_rows)}")
            aa_names = sorted(m.get("id", "") for m in aa_rows)
            z_names = sorted(m.get("id", "") for m in z_rows)
            c.check("CSV member names match Rev Z", aa_names == z_names, f"first diff: {set(aa_names) ^ set(z_names)}")
        finally:
            z_wb.Close(False)
            wb.Activate()
    except Exception as e:
        c.check("sw placement compare ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
    return c


def revaa_defined_names_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revaa_no_broken_defined_names")
    bad = []
    try:
        for i in range(1, wb.Names.Count + 1):
            nm = wb.Names(i)
            try:
                v = nm.RefersToRange.Value
                if isinstance(v, str) and v.startswith("#"):
                    bad.append(f"{nm.Name}={v}")
            except Exception:
                if "#REF!" in str(nm.RefersTo):
                    bad.append(f"{nm.Name}={nm.RefersTo}")
        c.check("no broken defined names", not bad, "; ".join(bad[:8]))
    except Exception as e:
        c.check("defined names case ran", False, f"{type(e).__name__}: {e}"[:200])
    return c


def revaa_button_macros_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revaa_button_onaction_macros_exist")
    ws = wb.Worksheets(DES)
    missing = []
    try:
        for shp in ws.Shapes:
            if not shp.Name.startswith("btn"):
                continue
            action = str(shp.OnAction or "")
            if not action:
                missing.append(f"{shp.Name}: no OnAction")
                continue
            macro = action.split("!")[-1] if "!" in action else action
            macro = macro.strip("'")
            found = False
            for i in range(1, wb.VBProject.VBComponents.Count + 1):
                comp = wb.VBProject.VBComponents(i)
                code = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines) if comp.CodeModule.CountOfLines else ""
                if f"Sub {macro}" in code or f"Function {macro}" in code:
                    found = True
                    break
            if not found:
                missing.append(f"{shp.Name}->{macro}")
        c.check("every button OnAction exists in VBA", not missing, "; ".join(missing[:8]))
    except Exception as e:
        c.check("button macro case ran", False, f"{type(e).__name__}: {e}"[:200])
    return c


def failed_generate_harness_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Failed Generate clears BOM and shows error on status line")
    ws = wb.Worksheets(DES)
    try:
        set_inputs(xl, ws, BASE)
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        before = (designer_bom(ws), [r for r in panel_lines(ws)])
        set_inputs(xl, ws, {**BASE, "K2": -1})
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        status = _status_line_text(wb)
        c.check("negative product length is rejected", t10.startswith("INPUT ERROR") or "GENERATE FAILED" in status.upper(),
                f"T10={t10[:120]} status={status[:120]}")
        after = (designer_bom(ws), [r for r in panel_lines(ws)])
        cleared = not after[0] and not after[1]
        c.check("failed Generate clears lumber and panel BOM rows", cleared or after != before,
                f"lumber {len(after[0])} panel {len(after[1])}")
        c.check("status line names the failure before Geometry OK",
                "GENERATE FAILED" in status.upper() or "INPUT ERROR" in status.upper() or t10.startswith("INPUT ERROR"),
                status[:160])
    except Exception as e:
        c.check("failed Generate harness ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
        try:
            run_macro(xl, "SetTestInputOverrides", "")
            run_macro(xl, "GenerateCrate", True)
        except Exception:
            pass
    return c


def p8_blank_saved_case(xl, wb_path: Path, tmpdir: Path) -> Case:
    """Save through Excel COM and reopen: P8 must be blank (Workbook_BeforeSave).
    Uses the harness's own Excel instance: a nested xl_safe.excel_app() calls CoUninitialize on exit,
    which invalidates the harness's live COM objects and crashes Python (access violation)."""
    c = Case("P8 export status blank in saved workbook")
    saved = tmpdir / "p8_save_check.xlsm"
    shutil.copy2(wb_path, saved)
    try:
        xl.EnableEvents = True
        wb2 = xl.Workbooks.Open(str(saved), UpdateLinks=0)
        try:
            ws = wb2.Worksheets(DES)
            ws.Unprotect(Password="")
            ws.Range("P8").Value = "stale export text"
            wb2.Save()
        finally:
            wb2.Close(False)
        wb3 = xl.Workbooks.Open(str(saved), ReadOnly=True, UpdateLinks=0)
        try:
            p8 = str(wb3.Worksheets(DES).Range("P8").Value or "")
            c.check("P8 is blank after save", p8 == "", repr(p8))
            c.check("Designer sheet still protected after save", bool(wb3.Worksheets(DES).ProtectContents), "")
        finally:
            wb3.Close(False)
    except Exception as e:
        c.check("P8 save check ran", False, f"{type(e).__name__}: {e}"[:200])
    return c


def _set_sheath_names(wb, absolute: bool) -> None:
    for nm, abs_addr, rel_addr in (
        ("opt_WallSheath", "$N$4", "$N4"),
        ("opt_LidSheath", "$N$5", "$N5"),
    ):
        addr = abs_addr if absolute else rel_addr
        try:
            wb.Names(nm).Delete()
        except Exception:
            pass
        wb.Names.Add(Name=nm, RefersTo=f"='{DES}'!{addr}")


def sheath_active_cell_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Sheathing honoured when the active cell is not A1")
    ws = wb.Worksheets(DES)
    try:
        # A row-relative name is stored against the active cell. Define it from A1 so
        # $N4/$N5 stay N4/N5; selecting K3 first makes Excel record them as $N6/$N7.
        xl.EnableEvents = False
        ws.Unprotect("")
        ws.Activate()
        ws.Range("A1").Select()
        _set_sheath_names(wb, False)
        wall = str(wb.Names("opt_WallSheath").RefersTo or "").replace(" ", "")
        c.check("opt_WallSheath was set row-relative", "$N$4" not in wall and wall.endswith("$N4"), wall)
        ws.Range("K3").Select()
        cut = wb.Worksheets("Cut List")
        cut.Activate()
        cut.Range("A8").Select()
        set_inputs(xl, ws, {**BASE, "N4": "PLY 3/4", "N5": "OSB 7/16"})
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        odl, odw = num(ws.Range("Q10").Value), num(ws.Range("R10").Value)
        c.check("PLY 3/4 walls give outside 52.5 x 44.5",
                odl is not None and odw is not None and abs(odl - 52.5) <= 0.02 and abs(odw - 44.5) <= 0.02,
                f"{odl} x {odw}")
        mats = [str(r[1] or "") for r in panel_lines(ws) if str(r[0] or "").startswith("Side wall")]
        c.check("side panels are Plywood 3/4", bool(mats) and all(m == "Plywood 3/4" for m in mats), ", ".join(mats))
        t10 = str(ws.Range("T10").Value or "")
        c.check("T10 names Designer Calculator!$N$4", "$N$4" in t10, t10[:220])
    except Exception as e:
        c.check("active-cell sheathing case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        try:
            run_macro(xl, "EnsureAbsoluteSheathNames")
        except Exception:
            try:
                run_macro(xl, "ApplyRevVWorkbookFixes")
            except Exception:
                pass
        try:
            ws.Activate()
        except Exception:
            pass
        set_inputs(xl, ws, BASE)
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        try:
            run_macro(xl, "SetTestInputOverrides", "")
        except Exception:
            pass
    return c


def tbd_exclusion_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("This job's total names TBD items")
    ws = wb.Worksheets(DES)
    sl6 = wb.Worksheets("Stock Lumber")
    saved6 = {}
    if rev_at_least("AD"):
        # Rev AD prices every stock row (ballpark); blank the 6x6 prices here so the TBD safety net is still exercised
        for r in range(5, 104):
            if str(sl6.Cells(r, 1).Value or "").strip() == "6x6":
                saved6[r] = sl6.Cells(r, 6).Value
                sl6.Cells(r, 6).Value = ""
    try:
        set_inputs(xl, ws, BASE)
        for name, addr in OPTION_CELLS.items():
            ws.Range(addr).Value = "6x6" if name == "opt_Skid" else ""
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        d7 = str(ws.Range("D7").Value or "")
        c.check("T10 names the 6x6 exclusion", "this job's total excludes" in t10 and "6x6" in t10, t10[:240])
        c.check("D7 repeats the exclusion beside the total", "this job's total excludes" in d7 and "6x6" in d7, d7[:240])
    except Exception as e:
        c.check("TBD note case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        for r, v in saved6.items():
            sl6.Cells(r, 6).Value = v
        set_inputs(xl, ws, BASE)
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        try:
            run_macro(xl, "SetTestInputOverrides", "")
        except Exception:
            pass
    return c


def ply_shared_sku_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("PLY deck and plywood walls share one priced SKU")
    ws = wb.Worksheets(DES)
    try:
        set_inputs(xl, ws, {**BASE, "N4": "Plywood 3/4", "N5": "OSB 7/16"})
        for name, addr in OPTION_CELLS.items():
            ws.Range(addr).Value = "Plywood 3/4 solid" if name == "opt_Deck" else ""
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        mats = [(str(r[0] or ""), str(r[1] or "")) for r in panel_lines(ws)]
        side = [m for d, m in mats if d.startswith("Side wall")]
        deck = [m for d, m in mats if d.startswith("Deck")]
        c.check("side walls and the deck are both Plywood 3/4",
                bool(side) and bool(deck) and all(m == "Plywood 3/4" for m in side + deck),
                "; ".join(f"{d}={m}" for d, m in mats))
        prefs = []
        for r in range(13, 43):
            desc = str(ws.Cells(r, 15).Value or "")
            mat = str(ws.Cells(r, 16).Value or "")
            if mat == "Plywood 3/4" and (desc.startswith("Side wall") or desc.startswith("Deck")):
                prefs.append((desc, str(ws.Cells(r, 21).Value or "")))
        pooled = [p for p in prefs if p[1] == "(pooled)"]
        sized = [p for p in prefs if p[1] not in ("", "(pooled)")]
        c.check("PLY deck and plywood walls share one nest",
                bool(pooled) and bool(sized),
                "; ".join(f"{d} pref {p}" for d, p in prefs) or "no plywood lines")
        cl = wb.Worksheets("Cut List")
        sheet_mats, cut_desc = [], []
        for r in range(5, 80):
            kind = str(cl.Cells(r, 10).Value or "")
            if kind == "":
                break
            mat = str(cl.Cells(r, 12).Value or "")
            if kind == "SHEET" and mat.lower() == "plywood 3/4":
                sheet_mats.append(mat)
            if kind == "CUT" and mat == "Plywood 3/4":
                cut_desc.append(str(cl.Cells(r, 13).Value or ""))
        c.check("cut list nests deck and side walls on Plywood 3/4",
                bool(sheet_mats) and any(d.startswith("Side") for d in cut_desc) and any("Deck" in d for d in cut_desc),
                f"sheets {sheet_mats}; cuts {cut_desc[:8]}")
        ps = wb.Worksheets("Purchase Summary")
        bought = []
        for r in range(160, 210):
            name = str(ps.Cells(r, 1).Value or "").strip()
            qty = num(ps.Cells(r, 4).Value) or 0
            if name and qty > 0:
                bought.append((name, qty, ps.Cells(r, 7).Value))
        ply_rows = [b for b in bought if b[0].replace(" ", "").lower() in ("ply3/4", "plywood3/4")]
        priced = [b for b in ply_rows if b[0].lower() == "plywood 3/4" and num(b[2]) is not None and num(b[2]) > 0]
        c.check("one priced Plywood 3/4 purchase line", len(priced) == 1 and len(ply_rows) == 1,
                "; ".join(f"{n} qty {q:g} ext {e!r}" for n, q, e in ply_rows) or "none")
        d7 = str(ws.Range("D7").Value or "")
        c.check("Plywood 3/4 is not listed as TBD", "plywood 3/4" not in d7.lower(), d7[:200])
    except Exception as e:
        c.check("shared plywood SKU case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        try:
            run_macro(xl, "SetTestInputOverrides", "")
        except Exception:
            pass
    return c


def bad_sheath_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Unknown sheathing text falls back to OSB")
    ws = wb.Worksheets(DES)
    try:
        for bad in ("OSB 7/61", "Plywood 7/16"):
            set_inputs(xl, ws, {**BASE, "N4": bad})
            for addr in OPTION_CELLS.values():
                ws.Range(addr).Value = ""
            run_macro(xl, "SetTestInputOverrides", "")
            run_macro(xl, "GenerateCrate", True)
            xl.Calculate()
            t10 = str(ws.Range("T10").Value or "")
            odl, odw = num(ws.Range("Q10").Value), num(ws.Range("R10").Value)
            c.check(f"{bad} is named with $N$4", bad in t10 and "$N$4" in t10, t10[:220])
            c.check(f"{bad} falls back to OSB plan 51.875 x 43.875",
                    odl is not None and odw is not None and abs(odl - 51.875) <= 0.02 and abs(odw - 43.875) <= 0.02,
                    f"{odl} x {odw}")
    except Exception as e:
        c.check("bad sheathing case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        try:
            run_macro(xl, "SetTestInputOverrides", "")
        except Exception:
            pass
    return c


def legacy_skid_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Legacy skid_build load")
    ws = wb.Worksheets(DES)
    try:
        run_macro(xl, "LoadJobFromFile", str(FIXTURES / "legacy_skid_4x4.json"))
        t10 = str(ws.Range("T10").Value or "")
        af = ws.Range("AF64").Value
        ah = str(ws.Range("AH35").Value or "")
        c.check("unrecognised 4x4 is named", "4x4" in t10 and "not recognised" in t10.lower(), t10[:240])
        c.check("Skid (AF64) left blank", af in (None, ""), repr(af))
        c.check("AH35 is retired / superseded by opt_Skid", ("superseded" in ah.lower() and "opt_Skid" in ah) or "retired" in ah.lower(), ah)
        run_macro(xl, "LoadJobFromFile", str(FIXTURES / "legacy_skid_2ply.json"))
        warn = str(run_macro(xl, "LastJobLoadWarn") or "")
        mapped = ws.Range("AF64").Value
        ah2 = str(ws.Range("AH35").Value or "")
        c.check("2-ply 2x6 maps to 2x6 stacked flat x2", mapped == "2x6 stacked flat x2", repr(mapped))
        c.check("a recognised legacy skid does not warn", warn == "", warn)
        c.check("AH35 mirrors the mapped skid (or is retired)", ("superseded" in ah2.lower() and "2x6 stacked flat x2" in ah2) or "retired" in ah2.lower(), ah2)
    except Exception as e:
        c.check("legacy job load ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
        for addr in OPTION_CELLS.values():
            ws.Range(addr).Value = ""
        try:
            run_macro(xl, "ShowSkidBuildSuperseded")
        except Exception:
            pass
    return c


# ---------------------------------------------------------------- Rev AB cases (runners, rounding, colours, rules)

AB_ROUND = "CutRound=0.25;CutMinLen=6;RunnerMidOver=48"


def _ab_generate(xl, wb, vals: dict, ovr: str = AB_ROUND, cells: dict | None = None) -> dict:
    ws = wb.Worksheets(DES)
    ws.Unprotect("")
    for addr in OPTION_CELLS.values():
        ws.Range(addr).MergeArea.ClearContents()
    for a, v in (cells or {}).items():
        ws.Range(a).MergeArea.Cells(1, 1).Value = v
    set_inputs(xl, ws, {**BASE, **vals})
    run_macro(xl, "SetTestInputOverrides", ovr)
    run_macro(xl, "GenerateCrate", True)
    xl.CalculateFull()
    lum = [[ws.Cells(r, k).Value for k in range(2, 7)] for r in range(13, 43) if ws.Cells(r, 2).Value]
    pan = [[ws.Cells(r, k).Value for k in range(15, 21)] for r in range(13, 43) if ws.Cells(r, 15).Value]
    sw = wb.Worksheets("SW Export")
    last = sw.Cells(sw.Rows.Count, 1).End(-4162).Row
    hdr = [str(sw.Cells(1, k).Value or "") for k in range(1, 18)]
    rows = [dict(zip(hdr, [sw.Cells(r, k).Value for k in range(1, 18)])) for r in range(2, last + 1)]
    return dict(od=str(ws.Range("P10").Value or ""), pcs=(num(ws.Range("C6").Value) or 0) + (num(ws.Range("P6").Value) or 0),
                price=num(ws.Range("C7").Value), t10=str(ws.Range("T10").Value or ""), j9=str(ws.Range("J9").Value or ""),
                lum=lum, pan=pan, hdr=hdr, rows=rows,
                cuts=(str(ws.Range("AH98").Value or ""), str(ws.Range("AI98").Value or "")))


def _q(v, q=0.25) -> bool:
    return v is not None and abs(v / q - round(v / q)) < 1e-6


def revab_rounding_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revab_cut_rounding_equal_parts_sheet_widths")
    try:
        ref = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        c.check("reference OD unchanged 60 x 35 x 40.9375", ref["od"].startswith("60 x 35 x 40.9375"), ref["od"])
        want_pcs = 57 if rev_at_least("AC") else 67
        c.check(f"reference {want_pcs} pieces", ref["pcs"] == want_pcs, f"{ref['pcs']:g}")
        bad = [f"{r[0]} {r[2]}" for r in ref["lum"] if not _q(num(r[2]))]
        c.check("reference lumber cuts on 1/4 in", not bad, "; ".join(bad)[:200])
        badp = [f"{r[0]} {r[2]}x{r[3]}" for r in ref["pan"] if not (_q(num(r[2])) and _q(num(r[3])))]
        c.check("reference panel cuts on 1/4 in", not badp, "; ".join(badp)[:200])
        n_unique = len({(str(r[1]), round(num(r[2]) or 0, 4)) for r in ref["lum"]})
        c.check("status line shows the unique-cut count", f"{n_unique} unique cuts" in ref["j9"], ref["j9"][:200])
        c.check("Rule 4 result row filled", ref["cuts"][0] == "OK" and f"{n_unique} unique cut lengths" in ref["cuts"][1], str(ref["cuts"]))
        pj = _ab_generate(xl, wb, {"K2": 66, "M2": 51, "K3": 28, "M3": 0})
        c.check("Peter 66x51x28 OD rounded to 70 x 55 x 35.9375", pj["od"].startswith("70 x 55 x 35.9375"), pj["od"])
        c.check("Peter job note names the grown clear inside", "clear inside grown from 66 x 51 x 28" in pj["t10"], pj["t10"][:200])
        bad = [f"{r[0]} {r[2]}" for r in pj["lum"] if not _q(num(r[2]))]
        c.check("Peter job lumber cuts on 1/4 in", not bad, "; ".join(bad)[:200])
        lg = _ab_generate(xl, wb, {"K2": 96, "M2": 48, "K3": 48, "M3": 0})
        c.check("96x48x48 OD 100 x 52 x 55.9375", lg["od"].startswith("100 x 52 x 55.9375"), lg["od"])
        ends = [r for r in lg["pan"] if str(r[0]).startswith("End wall")]
        c.check("96x48x48 end wall pieces are full sheet width (48 in, no vertical seam)",
                ends and all(abs((num(r[2]) or 0) - 48) < 1e-6 for r in ends), str(ends))
        sides = [num(r[2]) for r in lg["pan"] if str(r[0]).startswith("Side wall")]
        if rev_at_least("AC"):  # Rev AC rule 1: side sheets stand vertical (strong axis across the rails), seams on verticals
            along = [num(r[3]) for r in lg["pan"] if str(r[0]).startswith("Side wall")]
            c.check("96x48x48 side wall pieces at most one sheet width (48 in) along the wall", along and max(along) <= 48 + 1e-6, str(along))
        else:
            c.check("96x48x48 side wall seam on a half-sheet width (24 in piece)", 24.0 in sides, str(sides))
        mids = {}
        for r in lg["rows"]:
            d = str(r.get("Description") or "")
            if rev_at_least("AC") and r.get("Group") in ("SideVert", "EndVert"):  # Rev AC: verticals are the cut-between members
                key = (str(r.get("Group")), round(num(r.get("Y1")) or 0, 3) if r.get("Group") == "SideVert" else round(num(r.get("X1")) or 0, 3),
                       round(min(num(r.get("Z1")) or 0, num(r.get("Z2")) or 0), 3))
                mids.setdefault(key, set()).add(round(num(r.get("Length")) or 0, 4))
            elif not rev_at_least("AC") and "mid rail piece" in d:
                key = (str(r.get("Group")), round(abs((num(r.get("Z1")) or 0)), 3), round(abs((num(r.get("Y1")) or 0)), 3) if r.get("Group") == "SideRail" else round(abs((num(r.get("X1")) or 0)), 3))
                mids.setdefault(key, set()).add(round(num(r.get("Length")) or 0, 4))
        uneq = {k: v for k, v in mids.items() if len(v) > 1}
        c.check("vertical pieces in each wall bay row are one length" if rev_at_least("AC") else "braces (mid rail pieces) in each wall row are one length", mids and not uneq, str(uneq)[:200] or f"{len(mids)} rows")
        allcuts = [num(r.get("Length")) for r in lg["rows"] if r.get("Group") not in ("Notch",) and not str(r.get("Group", "")).startswith("Panel")
                   and "diagonal" not in str(r.get("Description", ""))]
        c.check("96x48x48 every lumber piece length on 1/4 in (SW Export)", all(_q(v) for v in allcuts), str([v for v in allcuts if not _q(v)][:6]))
        off = _ab_generate(xl, wb, {"K2": 66, "M2": 51, "K3": 28, "M3": 0}, ovr="CutRound=")
        c.check("CutRound blank = Rev AA geometry (69.875 x 54.875)", off["od"].startswith("69.875 x 54.875 x 35.9375"), off["od"])
    except Exception as e:
        c.check("rounding case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, wb.Worksheets(DES), BASE)
    return c


def revab_runners_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revab_runners_1x4_under_skids")
    try:
        off = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        on = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}, cells={"AF82": "Yes"})
        c.check("runners default off (AF82 blank)", not [r for r in off["rows"] if r.get("Group") == "Runner"], "")
        run = [r for r in on["rows"] if r.get("Group") == "Runner"]
        c.check("reference: 2 runners (35 in skids, no middle one)", len(run) == 2, str(len(run)))
        c.check("runner profile 1x4, 3.5 x 0.75", all(str(r.get("ProfileKey")) == "1x4" and abs(num(r.get("FaceIn")) - 3.5) < 1e-6
                                                         and abs(num(r.get("ThickIn")) - 0.75) < 1e-6 for r in run), str(run[:1])[:200])
        c.check("runners along the full length at the skid ends", all(abs(num(r.get("Length")) - 60) < 1e-6 for r in run)
                and sorted(round(num(r.get("Y1")), 4) for r in run) == [1.75, 33.25], str([(r.get("Y1"), r.get("Length")) for r in run]))
        c.check("runners sit on the floor (z 0..0.75)", all(abs(num(r.get("Z1")) - 0.375) < 1e-6 for r in run), "")
        def mkey(r):  # IDs shift when runners are added, so match on group / description / plan position
            return (r.get("Group"), r.get("Description"), round(num(r.get("X1")) or 0, 4), round(num(r.get("Y1")) or 0, 4),
                    round(num(r.get("X2")) or 0, 4), round(num(r.get("Y2")) or 0, 4))
        zoff, zon = {}, {}
        for rows_, dst, dz in ((off["rows"], zoff, 0.75), (on["rows"], zon, 0.0)):
            for r in rows_:
                if r.get("Group") != "Runner":
                    dst.setdefault(mkey(r), []).append(round((num(r.get("Z1")) or 0) + dz, 4))
        lift = [k for k in set(zoff) | set(zon) if sorted(zoff.get(k, [])) != sorted(zon.get(k, []))]
        c.check("everything else lifted exactly 0.75 in", not lift and len(on["rows"]) == len(off["rows"]) + 2, str(lift[:5]))
        c.check("OD height +0.75 (41.6875)", on["od"].startswith("60 x 35 x 41.6875"), on["od"])
        sk_on = sorted((num(r.get("FaceIn")), num(r.get("ThickIn")), r.get("ThickAxis")) for r in on["rows"] if r.get("Group") == "Skid")
        sk_off = sorted((num(r.get("FaceIn")), num(r.get("ThickIn")), r.get("ThickAxis")) for r in off["rows"] if r.get("Group") == "Skid")
        c.check("fork opening height unchanged (same skids, only lifted; note says so)",
                sk_on == sk_off and "fork opening height unchanged at" in on["t10"], on["t10"][:0])
        c.check("pieces +2", on["pcs"] == off["pcs"] + 2, f"{off['pcs']:g} -> {on['pcs']:g}")
        c.check("BOM line Runner 1x4 60 x 2", any(str(r[0]).startswith("Runner") and str(r[1]) == "1x4" and abs(num(r[2]) - 60) < 1e-6 and num(r[3]) == 2 for r in on["lum"]), str(on["lum"][-2:]))
        c.check("T10 note: forks enter above the runners, opening height unchanged",
                "Runners: 2 x 1x4" in on["t10"] and "fork opening height unchanged" in on["t10"], on["t10"][:200])
        if rev_at_least("AD"):
            # Rev AD: 1x4 has a ballpark price (Peter approved), so the total includes the runners
            c.check("1x4 priced (Rev AD ballpark): total does not exclude it", "1x4" not in str(wb.Worksheets(DES).Range("D7").Value or ""), str(wb.Worksheets(DES).Range("D7").Value))
        else:
            c.check("price TBD for 1x4: total excludes it (named)", "1x4" in on["t10"] + str(wb.Worksheets(DES).Range("D7").Value or ""), str(wb.Worksheets(DES).Range("D7").Value))
        sl = wb.Worksheets("Stock Lumber")
        stock = {int(num(sl.Cells(r, 2).Value) or 0): (str(sl.Cells(r, 3).Value), str(sl.Cells(r, 6).Value)) for r in range(5, 105) if str(sl.Cells(r, 1).Value or "").strip() == "1x4"}
        if rev_at_least("AD"):
            c.check("Stock Lumber 1x4 at 96 / 120 / 144, active, ballpark priced", all(stock.get(L, ("", ""))[0] == "Yes" and (num(stock.get(L, ("", "0"))[1]) or 0) > 0 for L in (96, 120, 144)), str(stock))
        else:
            c.check("Stock Lumber 1x4 at 96 / 120 / 144, active, price TBD", all(stock.get(L, ("", ""))[0] == "Yes" and stock.get(L, ("", ""))[1] == "TBD" for L in (96, 120, 144)), str(stock))
        pj = _ab_generate(xl, wb, {"K2": 66, "M2": 51, "K3": 28, "M3": 0}, cells={"AF82": "Yes"})
        run = sorted(round(num(r.get("Y1")), 4) for r in pj["rows"] if r.get("Group") == "Runner")
        c.check("Peter job (55 in skids > 48): 3 runners incl. a middle one", run == [1.75, 27.5, 53.25], str(run))
        c.check("Peter job OD 70 x 55 x 36.6875", pj["od"].startswith("70 x 55 x 36.6875"), pj["od"])
        c.check("runner rows carry the Runners colour", all(str(r.get("Color") or "") == ("200;166;116" if rev_at_least("AC") else "90;90;90") for r in pj["rows"] if r.get("Group") == "Runner"), "")
    except Exception as e:
        c.check("runners case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, wb.Worksheets(DES), BASE)
    return c


def revab_runners_fourway_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revab_runners_clear_of_4way_openings")
    try:
        d = _ab_generate(xl, wb, {"K2": 48, "M2": 40, "K3": 36, "M3": 0}, cells={"AF64": "4x4", "AF80": "4-way", "AF82": "Yes"})
        run = [r for r in d["rows"] if r.get("Group") == "Runner"]
        notches = [r for r in d["rows"] if r.get("Group") == "Notch"]
        spans = sorted({(round(min(num(n.get("Y1")), num(n.get("Y2"))), 4), round(max(num(n.get("Y1")), num(n.get("Y2"))), 4)) for n in notches})
        clash = []
        for r in run:
            y = num(r.get("Y1"))
            for a, b in spans:
                if y + 1.75 > a + 1e-6 and y - 1.75 < b - 1e-6:
                    clash.append((y, a, b))
        c.check("4-way: runners present", len(run) >= 2, str(len(run)))
        c.check("4-way: no runner crosses a fork opening (notch span)", not clash and spans, f"{clash} spans {spans}")
        c.check("4-way: notches lifted with the skids", all(abs(num(n.get("Z1")) - (0.75 + 0.75)) < 1e-6 for n in notches), str([n.get("Z1") for n in notches][:3]))
    except Exception as e:
        c.check("4-way runners case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        ws = wb.Worksheets(DES)
        for a in ("AF64", "AF80", "AF82"):
            ws.Range(a).MergeArea.ClearContents()
        set_inputs(xl, ws, BASE)
    return c


def revab_colors_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revab_sw_colours_from_table")
    ws = wb.Worksheets(DES)
    old = ws.Range("AH106").Value
    try:
        rng = wb.Names("SWColorTable").RefersToRange
        labels = [str(rng.Cells(r, 1).Value) for r in range(1, rng.Rows.Count + 1)]
        c.check("colour table rows (editable, in the rules area)", labels == ["Skids", "Stringers", "Deck", "OSB walls", "Wall frames", "Lid", "Braces", "Runners"], str(labels))
        c.check("colour table sits in AD106:AH113", rng.Address.replace("$", "") == "AD106:AH113", rng.Address)
        d = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        c.check("SW Export has a Color column", d["hdr"][16] == "Color", str(d["hdr"]))
        if rev_at_least("AC"):  # Rev AC: realistic defaults - OSB tan walls and lid, pine / SPF blond lumber
            want = {"Skid": "205;172;122", "Stringer": "214;181;131", "Deck": "226;196;146", "PanelSide": "196;158;104", "PanelEnd": "196;158;104",
                    "SideVert": "222;190;140", "PanelLid": "196;158;104", "LidCleat": "222;190;140"}
            want_brace = "210;176;124"
        else:
            want = {"Skid": "110;70;40", "Stringer": "160;100;50", "Deck": "222;184;135", "PanelSide": "230;205;150", "PanelEnd": "230;205;150",
                    "SideVert": "190;140,80".replace(",", ";"), "PanelLid": "150;170;110", "LidCleat": "150;170;110"}
            want_brace = "200;110;60"
        bad = [(r.get("Group"), r.get("Color")) for r in d["rows"] if r.get("Group") in want and str(r.get("Color")) != want[r.get("Group")]]
        c.check("each group coloured from the table", not bad, str(bad[:4]))
        db = _ab_generate(xl, wb, {"K2": 96, "M2": 48, "K3": 48, "M3": 0}) if rev_at_least("AC") else d  # Rev AC reference has no mid rails
        braces = {str(r.get("Color")) for r in db["rows"] if ("mid rail" if rev_at_least("AC") else "mid rail piece") in str(r.get("Description"))}
        c.check("mid rail pieces use the Braces colour", braces == {want_brace}, str(braces))
        ws.Range("AH106").Value = "10,20,30"
        d2 = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        c.check("editing the table recolours the export (not hardcoded)", all(str(r.get("Color")) == "10;20;30" for r in d2["rows"] if r.get("Group") == "Skid"), "")
        mac = (ROOT / "sw_macros" / "ExportCrateWeldment.bas").read_text(encoding="utf-8")
        c.check("macro reads the colour from the CSV (no RGB constants per group)", "cols(16)" in mac and "Sub ColourBodies" in mac and "110" not in mac.split("Sub ColourBodies")[1][:2000], "")
        c.check("macro colours bodies once after the build (no per-feature appearance calls)", "ApplyColor" not in mac and "SetMaterialPropertyValues2" not in mac
                and "If APPLY_SW_COLOURS Then" in mac and "ColourBodies Part, nameIdx" in mac and mac.find("Part.SaveAs4(outPath") < mac.find("ColourBodies Part, nameIdx") < mac.find("Part.Save3("), "")  # Rev AF: SaveAs4, then colours, then Save3
        c.check("macro has a Runners folder", '"Runners"' in mac, "")
    except Exception as e:
        c.check("colours case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        ws.Range("AH106").Value = old
        set_inputs(xl, ws, BASE)
    return c


def revab_rule1_note_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revab_rule1_note_uses_real_bays")
    try:
        ref = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        pj = _ab_generate(xl, wb, {"K2": 66, "M2": 51, "K3": 28, "M3": 0})
        for nm, d in (("reference", ref), ("Peter job", pj)):
            c.check(f"{nm}: no stale 'bays were up to 53 x 56.125'", "bays were up to" not in d["t10"], d["t10"][:120])
            c.check(f"{nm}: note gives the crate's own bays", "largest bays without rule 1: walls" in d["t10"], "")
        m1 = re.search(r"without rule 1: walls ([\d.]+) x ([\d.]+) in", ref["t10"])
        m2 = re.search(r"without rule 1: walls ([\d.]+) x ([\d.]+) in", pj["t10"])
        c.check("reference and Peter job bays differ", m1 and m2 and m1.groups() != m2.groups(), f"{m1 and m1.groups()} vs {m2 and m2.groups()}")
        c.check("reference bays without rule 1 = 53 x 29 (60 in wall between the corner verticals)", m1 and m1.groups() == ("53", "29"), str(m1 and m1.groups()))
    except Exception as e:
        c.check("rule 1 note case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, wb.Worksheets(DES), BASE)
    return c


def revab_rule4_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revab_rule4_short_and_overstock_cuts")
    try:
        d = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}, ovr=AB_ROUND.replace("CutMinLen=6", "CutMinLen=13"))
        c.check("cuts under CutMinLen flagged as a WARNING", "Rule 4:" in d["t10"] and "under 13 in" in d["t10"], d["t10"][:200])
        c.check("Rule 4 needs attention", d["cuts"][0] == "needs attention", str(d["cuts"]))
        c.check("status line flags the cuts", "cuts need attention" in d["j9"], d["j9"][:200])
        sp = _ab_generate(xl, wb, {"K2": 150, "M2": 40, "K3": 40, "M3": 0},
                          ovr=AB_ROUND + ";ScabLenFactor=4;SpliceKeepOut=6;SpliceStagger=24;SpliceFastPerSide=6")
        c.check("members longer than the longest stock flagged (spliced)", "longer than the longest stock are spliced" in sp["t10"] and "spliced)" in sp["cuts"][1], sp["cuts"][1])
        badp = [f"{r[0]} {r[2]}" for r in sp["lum"] if not _q(num(r[2]))]
        c.check("spliced pieces and scabs on 1/4 in", not badp, "; ".join(badp)[:200])
        lg = _ab_generate(xl, wb, {"K2": 300, "M2": 40, "K3": 40, "M3": 0},
                          ovr=AB_ROUND + ";ScabLenFactor=4;SpliceKeepOut=6;SpliceStagger=24;SpliceFastPerSide=6")
        c.check("cuts over 2 x stock flagged by rule 4", "longer than the longest stock:" in lg["t10"] and lg["cuts"][0] == "needs attention", lg["cuts"][1])
    except Exception as e:
        c.check("rule 4 case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, wb.Worksheets(DES), BASE)
    return c


def revab_setup_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revab_setup_cells")
    ws = wb.Worksheets(DES)
    try:
        c.check("opt_Runners -> AF82", wb.Names("opt_Runners").RefersTo.replace("$", "").endswith("!AF82"), wb.Names("opt_Runners").RefersTo)
        c.check("runner option label", "Runners" in str(ws.Range("AD82").Value), str(ws.Range("AD82").Value))
        c.check("runner option list No,Yes", str(ws.Range("AF82").Validation.Formula1) == "No,Yes", str(ws.Range("AF82").Validation.Formula1))
        for nm, addr, v in (("CutRound", "AH101", 0.25), ("CutMinLen", "AH102", 6), ("RunnerMidOver", "AH103", 48), ("RuleCuts", "AH98", None)):
            ref = wb.Names(nm).RefersTo.replace("$", "")
            c.check(f"{nm} -> {addr}", ref.endswith("!" + addr), ref)
            if v is not None:
                c.check(f"{nm} default {v}", num(ws.Range(addr).Value) == v, str(ws.Range(addr).Value))
        c.check("print area covers the colour table", "113" in str(ws.PageSetup.PrintArea), str(ws.PageSetup.PrintArea))
    except Exception as e:
        c.check("setup case ran", False, f"{type(e).__name__}: {e}"[:200])
    return c


# ---------------------------------------------------------------- Rev AC cases (reference joinery, realistic colours)

PETER_BOM = sorted([("2x4", 60.0, 6), ("2x4", 29.0, 4), ("2x4", 31.125, 4), ("2x4", 27.5, 4), ("2x4", 28.0, 2)])


def _bands(ranges, tol=1e-3):
    out = []
    for lo, hi in sorted(ranges):
        if out and lo <= out[-1][1] + tol:
            out[-1][1] = max(out[-1][1], hi)
        else:
            out.append([lo, hi])
    return out


def _joinery_problems(rows) -> list:
    """Rails (top, bottom and mid) run the full wall length; every vertical spans exactly one gap between rail bands."""
    probs = []
    for rg, vg, wall_ax, run_ax in (("SideRail", "SideVert", "Y1", "X"), ("EndRail", "EndVert", "X1", "Y")):
        rails = [r for r in rows if r.get("Group") == rg]
        verts = [r for r in rows if r.get("Group") == vg]
        if not rails or not verts:
            probs.append(f"{rg}/{vg} missing")
            continue
        full = max(abs((num(r.get(run_ax + "2")) or 0) - (num(r.get(run_ax + "1")) or 0)) for r in rails)
        short = [r.get("MemberID") for r in rails if abs(abs((num(r.get(run_ax + "2")) or 0) - (num(r.get(run_ax + "1")) or 0)) - full) > 1e-3]
        if short:
            probs.append(f"{rg} not full length: {short[:4]}")
        for wall in sorted({round(num(r.get(wall_ax)) or 0, 3) for r in rails}):
            bands = _bands([((num(r.get("Z1")) or 0) - (num(r.get("FaceIn")) or 0) / 2, (num(r.get("Z1")) or 0) + (num(r.get("FaceIn")) or 0) / 2)
                            for r in rails if round(num(r.get(wall_ax)) or 0, 3) == wall])
            gaps = {(round(bands[i][1], 3), round(bands[i + 1][0], 3)) for i in range(len(bands) - 1)}
            wr = [r for r in rails if round(num(r.get(wall_ax)) or 0, 3) == wall]
            r_lo = min(min(num(r.get(run_ax + "1")) or 0, num(r.get(run_ax + "2")) or 0) for r in wr)
            r_hi = max(max(num(r.get(run_ax + "1")) or 0, num(r.get(run_ax + "2")) or 0) for r in wr)
            for v in verts:
                if round(num(v.get(wall_ax)) or 0, 3) != wall:
                    continue
                vc = num(v.get(run_ax + "1")) or 0; hf = (num(v.get("FaceIn")) or 0) / 2
                if vc - hf < r_lo - 1e-3 or vc + hf > r_hi + 1e-3:
                    probs.append(f"{v.get('MemberID')} {v.get('Description')} {vc - hf:g}-{vc + hf:g} overhangs the rails {r_lo:g}-{r_hi:g}")
                z = sorted((num(v.get("Z1")) or 0, num(v.get("Z2")) or 0))
                if (round(z[0], 3), round(z[1], 3)) not in gaps:
                    probs.append(f"{v.get('MemberID')} {v.get('Description')} z {z[0]:g}-{z[1]:g} not between rails {sorted(gaps)}")
    return probs


def revac_joinery_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revac_wall_joinery_rails_through_verticals_between")
    try:
        off = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}, ovr="PanelSpanMax=;CutRound=")
        agg = {}
        for r in off["lum"]:
            if any(k in str(r[0]).lower() for k in ("skid", "stringer", "deck", "runner")):
                continue
            k = (str(r[1]), round(num(r[2]) or 0, 4))
            agg[k] = agg.get(k, 0) + int(num(r[3]) or 0)
        bom = sorted((a, b, q) for (a, b), q in agg.items())
        c.check("rule 1 off + rounding off reference = Peter's weldment BOM (walls + lid)", bom == PETER_BOM, str(bom))
        c.check("rule 1 off reference: 44 pieces", off["pcs"] == 44, f"{off['pcs']:g}")
        p = _joinery_problems(off["rows"])
        c.check("rule 1 off reference: rails full length, verticals between the rails", not p, "; ".join(p)[:300])
        ref = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0})
        c.check("default reference: 57 pieces (Rev AB 67)", ref["pcs"] == 57, f"{ref['pcs']:g}")
        lg = _ab_generate(xl, wb, {"K2": 96, "M2": 48, "K3": 48, "M3": 0})
        mids = [r for r in lg["rows"] if r.get("Group") == "SideRail" and "mid rail" in str(r.get("Description"))]
        c.check("96x48x48: side mid rails run the full 100 in", mids and all(abs((num(r.get("Length")) or 0) - 100) < 1e-6 for r in mids),
                str([(r.get("Description"), r.get("Length")) for r in mids][:4]))
        emids = [r for r in lg["rows"] if r.get("Group") == "EndRail" and "mid rail" in str(r.get("Description"))]
        erail = {round(num(r.get("Length")) or 0, 4) for r in lg["rows"] if r.get("Group") == "EndRail"}
        c.check("96x48x48: end mid rails as long as the end rails", emids and len(erail) == 1, str(erail))
        c.check("no 'mid rail piece' left", not [r for r in ref["rows"] + lg["rows"] if "mid rail piece" in str(r.get("Description"))], "")
        for nm, d in (("default reference", ref),
                      ("Peter 66x51x28", _ab_generate(xl, wb, {"K2": 66, "M2": 51, "K3": 28, "M3": 0})),
                      ("Peter job + runners", _ab_generate(xl, wb, {"K2": 66, "M2": 51, "K3": 28, "M3": 0}, cells={"AF82": "Yes"})),
                      ("96x48x48", lg)):
            p = _joinery_problems(d["rows"])
            c.check(f"{nm}: rails full length, verticals between the rails", not p, "; ".join(p)[:300])
            n_sw = sum(1 for r in d["rows"] if not str(r.get("Group", "")).startswith("Panel") and r.get("Group") not in ("Notch",))
            n_xl = sum(int(num(r[3]) or 0) for r in d["lum"])
            c.check(f"{nm}: SW export lumber bodies = Excel cut-list pieces", n_sw == n_xl, f"SW {n_sw} vs Excel {n_xl}")
        mac = (ROOT / "vba" / "HouseStyle.bas").read_text(encoding="utf-8")
        c.check("HouseStyle builds full-length mid rails (no mid rail pieces)", '"Side mid rail"' in mac and '"Side mid rail piece"' not in mac, "")
    except Exception as e:
        c.check("joinery case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, wb.Worksheets(DES), BASE)
    return c


def _wall_bays(rows) -> list:
    """(wall, bay width, bay height) of every framed wall bay, from the SW Export member boxes."""
    out = []
    for rg, vg, wall_ax, run_ax in (("SideRail", "SideVert", "Y1", "X1"), ("EndRail", "EndVert", "X1", "Y1")):
        rails = [r for r in rows if r.get("Group") == rg]
        verts = [r for r in rows if r.get("Group") == vg]
        for wall in sorted({round(num(r.get(wall_ax)) or 0, 3) for r in rails}):
            zb = _bands([((num(r.get("Z1")) or 0) - (num(r.get("FaceIn")) or 0) / 2, (num(r.get("Z1")) or 0) + (num(r.get("FaceIn")) or 0) / 2)
                         for r in rails if round(num(r.get(wall_ax)) or 0, 3) == wall])
            xb = _bands([((num(r.get(run_ax)) or 0) - (num(r.get("FaceIn")) or 0) / 2, (num(r.get(run_ax)) or 0) + (num(r.get("FaceIn")) or 0) / 2)
                         for r in verts if round(num(r.get(wall_ax)) or 0, 3) == wall])
            for i in range(len(xb) - 1):
                for j in range(len(zb) - 1):
                    out.append((f"{rg} {wall:g}", round(xb[i + 1][0] - xb[i][1], 3), round(zb[j + 1][0] - zb[j][1], 3)))
    return out


def revac_rule1_minimal_case(xl, wb, tmpdir: Path) -> Case:
    """Rule 1 (Rev AC): a wall gets extra verticals OR rails only where a bay's short side is over PanelSpanMax."""
    c = Case("revac_rule1_walls_only_where_needed")
    ws = wb.Worksheets(DES)
    try:
        lim = num(ws.Range("AH84").Value) or 24
        c.check("PanelSpanMax default 24 flagged shop default - confirm", lim == 24 and "shop default - confirm" in str(ws.Range("AI84").Value), str(ws.Range("AI84").Value))
        lbl = " ".join(str(ws.Range(f"{col}84").Value or "") for col in ("AD", "AE", "AF", "AG"))
        c.check("PanelSpanMax label explains the per-wall rule", "short side" in lbl, lbl[:160])
        for nm, vals, want_pcs, want_side, want_end in (
                ("reference", {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}, 57, "+2 verticals", "+1 vertical"),
                ("Peter 66x51x28", {"K2": 66, "M2": 51, "K3": 28, "M3": 0}, 63, "no extra members", "+1 vertical"),
                ("96x48x48", {"K2": 96, "M2": 48, "K3": 48, "M3": 0}, 91, "+1 vertical", "no extra members")):
            d = _ab_generate(xl, wb, vals)
            det = str(ws.Range("AI95").Value or "")
            c.check(f"{nm}: {want_pcs} pieces", d["pcs"] == want_pcs, f"{d['pcs']:g}")
            c.check(f"{nm}: side walls {want_side}, end walls {want_end}", f"side walls {want_side}" in det and f"end walls {want_end}" in det, det[:260])
            c.check(f"{nm}: the note names the OSB strong-axis direction", "strong axis" in det or "no extra members, end walls no extra members" in det, det[:200])
            bays = _wall_bays(d["rows"])
            bad = [b for b in bays if min(b[1], b[2]) > lim + 1e-6]
            c.check(f"{nm}: every wall bay's short side <= {lim:g} in", bays and not bad, str(bad[:4]) or f"{len(bays)} bays")
            warn = [p for p in d["t10"].split(" | ") if "Rule 1:" in p and "sheets cannot" in p]
            c.check(f"{nm}: sheets laid the way the span check assumed", not warn, str(warn)[:200])
        d = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}, ovr=AB_ROUND + ";PanelSpanMax=16")
        bays = _wall_bays(d["rows"])
        c.check("PanelSpanMax 16 (editable): every wall bay's short side <= 16 in", bays and all(min(b[1], b[2]) <= 16 + 1e-6 for b in bays), str(bays[:4]))
    except Exception as e:
        c.check("rule 1 case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
    return c


def _rgb(v) -> tuple:
    try:
        return tuple(int(x) for x in str(v).replace(";", ",").split(","))
    except ValueError:
        return ()


def revac_colors_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revac_realistic_default_colours")
    ws = wb.Worksheets(DES)
    try:
        tab = {str(ws.Range(f"AD{r}").Value).strip(): _rgb(ws.Range(f"AH{r}").Value) for r in range(106, 114)}
        c.check("8 colour rows", len(tab) == 8 and all(len(v) == 3 for v in tab.values()), str(tab))
        lid, osb = tab.get("Lid", ()), tab.get("OSB walls", ())
        c.check("lid is OSB tan like the walls (not green)", lid == osb and len(lid) == 3 and lid[0] > lid[1] > lid[2], f"lid {lid} walls {osb}")
        pine = [v for k, v in tab.items() if k not in ("Lid", "OSB walls")]
        c.check("lumber rows are blond pine tones (R > G > B, light)", pine and all(len(v) == 3 and v[0] > v[1] > v[2] and v[0] >= 195 for v in pine), str(pine))
        c.check("lumber groups stay distinguishable", len(set(pine)) == len(pine), str(pine))
        d = _ab_generate(xl, wb, {"K2": 56.125, "M2": 31.125, "K3": 33, "M3": 0}, cells={"AF82": "Yes"})
        green = [(r.get("Group"), r.get("Color")) for r in d["rows"] if (lambda t: len(t) == 3 and t[1] > t[0])(_rgb(r.get("Color")))]
        c.check("no green body in the export", not green, str(green[:4]))
        runner = {str(r.get("Color")) for r in d["rows"] if r.get("Group") == "Runner"}
        c.check("runners in the pine family", runner == {"200;166;116"}, str(runner))
        mac = (ROOT / "sw_macros" / "ExportCrateWeldment.bas").read_text(encoding="utf-8")
        c.check("macro default colours (no CSV Color) are pine / OSB", "Function DefaultColour" in mac and '"196;158;104"' in mac and '"222;190;140"' in mac, "")
    except Exception as e:
        c.check("colours case ran", False, f"{type(e).__name__}: {e}"[:200])
    finally:
        set_inputs(xl, ws, BASE)
    return c



# ---------------------------------------------------------------- Rev AD cases (efficiency)

AD_NEST = ";NestStockLens=96,120,144,192"


def _ad_stock16(wb, on: bool) -> int:
    """Rev AD ships two ballpark 16 ft rows (Stock Lumber note 'Rev AD ballpark'). The generic cases were hand-calculated
    for the Rev AC stock list, so they run with those rows inactive; the Rev AD cases switch them on."""
    sl = wb.Worksheets("Stock Lumber")
    try:
        sl.Unprotect("")
    except Exception:
        pass
    n = 0
    for r in range(5, 104):
        if "rev ad ballpark" in str(sl.Cells(r, 5).Value or "").lower():
            sl.Cells(r, 3).Value = "Yes" if on else "No"
            n += 1
    return n

AD_NAMES = ("NestStockLens", "LoadSizing", "SafetyFactor", "MemberFb", "NearLimit", "DeckGapLoadMax", "SkidSpanMax",
            "SnapTol", "AutoSkidList", "AutoStrList", "LoadSizeMaxRise")


def _ad_stock(wb) -> dict:
    """{profile: [(length, price or None)]} of the ACTIVE Stock Lumber rows."""
    sl = wb.Worksheets("Stock Lumber")
    out: dict = {}
    for r in sl.Range("A5:F103").Value:
        prof, ln, act, price = str(r[0] or "").strip(), num(r[1]), str(r[2] or "").strip().upper(), num(r[5])
        if prof and ln and ln > 0 and act == "YES":
            out.setdefault(prof, []).append((ln, price if price and price > 0 else None))
    return out


def _ad_revac_plan(cuts: list, lens: list, kerf: float) -> list:
    """Rev AC formula method: next-fit decreasing per length, or mixed next-fit (smallest stock >= cut)."""
    s = sorted([c for c in cuts if c <= max(lens) + 1e-9], reverse=True)
    if not s:
        return []

    def single(L):
        n, rem = 0, 0.0
        for c in s:
            if n > 0 and c + kerf <= rem + 1e-9:
                rem -= c + kerf
            else:
                n, rem = n + 1, L - c
        return n
    best = None
    for L in sorted(lens):
        if L + 1e-9 >= s[0]:
            n = single(L)
            key = (n, n * L, L)
            if best is None or key < best[0]:
                best = (key, L)
    boards, rem, open_ = [], 0.0, False
    for c in s:
        if open_ and c + kerf <= rem + 1e-9:
            rem -= c + kerf
        else:
            fit = [L for L in lens if L + 1e-9 >= c]
            if not fit:
                continue
            L = min(fit)
            boards.append(L)
            rem, open_ = L - c, True
    if best is not None:
        sN, sA = best[0][0], best[0][1]
        mN, mA = len(boards), sum(boards)
        if not (mN > 0 and (mN < sN or (mN == sN and mA < sA - 1e-9))):
            return [best[1]] * sN
    return boards


def _ad_lumber_costs(wb, ws) -> tuple:
    """(Rev AD priced cost, Rev AD TBD boards, Rev AC-method priced cost, Rev AC-method TBD boards) for the Designer BOM."""
    stock = _ad_stock(wb)
    kerf = num(ws.Range("D3").Value) or 0.0
    by: dict = {}
    for r in ws.Range("B13:E42").Value:
        prof, cut, qty = str(r[1] or "").strip(), num(r[2]), num(r[3])
        if prof and cut and qty and cut > 0 and qty > 0:
            by.setdefault(prof, []).extend([cut] * int(qty))
    ac_cost = ac_tbd = 0.0
    for prof, cuts in by.items():
        rows = stock.get(prof, [])
        if not rows:
            continue
        price = {ln: p for ln, p in rows}
        for L in _ad_revac_plan(cuts, [ln for ln, _p in rows], kerf):
            if price.get(L):
                ac_cost += price[L]
            else:
                ac_tbd += 1
    ad_cost = ad_tbd = 0.0
    ps = wb.Worksheets("Purchase Summary")
    for a, b, _c, d, _e, f, *_ in ps.Range("A40:I139").Value:
        q = num(d)
        if a and q and q > 0:
            if num(f) and num(f) > 0:
                ad_cost += q * num(f)
            else:
                ad_tbd += q
    return round(ad_cost, 2), int(ad_tbd), round(ac_cost, 2), int(ac_tbd)


def _ad_summary(ws) -> dict:
    keys = ("pieces", "boards", "bf", "waste", "sheets", "sheet_waste", "cost", "margin")
    return {k: (ws.Range("AF%d" % (129 + i)).Value, ws.Range("AG%d" % (129 + i)).Value) for i, k in enumerate(keys)}


def revad_settings_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revad_efficiency_settings_labelled_editable")
    ws = wb.Worksheets(DES)
    for nm in AD_NAMES:
        try:
            cell = wb.Names(nm).RefersToRange
        except Exception:
            c.check(f"{nm} named input exists", False, "missing")
            continue
        lbl = str(ws.Range("AD%d" % cell.Row).MergeArea.Cells(1, 1).Value or "")
        basis = str(ws.Range("AI%d" % cell.Row).Value or "")
        c.check(f"{nm} ({cell.Address}) labelled and unlocked", bool(lbl) and not cell.Locked and
                ("confirm" in basis.lower() or "rev ad" in basis.lower()), f"{lbl[:60]} | {basis[:40]} | value {cell.Value}")
    for nm in ("SafetyFactor", "NearLimit", "DeckGapLoadMax", "SkidSpanMax", "SnapTol", "MemberFb"):
        basis = str(ws.Range("AI%d" % wb.Names(nm).RefersToRange.Row).Value or "")
        c.check(f"{nm} marked shop default - confirm", "shop default - confirm" in basis, basis)
    try:
        sp = wb.Worksheets("Stock Plan")
        c.check("Stock Plan sheet exists and is hidden", sp.Visible == 0, str(sp.Visible))
    except Exception as e:
        c.check("Stock Plan sheet exists", False, str(e)[:80])
    st = _ad_stock(wb)
    c.check("16 ft 2x4 / 2x6 stock rows active and priced", any(l == 192 and p for l, p in st.get("2x4", [])) and
            any(l == 192 and p for l, p in st.get("2x6", [])), str(st.get("2x4")) + " " + str(st.get("2x6")))
    c.check("Skid option note names both skid builds and fork openings",
            "3 in" in str(ws.Range("AD65").Value) and "3.5" in str(ws.Range("AD65").Value), str(ws.Range("AD65").Value))
    return c


def _ad_common(c: Case, xl, wb, ws, tag: str) -> dict:
    sp = wb.Worksheets("Stock Plan")
    t10 = str(ws.Range("T10").Value or "")
    c.check(f"{tag}: generated (no INPUT ERROR / DESIGN FAIL)", not t10.startswith(("INPUT ERROR", "DESIGN FAIL", "GENERATE FAILED")) and bool(t10), t10[:160])
    c.check(f"{tag}: Stock Plan valid (BOM / Cut List / Purchase read it)", sp.Range("B5").Value is True, str(sp.Range("B5").Value))
    cb, pb = cut_list_boards(wb), purchase_boards(wb)
    e6 = num(ws.Range("E6").Value) or 0
    c.check(f"{tag}: Cut List boards = E6 = Purchase", total(cb) == e6 == total(pb) and cb == pb,
            f"Cut List {fmt_boards(cb)} | E6 {g(e6)} | Purchase {fmt_boards(pb)}")
    adc, adt, acc, act = _ad_lumber_costs(wb, ws)
    c.check(f"{tag}: lumber cost not above the Rev AC method (same BOM, same prices)", adc <= acc + 0.01 and adt <= act,
            f"Rev AD ${adc} ({adt} TBD) vs Rev AC method ${acc} ({act} TBD)")
    s = _ad_summary(ws)
    c.check(f"{tag}: efficiency summary written", all(v[1] not in (None, "") for k, v in s.items() if k != "margin"), str(s)[:200])
    pn = panel_nest(wb)
    c.check(f"{tag}: sheet nest inside the sheets, kerf kept", pn["overhang"] <= 1e-6 and pn["kerf_violations"] == 0,
            f"{pn['sheets']} sheet(s), {pn['pieces']} piece(s)")
    return s


def revad_nest_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revad_stock_nest_ref_peter_96")
    ws = wb.Worksheets(DES)
    for tag, vals in (("reference 56.125x31.125x33", {"K2": 56.125, "M2": 31.125, "K3": 33}),
                      ("Peter 66x51x28", {"K2": 66, "M2": 51, "K3": 28}),
                      ("96x48x48", {"K2": 96, "M2": 48, "K3": 48})):
        r = _ab_generate(xl, wb, vals, AB_ROUND + AD_NEST + ";SnapTol=0.25;LoadSizing=Yes")
        s = _ad_common(c, xl, wb, ws, tag)
        c.check(f"{tag}: no weight = house style base (no load sizing note, margin n/a)",
                "Load sizing (" not in r["j9"] + str(ws.Range("T10").Value) and "n/a" in str(s["margin"][1]), str(s["margin"]))
    return c


def revad_load_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revad_load_sizing_margin_kept")
    ws = wb.Worksheets(DES)
    vals = {"K2": 96, "M2": 48, "K3": 48}
    house = _ab_generate(xl, wb, vals, AB_ROUND + AD_NEST + ";SnapTol=;JobWeight=1000;LoadSizing=No")
    hs = _ad_summary(ws)
    r = _ab_generate(xl, wb, vals, AB_ROUND + AD_NEST + ";SnapTol=;JobWeight=1000;LoadSizing=Yes")
    s = _ad_common(c, xl, wb, ws, "96x48x48 1000 lb")
    m = num(s["margin"][1])
    c.check("1000 lb: strength margin of the chosen base >= 1.00 (safety factor kept)", m is not None and m >= 1.0 - 1e-9, str(s["margin"]))
    c.check("1000 lb: lighter or equal to the house style (board feet)", (num(s["bf"][1]) or 0) <= (num(hs["bf"][1]) or 0) + 1e-6,
            f"load sizing {s['bf'][1]} bf vs house {hs['bf'][1]} bf")
    txt = str(ws.Range("T10").Value or "") + " " + r["j9"]
    c.check("1000 lb: load sizing reported in the notes", "Load sizing" in txt, txt[:200])
    r2 = _ab_generate(xl, wb, vals, AB_ROUND + AD_NEST + ";SnapTol=;JobWeight=40000;LoadSizing=Yes")
    s2 = _ad_summary(ws)
    m2 = num(s2["margin"][1])
    txt2 = str(ws.Range("T10").Value or "") + " " + r2["j9"]
    c.check("40000 lb: below-limit design is flagged (engineer it) instead of passed",
            (m2 is not None and m2 >= 1.0) or "engineer it" in txt2, f"margin {s2['margin'][1]} | {txt2[:200]}")
    return c


def revad_skid4x4_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revad_skid_choice_2x6_stacked_or_4x4")
    ws = wb.Worksheets(DES)
    for skid, want_h in (("", "3 H"), ("4x4", "3.5 H")):
        for entry in ("2-way", "4-way"):
            cells = {"AF64": skid, "AF80": entry} if skid else {"AF80": entry}
            r = _ab_generate(xl, wb, {"K2": 66, "M2": 51, "K3": 28}, AB_ROUND + AD_NEST + ";SnapTol=0.25;LoadSizing=Yes", cells)
            fork = str(ws.Range("AD63").Value or "")
            c.check(f"skid {skid or 'default 2x6 stacked'} {entry}: generated, fork opening {want_h}",
                    not r["t10"].startswith(("INPUT ERROR", "DESIGN FAIL", "GENERATE FAILED")) and (want_h in fork or want_h.replace(" H", ".0 H") in fork), f"{fork} | {r['t10'][:100]}")
            skids = [l for l in r["lum"] if "skid" in str(l[0]).lower()]
            prof = "4x4" if skid == "4x4" else "2x6"
            c.check(f"skid {skid or 'default'} {entry}: skid lines use {prof}", skids and all(str(l[1]) == prof for l in skids), str(skids)[:160])
            if entry == "4-way":
                notes = r["t10"] + " " + r["j9"]
                c.check(f"skid {skid or 'default'} 4-way: notch / cut-ply note present", "4-way" in notes or "notch" in notes.lower(), notes[:160])
    return c


def revad_panel_choice_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revad_panel_skid_stringer_dropdowns")
    ws = wb.Worksheets(DES)
    vals = {"K2": 66, "M2": 51, "K3": 28}
    ovr = AB_ROUND + AD_NEST + ";SnapTol=0.25;LoadSizing=Yes"
    _ab_generate(xl, wb, vals, ovr)

    def dv(a):
        try:
            return tuple(x.strip() for x in str(ws.Range(a).Validation.Formula1).split(","))
        except Exception as e:
            return (f"no list ({type(e).__name__})",)
    c.check("J4 default = 2x6 stacked flat x2 (blank Skid option)", ws.Range("J4").Value == "2x6 stacked flat x2", repr(ws.Range("J4").Value))
    c.check("J5 default = 2x6 flat", ws.Range("J5").Value == "2x6 flat", repr(ws.Range("J5").Value))
    c.check("J4 label shows the choice", str(ws.Range("J4").Text).startswith("Skids ") and "2x6 stacked" in str(ws.Range("J4").Text), ws.Range("J4").Text)
    c.check("J4 dropdown = Skid option list", dv("J4") == OPTION_LISTS["opt_Skid"], ", ".join(dv("J4")))
    c.check("J5 dropdown has 2x6 flat and 4x4", dv("J5")[0] == "2x6 flat" and "4x4" in dv("J5") and "2x8 on edge" in dv("J5"), ", ".join(dv("J5")))
    c.check("J4:J5 are unlocked inputs", not ws.Range("J4").Locked and not ws.Range("J5").Locked, "")

    ws.Range("J4").Value = "4x4"
    c.check("J4 = 4x4 writes Skid (AF64)", ws.Range("AF64").Value == "4x4", repr(ws.Range("AF64").Value))
    c.check("J4 change marks STALE", str(ws.Range("P10").Value or "").startswith("STALE"), str(ws.Range("P10").Value))
    ws.Range("J5").Value = "4x4"
    c.check("J5 = 4x4 writes Stringer size (AF66), orientation blank",
            ws.Range("AF66").Value == "4x4" and ws.Range("AF68").Value in (None, ""), f"{ws.Range('AF66').Value!r} {ws.Range('AF68').Value!r}")
    c.check("J5 label shows 4x4", str(ws.Range("J5").Text) == "Stringers 4x4", ws.Range("J5").Text)
    run_macro(xl, "SetTestInputOverrides", ovr)
    run_macro(xl, "GenerateCrate", True)
    xl.CalculateFull()
    lum = [[ws.Cells(r, k).Value for k in range(2, 7)] for r in range(13, 43) if ws.Cells(r, 2).Value]
    t10 = str(ws.Range("T10").Value or "")
    sk = [l for l in lum if "skid" in str(l[0]).lower()]
    st = [l for l in lum if "stringer" in str(l[0]).lower()]
    c.check("4x4 skids + 4x4 stringers from the panel: generated", not t10.startswith(("INPUT ERROR", "DESIGN FAIL", "GENERATE FAILED")) and bool(t10), t10[:160])
    c.check("skid and stringer BOM lines are 4x4", sk and st and all(str(l[1]) == "4x4" for l in sk + st), str(sk + st)[:200])
    c.check("panel still shows the choice after Generate", ws.Range("J4").Value == "4x4" and ws.Range("J5").Value == "4x4",
            f"{ws.Range('J4').Value!r} {ws.Range('J5').Value!r}")

    ws.Range("AF66").Value = "2x8"
    ws.Range("AF68").Value = "on edge"
    c.check("Stringer option cells -> J5 = 2x8 on edge", ws.Range("J5").Value == "2x8 on edge", repr(ws.Range("J5").Value))
    ws.Range("AF64").Value = ""
    c.check("Skid option blank -> J4 = default", ws.Range("J4").Value == "2x6 stacked flat x2", repr(ws.Range("J4").Value))
    ws.Range("J5").Value = "2x6 flat"
    c.check("J5 = default writes blank option cells (house style, load sizing free)",
            ws.Range("AF66").Value in (None, "") and ws.Range("AF68").Value in (None, ""), f"{ws.Range('AF66').Value!r} {ws.Range('AF68').Value!r}")

    # Runners (J6) <-> opt_Runners (AF82)
    c.check("J6 default = No (runners off)", ws.Range("J6").Value == "No", repr(ws.Range("J6").Value))
    _ab_generate(xl, wb, vals, ovr)
    ws.Range("J6").Value = "Yes"
    c.check("J6 = Yes writes Runners (AF82)", ws.Range("AF82").Value == "Yes", repr(ws.Range("AF82").Value))
    c.check("J6 change marks STALE", str(ws.Range("P10").Value or "").startswith("STALE"), str(ws.Range("P10").Value))
    ws.Range("J4").Value = "4x4"
    run_macro(xl, "SetTestInputOverrides", ovr)
    run_macro(xl, "GenerateCrate", True)
    xl.CalculateFull()
    lum = [[ws.Cells(r, k).Value for k in range(2, 7)] for r in range(13, 43) if ws.Cells(r, 2).Value]
    run = [l for l in lum if "runner" in str(l[0]).lower()]
    sk = [l for l in lum if "skid" in str(l[0]).lower()]
    c.check("4x4 skids + runners: runner lines are 1x4, skids 4x4", run and all(str(l[1]) == "1x4" for l in run) and sk and all(str(l[1]) == "4x4" for l in sk),
            str(run + sk)[:200])
    spv = wb.Worksheets("Stock Plan").Range("B5").Value
    c.check("runners (1x4 price text 'TBD'): the cost-optimal Stock Plan is still valid", spv is True, f"B5={spv!r}")
    note = str(ws.Range("AI135").Value or "")
    c.check("runners priced (Rev AD ballpark): no unpriced-stock note", not note.startswith("UNPRICED"), note[:220])
    # safety net: with the 1x4 prices blanked the cost note names the runners as unpriced
    sl = wb.Worksheets("Stock Lumber")
    saved = {r: sl.Cells(r, 6).Value for r in range(5, 104) if str(sl.Cells(r, 1).Value or "").strip() == "1x4"}
    try:
        for r in saved:
            sl.Cells(r, 6).Value = "TBD"
        run_macro(xl, "SetTestInputOverrides", ovr)
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        note = str(ws.Range("AI135").Value or "")
        c.check("safety net: 1x4 price TBD -> cost note says the runners are unpriced", note.startswith("UNPRICED") and "runners" in note, note[:220])
        spv = wb.Worksheets("Stock Plan").Range("B5").Value
        c.check("safety net: 'TBD' price text keeps the Stock Plan valid", spv is True, f"B5={spv!r}")
    finally:
        for r, v in saved.items():
            sl.Cells(r, 6).Value = v
    txt = str(ws.Range("AF137").Value or "")
    c.check("What changed flags the cost comparison (priced stock only)", "cost" not in txt or "priced stock only" in txt, txt[:220])
    ws.Range("AF82").Value = ""
    c.check("Runners option blank -> J6 = No", ws.Range("J6").Value == "No", repr(ws.Range("J6").Value))

    _ab_generate(xl, wb, vals, ovr, {"AF64": "4x4"})
    txt = str(ws.Range("AF137").Value or "")
    c.check("Efficiency summary names a cost change (not 'no change')", "no change" not in txt and "cost" in txt, txt[:200])
    _ab_generate(xl, wb, vals, ovr, {"AF64": "4x4", "AF66": "4x4"})
    base_c, ad_c = num(ws.Range("AF135").Value), num(ws.Range("AG135").Value)
    note = str(ws.Range("AI135").Value or "")
    c.check("4x4 skids + stringers: a Rev AD cost above the baseline is explained by unpriced stock",
            base_c is None or ad_c is None or ad_c <= base_c + 0.005 or note.startswith("UNPRICED"), f"{base_c} -> {ad_c} | {note[:200]}")
    for a in ("AF64", "AF66", "AF68", "AF82"):
        ws.Range(a).MergeArea.ClearContents()
    return c


def revad_orientation_snap_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("revad_sheet_strong_axis_and_deck_snap")
    ws = wb.Worksheets(DES)
    _ab_generate(xl, wb, {"K2": 66, "M2": 51, "K3": 28}, AB_ROUND + AD_NEST + ";PanelSpanMax=24;SnapTol=0.25;LoadSizing=Yes")
    locks = {}
    for r in range(13, 43):
        note = str(ws.Cells(r, 20).Value or "")
        if "sheet long side along" in note:
            locks[r - 12] = ("W" if note.rstrip().endswith("along W") or "along W;" in note else "H",
                             num(ws.Cells(r, 17).Value), num(ws.Cells(r, 18).Value))
    c.check("Rule 1 on: wall pieces carry the sheet strong-axis note", bool(locks), str(locks)[:120])
    cl = wb.Worksheets("Cut List")
    bad, seen, sw, sh = [], 0, None, None
    for row in cl.Range("J5:S400").Value:
        t = row[0]
        if t == "SHEET":
            sw, sh = num(row[4]), num(row[5])
        elif t == "CUT":
            line = int(num(row[6]) or 0)
            if line in locks and sw and sh and abs(sw - sh) > 1e-6:
                side, wv, hv = locks[line]
                along_long = num(row[5]) if sh > sw else num(row[4])
                want = wv if side == "W" else hv
                seen += 1
                if abs(along_long - want) > 1e-6:
                    bad.append((line, row[4], row[5]))
        elif t in (None, ""):
            break
    c.check("Locked wall pieces nested with the strong axis as noted", seen > 0 and not bad, f"{seen} checked, wrong {bad[:4]}")
    base = _ab_generate(xl, wb, {"K2": 60, "M2": 48, "K3": 30}, AB_ROUND + AD_NEST + ";SnapTol=;LoadSizing=")
    snap = _ab_generate(xl, wb, {"K2": 60, "M2": 48, "K3": 30}, AB_ROUND + AD_NEST + ";SnapTol=0.25;LoadSizing=")
    deck0 = [l for l in base["lum"] if str(l[0]).startswith("Deck board")]
    deck1 = [l for l in snap["lum"] if str(l[0]).startswith("Deck board")]
    c.check("Deck snap: outside size unchanged", base["od"] == snap["od"], f"{base['od']} vs {snap['od']}")
    d0 = num(deck0[0][2]) if deck0 else None
    d1 = num(deck1[0][2]) if deck1 else None
    c.check("Deck snap: deck boards shortened by at most SnapTol, only when it saves stock",
            d0 is not None and d1 is not None and 0 <= d0 - d1 <= 0.25 + 1e-9, f"deck cut {d0} -> {d1}")
    return c


def main() -> int:
    args = sys.argv[1:]
    only = None
    if "--only" in args:
        i = args.index("--only")
        only = re.compile(args[i + 1], re.I)
        del args[i:i + 2]
    wb_path = Path(args[0]).resolve() if args else DEFAULT_WB
    global REV, LEGACY_ROUND_OFF
    REV = workbook_rev(wb_path)
    if rev_at_least("AB"):
        LEGACY_ROUND_OFF = True
        OPTION_LISTS["opt_Runners"] = ("No", "Yes")
    if rev_at_least("AD"):
        OPTION_LISTS["opt_StrProf"] = ("2x6", "2x4", "2x8", "4x4")
        OPTION_CELLS["opt_Runners"] = "AF82"
    started = datetime.now()
    tmpdir = Path(tempfile.mkdtemp(prefix="crate_tests_"))
    tmp = tmpdir / wb_path.name
    shutil.copy2(wb_path, tmp)
    cases: list[Case] = [sw_direct_module_case()]
    head = None
    with excel_app(need_vbom=True) as xl:
        wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
        try:
            xl.CalculateFull()
            head = headline(wb, wb_path)
            if rev_at_least("W"):
                cases.append(revw_fixes_case(xl, wb))
            else:
                cases.append(revv_fixes_case(xl, wb))
            cases.append(shop_inputs_case(wb, "start"))
            cases.append(dropdown_case(wb))
            for row in load_cases(REV):
                if only and not only.search(row["case"]):
                    continue
                print(f"running {row['case']}", flush=True)
                try:
                    cases.append(generate_case(xl, wb, tmpdir / "Exports" / "sw_placement.csv", row))
                except Exception as e:  # keep going; record the crash as a FAIL
                    c = Case(row["case"])
                    c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                    cases.append(c)
            for fn in (manual_overlength_case, cutlist_mixed_case, kerf_validation_case, print_setup_case, stale_case,
                       job_roundtrip_case, job_edited_bom_case, import_clear_case, sheath_active_cell_case,
                       tbd_exclusion_case, ply_shared_sku_case, bad_sheath_case, legacy_skid_case,
                       rev_case, vba_master_case):
                if only and not only.search(fn.__name__):
                    continue
                print(f"running {fn.__name__}", flush=True)
                try:
                    cases.append(fn(xl, wb, tmpdir))
                except Exception as e:
                    c = Case(fn.__name__)
                    c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                    cases.append(c)
                finally:
                    try:
                        xl.EnableEvents = True
                    except Exception as e:
                        c = Case(f"Excel still alive after {fn.__name__}")
                        c.check("Excel responds", False, f"{type(e).__name__}: {e}"[:200])
                        cases.append(c)
                        break
            else:
                cases.append(shop_inputs_case(wb, "end of run"))
                if rev_at_least("W"):
                    for fn in (revw_harness_case, failed_generate_harness_case, purchase_live_case):
                        print(f"running {fn.__name__}", flush=True)
                        try:
                            cases.append(fn(xl, wb, tmpdir))
                        except Exception as e:
                            c = Case(fn.__name__)
                            c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                            cases.append(c)
                    if rev_at_least("X"):
                        print("running revx_textfit_case", flush=True)
                        try:
                            cases.append(revx_textfit_case(xl, wb))
                        except Exception as e:
                            c = Case("revx_textfit_case")
                            c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                            cases.append(c)
                    if rev_at_least("Y"):
                        print("running sw_upright_harness_case", flush=True)
                        try:
                            cases.append(sw_upright_harness_case(xl, wb, tmpdir))
                        except Exception as e:
                            c = Case("sw_upright_harness_case")
                            c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                            cases.append(c)
                    if rev_at_least("Z"):
                        for fn in (revz_reference_case, revz_small_long_case, revz_tip_weight_fork_case, revz_status_line_case):
                            print(f"running {fn.__name__}", flush=True)
                            try:
                                cases.append(fn(xl, wb, tmpdir))
                            except Exception as e:
                                c = Case(fn.__name__)
                                c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                                cases.append(c)
                    if rev_at_least("AA"):
                        for fn in (revaa_polish_case, revaa_apprev_ordinal_case, revaa_peter_job_case,
                                   revaa_sw_placement_unchanged_case, revaa_defined_names_case, revaa_button_macros_case):
                            print(f"running {fn.__name__}", flush=True)
                            try:
                                cases.append(fn(xl, wb, tmpdir))
                            except Exception as e:
                                c = Case(fn.__name__)
                                c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                                cases.append(c)
                    if rev_at_least("AB"):
                        for fn in (revab_setup_case, revab_rounding_case, revab_runners_case, revab_runners_fourway_case,
                                   revab_colors_case, revab_rule1_note_case, revab_rule4_case):
                            print(f"running {fn.__name__}", flush=True)
                            try:
                                cases.append(fn(xl, wb, tmpdir))
                            except Exception as e:
                                c = Case(fn.__name__)
                                c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                                cases.append(c)
                            finally:
                                try:
                                    run_macro(xl, "SetTestInputOverrides", "")
                                except Exception:
                                    pass
                    if rev_at_least("AC"):
                        for fn in (revac_joinery_case, revac_rule1_minimal_case, revac_colors_case):
                            print(f"running {fn.__name__}", flush=True)
                            try:
                                cases.append(fn(xl, wb, tmpdir))
                            except Exception as e:
                                c = Case(fn.__name__)
                                c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                                cases.append(c)
                            finally:
                                try:
                                    run_macro(xl, "SetTestInputOverrides", "")
                                except Exception:
                                    pass
                    if rev_at_least("AD"):
                        for fn in (revad_settings_case, revad_nest_case, revad_load_case, revad_skid4x4_case,
                                   revad_orientation_snap_case, revad_panel_choice_case):
                            print(f"running {fn.__name__}", flush=True)
                            try:
                                _ad_stock16(wb, True)
                                cases.append(fn(xl, wb, tmpdir))
                            except Exception as e:
                                c = Case(fn.__name__)
                                c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                                cases.append(c)
                            finally:
                                try:
                                    _ad_stock16(wb, False)
                                    run_macro(xl, "SetTestInputOverrides", "")
                                except Exception:
                                    pass
                    cases.append(p8_blank_saved_case(xl, wb_path, tmpdir))
        finally:
            try:
                wb.Close(False)
            except Exception:
                pass
    path = write_report(cases, wb_path, started, partial=only is not None, head=head)
    sys.stdout.reconfigure(encoding="utf-8")
    for c in cases:
        print(f"{'PASS' if c.ok else 'FAIL'}  {c.name}")
        for l, ok, d in c.checks:
            if not ok:
                print(f"        - {l}: {d}")
    print(f"\n{sum(c.ok for c in cases)}/{len(cases)} PASS  ->  {path.relative_to(ROOT)}")
    return 0 if all(c.ok for c in cases) else 1


if __name__ == "__main__":
    sys.exit(main())
