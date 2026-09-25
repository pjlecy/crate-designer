"""Crate Designer regression harness.

Opens a temporary COPY of the Rev S workbook (the original is never saved), runs
Generate silently for every row of tests/cases.csv, measures the result from the
sheets and from the copy's Exports/sw_placement.csv, and writes
tests/results/<timestamp>.md with a PASS/FAIL table.

Usage: python tests/run_crate_tests.py [workbook.xlsm]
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
                          placement_geometry, purchase_boards, read_placement, total)
from pack4_checks import hardware_checks, lam_checks, lumber_lines, sheathing_checks, splice_checks  # noqa: E402
from xl_safe import excel_app, export_modules, run_macro  # noqa: E402

sys.path.insert(0, str(HERE / "build"))
import rev_scan  # noqa: E402
import sync_vba  # noqa: E402

DEFAULT_WB = ROOT / "Lumber_Efficiency_Designer_Calculator_RevS.xlsm"
FIXTURES = HERE / "fixtures"
INPUTS = ["K2", "M2", "K3", "M3", "K4", "M4", "K5", "M5", "K6", "K7", "N4", "N5", "D3", "K10", "M10", "K11", "M11"]
BASE = {"K2": 48, "M2": 40, "K3": 36, "M3": 0, "K4": "4x4", "M4": 3, "K5": "2x6", "M5": None, "K6": "(none)",
        "M6": None, "K7": "(none)", "N4": "Plywood 3/4", "N5": "Plywood 1/2", "D3": 0.125, "K10": None, "M10": "No",
        "K11": None, "M11": 0}
LUMBER_DV = ("K4", "K5", "K6")
SHEET_DV = ("K7", "N4", "N5")
TOL = 0.01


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


def load_cases() -> list[dict]:
    """Rows of cases.csv; rows whose case starts with '#' are comments (hand calculations)."""
    with open(HERE / "cases.csv", newline="", encoding="utf-8-sig") as fh:
        return [r for r in csv.DictReader(fh) if (r.get("case") or "").strip() and not r["case"].lstrip().startswith("#")]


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
    ov = parse_overrides(ov_spec)
    set_inputs(xl, ws, vals)
    run_macro(xl, "SetTestInputOverrides", ov_spec)
    try:
        return _generate_case(xl, wb, ws, csv_path, row, c, vals, expect, {**ov, "_gap": gap})
    finally:
        run_macro(xl, "SetTestInputOverrides", "")


def _generate_case(xl, wb, ws, csv_path: Path, row: dict, c: Case, vals: dict, expect: set, ov: dict) -> Case:

    if "input_error" in expect:
        before = designer_bom(ws)
        run_macro(xl, "GenerateCrate", True)
        xl.Calculate()
        t10 = str(ws.Range("T10").Value or "")
        c.check("Invalid input rejected with a message", t10.startswith("INPUT ERROR"), t10)
        c.check("BOM left untouched", designer_bom(ws) == before, f"{len(before)} line(s)")
        return c

    run_macro(xl, "GenerateCrate", True)
    xl.Calculate()
    t10 = str(ws.Range("T10").Value or "")
    c.check("Generate ran without input error", not t10.startswith("INPUT ERROR") and bool(designer_bom(ws)), t10[:160])

    L, W, H, gap = vals["K2"], vals["M2"], vals["K3"], vals["M3"] or 0
    top_gap = vals["K11"] if vals["K11"] is not None else gap
    cushion = vals["M11"] or 0
    entered = (L, W, H)
    L, W, H = expected_orientation(L, W, H, str(vals.get("M10") or "").lower() == "yes")

    rows = read_placement(csv_path) if csv_path.exists() else []
    geo = placement_geometry(rows)
    c.check("sw_placement.csv rows all nonzero size", rows and not geo["zero_size_rows"] and all(r["Length"] > 0 for r in rows),
            f"{len(rows)} member(s), zero-size {geo.get('zero_size_rows')}")

    if "pallet" in expect:
        c.check("Pallet: no walls in the layout", geo.get("clear_L") is None, "")
    else:
        need = (L + 2 * gap, W + 2 * gap, H + top_gap + cushion)
        got = (geo.get("clear_L"), geo.get("clear_W"), geo.get("clear_H"))
        c.check("Clear opening >= product + 2 x gap (height + top gap + cushion)",
                None not in got and all(a >= b - TOL for a, b in zip(got, need)),
                f"clear {g(got)} vs need {g(need)}")
        exact = None not in got and all(abs(a - b) <= TOL for a, b in zip(got, need))
        if "laydown" in expect:
            c.check("Lay-down reorients the part (expected size computed by the test)", exact and (L, W, H) != entered,
                    f"entered {g(entered)} -> expect {g((L, W, H))}; clear {g(got)} vs {g(need)}")
        else:
            c.check("Orientation unchanged (clear box = entered L x W x H + gaps)", exact and (L, W, H) == entered,
                    f"clear {g(got)} vs {g(need)}")
        sheet = tuple(num(ws.Range(a).Value) for a in ("Q11", "R11", "S11"))
        c.check("Designer clear box = measured layout", None not in got and all(abs((a or 0) - (b or 0)) <= TOL for a, b in zip(sheet, got)),
                f"Designer {g(sheet)}")
        c.check("Nothing intrudes into the clear box", not geo.get("intrusions"), ", ".join(geo.get("intrusions") or [])[:120])

    if vals["K5"] not in (None, "(none)"):
        c.check("Every deck board crosses >= 2 headers/stringers", (geo.get("deck_min_supports") or 0) >= 2,
                f"min supports {geo.get('deck_min_supports')}")

    has_splice = "needs a splice" in t10
    c.check("Splice warning" if "splice" in expect else "No false splice warning",
            has_splice == ("splice" in expect), re.search(r"[^|]*needs a splice", t10).group(0).strip() if has_splice else "")

    if "pallet" not in expect:
        sheathing_checks(c, rows, ws, ov, parse_pairs(row.get("exp_walls")))
    hardware_checks(c, ws, parse_pairs(row.get("exp_hw")))
    exp_n = num(row.get("exp_splices"))
    if exp_n is not None:
        splice_checks(c, rows, ws, geo, {**ov, "_gap": gap}, exp_n, parse_pairs(row.get("exp_joints")))
    if exp_n is not None or "longer_stock" in expect:
        want = "longer_stock" in expect
        lines = [r[0] for r in lumber_lines(ws) if "[needs longer stock]" in str(r[0])]
        c.check("'Needs longer stock' flagged" if want else "No 'needs longer stock' line",
                (bool(lines) and "needs longer stock" in t10) if want else not lines,
                f"{len(lines)} line(s): {', '.join(lines)[:120]}" if lines else "")
    if "laminated" in expect:
        c.check("Laminated skid chosen (no skid splice)", "laminated skid" in t10.lower(), re.search(r"[^|]*laminated skid[^|]*", t10, re.I).group(0)[:140] if "laminated skid" in t10.lower() else t10[:120])
        lam_checks(c, rows, ov, (row.get("exp_lam") or "").strip())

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
    el = parse_eq(row.get("exp_lines"))
    for prefix, spec in el.items():
        cut, qty = (float(x) for x in spec.split("x"))
        hit = [(num(r[2]), num(r[3])) for r in ws.Range("B13:E42").Value if str(r[0] or "").startswith(prefix)]
        c.check(f"'{prefix}' line = hand calc", hit and abs(hit[0][0] - cut) <= TOL and hit[0][1] == qty,
                f"got {hit[0][0]:g} x {hit[0][1]:g}" if hit else "no line")
    ee = num(row.get("exp_exceeds"))
    if ee is not None:
        h3 = num(wb.Worksheets("Cut List").Range("H3").Value)
        c.check("Cut List EXCEEDS count = hand calc", h3 == ee, f"H3 {h3}, want {ee:g}")


def parse_eq(spec) -> dict:
    out = {}
    for part in (spec or "").split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            out[k.strip()] = v.strip()
    return out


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
    for addr in LUMBER_DV + SHEET_DV:
        items = [s.strip() for s in str(ws.Range(addr).Validation.Formula1).split(",")]
        pool = lumber if addr in LUMBER_DV else sheets
        missing = [s for s in items if s.lower() != "(none)" and s.lower() not in pool]
        c.check(f"{addr} dropdown items all have active stock", not missing,
                ("missing: " + ", ".join(missing)) if missing else ", ".join(items))
        want = {"K4": ("4x4", "4x6"), "K5": ("2x6", "1x6", "(none)"), "K6": ("1x4", "(none)"),
                "K7": ("OSB 23/32", "OSB 7/16", "Plywood 3/4", "Plywood 1/2", "(none)"),
                "N4": ("Plywood 1/4", "Plywood 3/8", "Plywood 1/2", "Plywood 5/8", "Plywood 3/4", "OSB 7/16", "OSB 1/2", "(none)"),
                "N5": ("Plywood 1/4", "Plywood 3/8", "Plywood 1/2", "Plywood 5/8", "Plywood 3/4", "OSB 7/16", "OSB 1/2", "(none)")}[addr]
        lost = [w for w in want if w.lower() not in {s.lower() for s in items}]
        c.check(f"{addr} offers the choices the cases use", not lost, ("missing: " + ", ".join(lost)) if lost else ", ".join(want))
    return c


def job_roundtrip_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Job save / load round trip")
    ws = wb.Worksheets(DES)
    job = {"AE2": "T-1001", "AE3": "Test Co & Sons", "AE4": 'Pump "A" skid', "AE6": "harness", "AE7": 1250}
    vals = dict(BASE, K2=72, M2=30, K3=24, M3=1.5, K10=24)
    set_inputs(xl, ws, {**vals, **job})
    ws.Unprotect("")
    ws.Range("AE5").Value = "2026-09-25"
    path = tmpdir / "job_test.json"
    run_macro(xl, "SaveJobToFile", str(path))
    c.check("Job file written", path.exists(), path.name)
    text = path.read_text(encoding="utf-8-sig") if path.exists() else ""
    c.check("Job file is crate-designer JSON", '"crate-designer-job"' in text, f"{len(text)} bytes")
    set_inputs(xl, ws, {**BASE, **{k: None for k in job}})
    ws.Range("AE5").Value = ""
    n = run_macro(xl, "LoadJobFromFile", str(path))
    ws.Unprotect("")
    got = {a: ws.Range(a).Value for a in list(job) + list(vals)}
    want = {**{k: v for k, v in vals.items()}, **job}
    diff = [f"{a}: {got[a]!r} != {want[a]!r}" for a in want
            if not (got[a] == want[a] or (num(got[a]) is not None and num(want[a]) is not None and abs(num(got[a]) - num(want[a])) < 1e-9)
                    or (want[a] in (None, "") and got[a] in (None, "")))]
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
    run_macro(xl, "ClearDesignerBOMSilent")
    c.check("BOM cleared before load", not designer_bom(ws), "")
    run_macro(xl, "LoadJobFromFile", str(path))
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
    c.check("AppRev name = \"Rev S\"", ref == '="Rev S"', ref)
    hits = rev_scan.scan(wb)
    stale = rev_scan.stale_hits(hits, "S")
    c.check("No other Rev letter in cells, formulas, shapes, headers or VBA", not stale, "; ".join(stale)[:220] or f"{len(hits)} Rev S hit(s)")
    xl.Calculate()
    ws = wb.Worksheets(DES)
    want = {(DES, "J8"): "Rev S: Generate, then Export to SolidWorks",
            ("Cut List", "J1"): "Panel Cut List \u2014 Rev S (sheets)"}
    for (sh, a), w in want.items():
        v = str(wb.Worksheets(sh).Range(a).Value or "")
        c.check(f"{sh}!{a} title", v == w, v)
    c.check("Designer title built from AppRev", "AppRev" in str(ws.Range("A1").Formula) and "Rev S" in str(ws.Range("A1").Value), str(ws.Range("A1").Value)[:80])
    a58 = str(ws.Range("A58").Value or "")
    c.check("A58 no longer points to a missing Instructions sheet", "Instructions sheet" not in a58 and "README" in a58, a58[:100])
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
    """Type kerf values with events and validation ON (as a user would). K13 = waste % of the 4x4 stringer line:
    3 x 51 + 2 x 43 on two 144 in boards; remnant = 288 - (239 + 3 x kerf) (3 kerfs: 5 pieces on 2 boards)."""
    c = Case("Kerf validation (D3) with events on, and K13")
    ws = wb.Worksheets(DES)
    set_inputs(xl, ws, BASE)
    run_macro(xl, "GenerateCrate", True)
    ws.Unprotect("")
    xl.EnableEvents = True
    k13_want = {0: 49 / 288, 0.125: 48.625 / 288, 0.5: 47.5 / 288}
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
    c.check("Designer page includes the job header (AE) and the nest map", bool(m) and len(m.group(1)) == 2 and m.group(1) >= "AH"
            and int(m.group(2)) >= 42, area)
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
    lines += ["", "## Details", ""]
    for c in cases:
        lines += [f"### {c.name} - {'PASS' if c.ok else 'FAIL'}", "", "| Check | Result | Detail |", "|---|---|---|"]
        for l, ok, d in c.checks:
            lines.append(f"| {l} | {'PASS' if ok else 'FAIL'} | {str(d).replace('|', '/')} |")
        lines.append("")
    path = out_dir / f"{started:%Y%m%d_%H%M%S}.md"
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def main() -> int:
    args = sys.argv[1:]
    only = None
    if "--only" in args:
        i = args.index("--only")
        only = re.compile(args[i + 1], re.I)
        del args[i:i + 2]
    wb_path = Path(args[0]).resolve() if args else DEFAULT_WB
    started = datetime.now()
    tmpdir = Path(tempfile.mkdtemp(prefix="crate_tests_"))
    tmp = tmpdir / wb_path.name
    shutil.copy2(wb_path, tmp)
    cases: list[Case] = []
    head = None
    with excel_app(need_vbom=True) as xl:
        wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
        try:
            xl.CalculateFull()
            head = headline(wb, wb_path)
            cases.append(shop_inputs_case(wb, "start"))
            cases.append(dropdown_case(wb))
            for row in load_cases():
                if only and not only.search(row["case"]):
                    continue
                try:
                    cases.append(generate_case(xl, wb, tmpdir / "Exports" / "sw_placement.csv", row))
                except Exception as e:  # keep going; record the crash as a FAIL
                    c = Case(row["case"])
                    c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                    cases.append(c)
            for fn in (manual_overlength_case, cutlist_mixed_case, kerf_validation_case, print_setup_case, stale_case,
                       job_roundtrip_case, job_edited_bom_case, import_clear_case, rev_case, vba_master_case):
                if only and not only.search(fn.__name__):
                    continue
                try:
                    cases.append(fn(xl, wb, tmpdir))
                except Exception as e:
                    c = Case(fn.__name__)
                    c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                    cases.append(c)
                finally:
                    xl.EnableEvents = True
            cases.append(shop_inputs_case(wb, "end of run"))
        finally:
            wb.Close(False)
    shutil.rmtree(tmpdir, ignore_errors=True)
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
