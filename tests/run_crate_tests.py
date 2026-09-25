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
from xl_safe import excel_app, run_macro  # noqa: E402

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
    with open(HERE / "cases.csv", newline="", encoding="utf-8-sig") as fh:
        return [r for r in csv.DictReader(fh) if (r.get("case") or "").strip()]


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
    expect = {e.strip() for e in (row.get("expect") or "").split(";") if e.strip()}
    set_inputs(xl, ws, vals)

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
    m = re.search(r"reoriented to ([\d.]+)x([\d.]+)x([\d.]+)", t10)
    if "laydown" in expect:
        c.check("Lay-down reorients the part", bool(m), t10[:120])
        if m:
            L, W, H = (float(x) for x in m.groups())
    else:
        c.check("Orientation unchanged (no lay-down)", not m, "")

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
        if "laydown" not in expect:
            c.check("Clear opening matches the entered orientation", None not in got and all(abs(a - b) <= TOL for a, b in zip(got, need)),
                    f"clear {g(got)}")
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

    board_checks(c, wb, ws)
    panel_checks(c, wb, ws)
    err = error_cells(wb, 10)
    c.check("No #REF / #NAME / #VALUE (or other error) cells", not err, ", ".join(err))
    return c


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
    lay = str(wb.Worksheets("Layout").Range("B3").Value or "")
    c.check("Import resets the layout (no stale crate)", lay.startswith("No layout"), lay[:100])
    csv_path = tmpdir / "Exports" / "sw_placement.csv"
    c.check("Import empties sw_placement.csv", csv_path.exists() and not read_placement(csv_path), "")
    board_checks(c, wb, ws)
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
    ws.Range(f"B{r}:E{r}").ClearContents()
    return c


def print_setup_case(xl, wb, tmpdir: Path) -> Case:
    c = Case("Print traveler page setup")
    run_macro(xl, "SetupTravelerPrint")
    for name, rows, orient in (("Cut List", "$1:$5", 2), ("Purchase Summary", "$1:$2", 1), (DES, "", 2)):
        ps = wb.Worksheets(name).PageSetup
        ok = ps.FitToPagesWide == 1 and ps.Orientation == orient and (ps.PrintTitleRows or "") == rows and bool(ps.PrintArea)
        c.check(f"{name}: fit to 1 page wide, repeating header rows", ok,
                f"area {ps.PrintArea}, titles {ps.PrintTitleRows or '-'}, wide {ps.FitToPagesWide}, orient {ps.Orientation}")
    btn = [s.Name for s in wb.Worksheets(DES).Shapes if s.Name == "btnPrintTraveler"]
    c.check("Print traveler button present", bool(btn), "")
    return c


def write_report(cases: list[Case], wb_path: Path, started: datetime) -> Path:
    out_dir = HERE / "results"
    out_dir.mkdir(exist_ok=True)
    npass = sum(1 for c in cases if c.ok)
    lines = [f"# Crate Designer test run {started:%Y-%m-%d %H:%M}", "",
             f"Workbook: `{wb_path.name}` (temporary copy, not saved)", "",
             f"**{npass} of {len(cases)} cases PASS**", "",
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
    wb_path = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else DEFAULT_WB
    started = datetime.now()
    tmpdir = Path(tempfile.mkdtemp(prefix="crate_tests_"))
    tmp = tmpdir / wb_path.name
    shutil.copy2(wb_path, tmp)
    cases: list[Case] = []
    with excel_app() as xl:
        wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
        try:
            xl.CalculateFull()
            cases.append(dropdown_case(wb))
            for row in load_cases():
                try:
                    cases.append(generate_case(xl, wb, tmpdir / "Exports" / "sw_placement.csv", row))
                except Exception as e:  # keep going; record the crash as a FAIL
                    c = Case(row["case"])
                    c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                    cases.append(c)
            for fn in (manual_overlength_case, print_setup_case, job_roundtrip_case, import_clear_case):
                try:
                    cases.append(fn(xl, wb, tmpdir))
                except Exception as e:
                    c = Case(fn.__name__)
                    c.check("Case ran", False, f"{type(e).__name__}: {e}"[:200])
                    cases.append(c)
        finally:
            wb.Close(False)
    shutil.rmtree(tmpdir, ignore_errors=True)
    path = write_report(cases, wb_path, started)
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
