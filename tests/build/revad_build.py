"""Build Lumber_Efficiency_Designer_Calculator_RevAD.xlsm from a Rev AC copy (Rev AD: efficiency - cost-optimal
cut-from-stock nest, strong-axis sheet nest with offcut reuse, load sizing, deck snapping, efficiency summary).

Builds only in %TEMP%\\revad\\build\\, then copies the closed workbook to the repo root.
The source is a temp COPY of Rev AC (Rev AC itself is never opened for writing).
Never writes into the repo Exports\\ folder (Generate writes the build folder's Exports).

Usage: python tests/build/revad_build.py [source.xlsm] [dest.xlsm]
"""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import ROOT, edit_workbook, run_macro, set_module_code  # noqa: E402

DES = "Designer Calculator"
TMP = Path(os.environ.get("TEMP", "/tmp")) / "revad"
DEFAULT_SRC = TMP / "RevAC_src.xlsm"
BUILD_DIR = TMP / "build"


def _n(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def summary(ws) -> list:
    rows = []
    for r in range(129, 138):
        rows.append((str(ws.Range("AD%d" % r).Value or ""), ws.Range("AF%d" % r).Value, ws.Range("AG%d" % r).Value,
                     ws.Range("AH%d" % r).Value, str(ws.Range("AI%d" % r).Value or "")[:90]))
    return rows


def consistency(wb, ws) -> tuple:
    """Cut List BOARD rows = Designer E6 = Purchase Summary boards to buy."""
    cut = wb.Worksheets("Cut List")
    boards = 0
    r = 6
    while r < 2000:
        v = cut.Cells(r, 1).Value
        if v is None or str(v) == "":
            break
        if str(v) == "BOARD":
            boards += 1
        r += 1
    ps = wb.Worksheets("Purchase Summary")
    buy = sum(_n(ps.Cells(rr, 4).Value) for rr in range(40, 140))
    return boards, int(_n(ws.Range("E6").Value)), int(buy)


def main() -> None:
    force = "--force" in sys.argv
    args = [a for a in sys.argv[1:] if a != "--force"]
    src = Path(args[0]).resolve() if len(args) > 0 else DEFAULT_SRC
    dst = Path(args[1]).resolve() if len(args) > 1 else ROOT / "Lumber_Efficiency_Designer_Calculator_RevAD.xlsm"
    if dst.exists() and not force:
        raise SystemExit(f"Refusing to overwrite {dst} (pass --force to replace)")
    if not src.exists():
        TMP.mkdir(parents=True, exist_ok=True)
        shutil.copy2(ROOT / "Lumber_Efficiency_Designer_Calculator_RevAC.xlsm", DEFAULT_SRC)
        src = DEFAULT_SRC
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    build_path = BUILD_DIR / "RevAD_work.xlsm"
    if build_path.exists():
        build_path.unlink()
    shutil.copy2(src, build_path)
    print(f"copied: {src.name} -> {build_path}")
    with edit_workbook(build_path, need_vbom=True, tag="revad") as (xl, wb):
        ws = wb.Worksheets(DES)
        used = [f"{c}{r}" for r in range(114, 141) for c in ("AD", "AE", "AF", "AG", "AH", "AI")
                if ws.Range(f"{c}{r}").Formula not in (None, "")]
        print("AD114:AI140 before setup (should be empty):", used)
        for m in sorted((ROOT / "vba").iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
        wb.Names("AppRev").RefersTo = '="Rev AD"'
        run_macro(xl, "ApplyRevACSetup")
        errs = run_macro(xl, "RevACLastErrors")
        assert not errs, errs
        run_macro(xl, "ApplyRevADSetup")
        errs = run_macro(xl, "RevADLastErrors")
        print("AD setup errors:", repr(errs))
        assert not errs, errs
        run_macro(xl, "ApplyOptionDropdowns")
        ws.Range("K2").Value = 56.125
        ws.Range("M2").Value = 31.125
        ws.Range("K3").Value = 33
        ws.Range("M3").Value = 0
        ws.Range("N4").Value = "OSB 7/16"
        ws.Range("N5").Value = "OSB 7/16"
        ws.Range("AE7").Value = ""
        for addr in ("AF64", "AF66", "AF68", "AF70", "AF74", "AF78", "AF80", "AF82"):
            ws.Range(addr).Value = ""
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        t10 = str(ws.Range("T10").Value or "")
        pcs = int(_n(ws.Range("C6").Value) + _n(ws.Range("P6").Value))
        od = str(ws.Range("P10").Value or "")
        sp = wb.Worksheets("Stock Plan")
        print("REF: P10:", od, "| pieces:", pcs, "| boards E6:", ws.Range("E6").Value, "| waste I6:", ws.Range("I6").Value,
              "| C7:", _n(ws.Range("C7").Value), "| plan OK:", sp.Range("B5").Value)
        for row in summary(ws):
            print("   ", row)
        print("  T10:", t10[:300])
        assert t10.startswith("Geometry OK"), t10[:300]
        assert od.startswith("60 x 35 x 40.9375"), od
        if sp.Range("B5").Value is not True:
            b3, b4 = str(sp.Range("B3").Value or ""), str(sp.Range("B4").Value or "")
            k = next((i for i in range(min(len(b3), len(b4))) if b3[i] != b4[i]), min(len(b3), len(b4)))
            print("  plan stale: len B3", len(b3), "len B4", len(b4), "first diff at", k)
            print("    B3:", b3[max(0, k - 60):k + 80])
            print("    B4:", b4[max(0, k - 60):k + 80])
            print("    A8:I10:", sp.Range("A8:I10").Value)
            run_macro(xl, "RefreshStockPlan")
            xl.CalculateFull()
            print("    after RefreshStockPlan: B5", sp.Range("B5").Value, "B3 len", len(str(sp.Range("B3").Value or "")),
                  "A8:I9", sp.Range("A8:I9").Value)
        assert sp.Range("B5").Value is True, sp.Range("B5").Value
        cons = consistency(wb, ws)
        print("  Cut List boards / E6 / Purchase:", cons)
        assert cons[0] == cons[1] == cons[2], cons
        ws.Range("AE7").Value = 800
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        print("REF 800 lb: P10:", ws.Range("P10").Value, "| pieces:", int(_n(ws.Range("C6").Value) + _n(ws.Range("P6").Value)),
              "| boards:", ws.Range("E6").Value, "| C7:", ws.Range("C7").Value)
        for row in summary(ws):
            print("   ", row)
        cons = consistency(wb, ws)
        assert cons[0] == cons[1] == cons[2], cons
        ws.Range("AE7").Value = ""
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        ws.Activate()
        if wb.Windows.Count:
            wb.Windows(1).Visible = True
        xl.ActiveWindow.ScrollRow = 1
        xl.ActiveWindow.ScrollColumn = 1
        ws.Range("A1").Select()
        ws.Unprotect(Password="")
        ws.Range("P8").Value = ""
    if dst.exists() and force:
        dst.unlink()
    shutil.copyfile(build_path, dst)
    print(f"Rev AD written: {dst}")


if __name__ == "__main__":
    main()
