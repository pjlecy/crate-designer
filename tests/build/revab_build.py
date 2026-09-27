"""Build Lumber_Efficiency_Designer_Calculator_RevAB.xlsm from a Rev AA copy.

Builds only in %TEMP%\\revab\\build\\, then copies the closed workbook to the repo root.
The source is a temp COPY of Rev AA (Rev AA itself is never opened for writing).
Never writes into the repo Exports\\ folder (Generate writes the build folder's Exports).

Usage: python tests/build/revab_build.py [source.xlsm] [dest.xlsm]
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
TMP = Path(os.environ.get("TEMP", "/tmp")) / "revab"
DEFAULT_SRC = TMP / "RevAA_src.xlsm"
BUILD_DIR = TMP / "build"


def _n(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def main() -> None:
    src = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else DEFAULT_SRC
    dst = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else ROOT / "Lumber_Efficiency_Designer_Calculator_RevAB.xlsm"
    if not src.exists():
        TMP.mkdir(parents=True, exist_ok=True)
        shutil.copy2(ROOT / "Lumber_Efficiency_Designer_Calculator_RevAA.xlsm", DEFAULT_SRC)
        src = DEFAULT_SRC
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    build_path = BUILD_DIR / "Lumber_Efficiency_Designer_Calculator_RevAB.xlsm"
    if build_path.exists():
        build_path.unlink()
    shutil.copy2(src, build_path)
    print(f"copied: {src.name} -> {build_path}")
    with edit_workbook(build_path, need_vbom=True, tag="revab") as (xl, wb):
        for m in sorted((ROOT / "vba").iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
        wb.Names("AppRev").RefersTo = '="Rev AB"'
        run_macro(xl, "ApplyRevABSetup")
        errs = run_macro(xl, "RevABLastErrors")
        print("AB setup errors:", repr(errs))
        assert not errs, errs
        run_macro(xl, "ApplyOptionDropdowns")
        ws = wb.Worksheets(DES)
        ws.Range("K2").Value = 56.125
        ws.Range("M2").Value = 31.125
        ws.Range("K3").Value = 33
        ws.Range("M3").Value = 0
        ws.Range("N4").Value = "OSB 7/16"
        ws.Range("N5").Value = "OSB 7/16"
        for addr in ("AF64", "AF66", "AF68", "AF70", "AF74", "AF78", "AF80", "AF82"):
            ws.Range(addr).Value = ""
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        t10 = str(ws.Range("T10").Value or "")
        pcs = int(_n(ws.Range("C6").Value) + _n(ws.Range("P6").Value))
        od = str(ws.Range("P10").Value or "")
        print("REF runners off: P10:", od, "| pieces:", pcs, "| C7:", _n(ws.Range("C7").Value))
        print("  J9:", str(ws.Range("J9").Value or "")[:300])
        print("  RuleCuts:", ws.Range("AH98").Value, "|", ws.Range("AI98").Value)
        assert t10.startswith("Geometry OK"), t10[:300]
        assert od.startswith("60 x 35 x 40.9375"), od
        ws.Range("AF82").Value = "Yes"
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        od2 = str(ws.Range("P10").Value or "")
        pcs2 = int(_n(ws.Range("C6").Value) + _n(ws.Range("P6").Value))
        print("REF runners on: P10:", od2, "| pieces:", pcs2, "| C7:", _n(ws.Range("C7").Value))
        assert od2.startswith("60 x 35 x 41.6875"), od2
        assert pcs2 == pcs + 2, (pcs, pcs2)
        ws.Range("AF82").Value = ""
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
    if dst.exists():
        dst.unlink()
    shutil.copyfile(build_path, dst)
    print(f"Rev AB written: {dst}")


if __name__ == "__main__":
    main()
