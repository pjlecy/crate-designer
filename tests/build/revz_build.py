"""Build Lumber_Efficiency_Designer_Calculator_RevZ.xlsm from a Rev Y copy.

Builds only in %TEMP%\\revz\\build\\, then copies the closed workbook to the repo root.
Never writes into the repo Exports\\ folder.

Usage: python tests/build/revz_build.py [source.xlsm] [dest.xlsm]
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
DEFAULT_SRC = Path(os.environ.get("TEMP", "/tmp")) / "revz" / "RevY_src.xlsm"
BUILD_DIR = Path(os.environ.get("TEMP", "/tmp")) / "revz" / "build"
# Reference with PanelSpanMax=24 adds 23 pieces vs Rev Y (44 -> 67): 13 more frame / cleat lines (each side wall
# +2 verticals +1 rail, each end wall +1 vertical +1 rail, lid +1 long +2 cross cleats). Verticals run full height
# but mid rails are cut between verticals and lid cross cleats between long cleats, so the lines become 23 pieces:
# side walls 4 -> 9 each (+10), end walls 4 -> 7 each (+6), lid 4 -> 11 (+7).
REF_PIECES_DEFAULT_RULES = 67
REF_PRICE_DEFAULT_RULES = 326.40


def main() -> None:
    src = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else DEFAULT_SRC
    dst = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else ROOT / "Lumber_Efficiency_Designer_Calculator_RevZ.xlsm"
    if not src.exists():
        raise SystemExit(f"Not found: {src}")
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    build_path = BUILD_DIR / "Lumber_Efficiency_Designer_Calculator_RevZ.xlsm"
    if build_path.exists():
        build_path.unlink()
    shutil.copy2(src, build_path)
    print(f"copied: {src.name} -> {build_path}")
    with edit_workbook(build_path, need_vbom=True, tag="revz") as (xl, wb):
        for m in sorted((ROOT / "vba").iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
        run_macro(xl, "ApplyRevWWorkbookFixes")
        run_macro(xl, "ApplyRevXTextFit")
        run_macro(xl, "ApplyRevZDesignRules")
        wb.Names("AppRev").RefersTo = '="Rev Z"'
        ws = wb.Worksheets(DES)
        ws.Range("K2").Value = 56.125
        ws.Range("M2").Value = 31.125
        ws.Range("K3").Value = 33
        ws.Range("M3").Value = 0
        ws.Range("N4").Value = "OSB 7/16"
        ws.Range("N5").Value = "OSB 7/16"
        for addr in ("AF64", "AF66", "AF68", "AF70", "AF74", "AF78", "AF80"):
            ws.Range(addr).Value = ""
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        run_macro(xl, "UpdateStatusLine")
        run_macro(xl, "RefreshT10Display")
        t10 = str(ws.Range("T10").Value or "")

        def _n(v):
            try:
                return float(v)
            except (TypeError, ValueError):
                return 0.0

        pcs = int(_n(ws.Range("C6").Value) + _n(ws.Range("P6").Value))
        od = str(ws.Range("P10").Value or "")
        price = _n(ws.Range("C7").Value)
        print("P10:", od, "| pieces:", pcs, "| C7:", price)
        print("T10:", t10[:200])
        assert pcs == REF_PIECES_DEFAULT_RULES, (ws.Range("C6").Value, ws.Range("P6").Value)
        assert abs(price - REF_PRICE_DEFAULT_RULES) < 0.05, price
        assert t10.startswith("Geometry OK"), t10[:200]
        assert "60" in od and "35" in od and "40.9375" in od, od
        run_macro(xl, "SetTestInputOverrides", "PanelSpanMax=")
        run_macro(xl, "GenerateCrate", True)
        xl.CalculateFull()
        pcs_off = int(_n(ws.Range("C6").Value) + _n(ws.Range("P6").Value))
        assert pcs_off == 44, f"rule off pieces {pcs_off}"
        run_macro(xl, "SetTestInputOverrides", "")
        ws.Range("AH84").Value = 24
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
    print(f"Rev Z written: {dst}")


if __name__ == "__main__":
    main()
