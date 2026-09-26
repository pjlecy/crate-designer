"""Build Lumber_Efficiency_Designer_Calculator_RevW.xlsm from an existing workbook.

Copies the source (default: Rev V) to a NEW filename, then edits only that copy
through tests/xl_safe.py: backup first, save only on success, never write the
registry or AccessVBOM. RevR / RevS / RevT / RevU / RevV filenames are refused as edit targets.

Usage: python tests/build/revw_build.py [source.xlsm] [dest.xlsm]
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import ROOT, edit_workbook, run_macro, set_module_code  # noqa: E402

DES = "Designer Calculator"
OLD_REVS = ROOT / "_archive" / "old_revs"
DEFAULT_SRC = OLD_REVS / "Lumber_Efficiency_Designer_Calculator_RevV.xlsm"
if not DEFAULT_SRC.exists():
    DEFAULT_SRC = ROOT / "Lumber_Efficiency_Designer_Calculator_RevV.xlsm"


def main() -> None:
    src = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else DEFAULT_SRC
    dst = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else src.with_name(
        "Lumber_Efficiency_Designer_Calculator_RevW.xlsm")
    if not src.exists():
        raise SystemExit(f"Not found: {src}")
    if src == dst:
        raise SystemExit("Refusing to overwrite the source. Pass a new RevW filename.")
    shutil.copy2(src, dst)
    print(f"copied: {src.name} -> {dst.name}")
    with edit_workbook(dst, need_vbom=True, tag="revw") as (xl, wb):
        for m in sorted((ROOT / "vba").iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
        run_macro(xl, "ApplyRevWWorkbookFixes")
        wb.Names("AppRev").RefersTo = '="Rev W"'
        ws = wb.Worksheets(DES)
        ws.Range("J8").Value = "1 Size  >  2 Options  >  3 Generate  >  4 Export to SolidWorks  >  5 Cut List / Purchase"
        wb.Worksheets("Cut List").Range("J1").Value = "Panel Cut List — Rev W (sheets)"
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
        t10 = str(ws.Range("T10").Value or "")
        def _n(v):
            try:
                return float(v)
            except (TypeError, ValueError):
                return 0.0

        pcs = int(_n(ws.Range("C6").Value) + _n(ws.Range("P6").Value))
        print("P10:", ws.Range("P10").Value, "| pieces:", pcs)
        print("T10:", t10[:200])
        assert pcs == 44, (ws.Range("C6").Value, ws.Range("P6").Value)
        assert t10.startswith("Geometry OK"), t10[:200]
        ws.Activate()
        if wb.Windows.Count:
            wb.Windows(1).Visible = True
        xl.ActiveWindow.ScrollRow = 1
        xl.ActiveWindow.ScrollColumn = 1
        ws.Range("A1").Select()
        ws.Unprotect(Password="")
        ws.Range("P8").Value = ""
    print(f"Rev W written: {dst}")


if __name__ == "__main__":
    main()
