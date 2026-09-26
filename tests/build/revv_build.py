"""Build Lumber_Efficiency_Designer_Calculator_RevV.xlsm from an existing workbook.

Copies the source (default: Rev U) to a NEW filename, then edits only that copy
through tests/xl_safe.py: backup first, save only on success, never write the
registry or AccessVBOM. RevR / RevS / RevT filenames are refused as edit targets.

Usage: python tests/build/revv_build.py [source.xlsm] [dest.xlsm]
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import ROOT, edit_workbook, run_macro, set_module_code  # noqa: E402

DES = "Designer Calculator"
DEFAULT_SRC = ROOT / "Lumber_Efficiency_Designer_Calculator_RevU.xlsm"


def main() -> None:
    src = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else DEFAULT_SRC
    dst = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else src.with_name(
        "Lumber_Efficiency_Designer_Calculator_RevV.xlsm")
    if not src.exists():
        raise SystemExit(f"Not found: {src}")
    if src == dst:
        raise SystemExit("Refusing to overwrite the source. Pass a new RevV filename.")
    shutil.copy2(src, dst)
    print(f"copied: {src.name} -> {dst.name}")
    with edit_workbook(dst, need_vbom=True, tag="revv") as (xl, wb):
        for m in sorted((ROOT / "vba").iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
        run_macro(xl, "ApplyRevVWorkbookFixes")
        wb.Names("AppRev").RefersTo = '="Rev V"'
        ws = wb.Worksheets(DES)
        ws.Range("J8").Value = "Rev V: Generate, then Export to SolidWorks"
        wb.Worksheets("Cut List").Range("J1").Value = "Panel Cut List — Rev V (sheets)"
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
        pcs = (ws.Range("C6").Value or 0) + (ws.Range("P6").Value or 0)
        print("P10:", ws.Range("P10").Value, "| pieces:", pcs)
        print("T10:", t10[:200])
        assert pcs == 44, (ws.Range("C6").Value, ws.Range("P6").Value)
        assert t10.startswith("Geometry OK"), t10[:200]
    print(f"Rev V written: {dst}")


if __name__ == "__main__":
    main()
