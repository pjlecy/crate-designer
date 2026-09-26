"""Build Lumber_Efficiency_Designer_Calculator_RevY.xlsm from a Rev X copy.

Copies the source (default: %TEMP%\\revy\\RevX_src.xlsm) to a NEW filename, then edits only
that copy through tests/xl_safe.py. Never overwrites root RevX or older rev workbooks.

Usage: python tests/build/revy_build.py [source.xlsm] [dest.xlsm]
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
DEFAULT_SRC = Path(os.environ.get("TEMP", "/tmp")) / "revy" / "RevX_src.xlsm"


def main() -> None:
    src = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else DEFAULT_SRC
    dst = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else ROOT / "Lumber_Efficiency_Designer_Calculator_RevY.xlsm"
    if not src.exists():
        raise SystemExit(f"Not found: {src}")
    if src == dst:
        raise SystemExit("Refusing to overwrite the source. Pass a new RevY filename.")
    shutil.copy2(src, dst)
    print(f"copied: {src.name} -> {dst.name}")
    with edit_workbook(dst, need_vbom=True, tag="revy") as (xl, wb):
        for m in sorted((ROOT / "vba").iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
        run_macro(xl, "ApplyRevWWorkbookFixes")
        run_macro(xl, "ApplyRevXTextFit")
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
        wb.Names("AppRev").RefersTo = '="Rev Y"'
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
        print("P10:", od, "| pieces:", pcs)
        print("T10:", t10[:200])
        assert pcs == 44, (ws.Range("C6").Value, ws.Range("P6").Value)
        assert t10.startswith("Geometry OK"), t10[:200]
        assert "60" in od and "35" in od and "40.9375" in od, od
        ws.Activate()
        if wb.Windows.Count:
            wb.Windows(1).Visible = True
        xl.ActiveWindow.ScrollRow = 1
        xl.ActiveWindow.ScrollColumn = 1
        ws.Range("A1").Select()
        ws.Unprotect(Password="")
        ws.Range("P8").Value = ""
    print(f"Rev Y written: {dst}")


if __name__ == "__main__":
    main()
