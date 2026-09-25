"""Pack 3 follow-up after the first test run: splice split, Cut List over-length mask,
print setup without PrintCommunication batching, Rev S sheet titles.
Usage: python pack3b_build.py <RevS.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import edit_workbook, run_macro, set_module_code  # noqa: E402

VBA = HERE / "vba"
DES = "Designer Calculator"
MODULES = [("SWExport", "SWExport.bas"), ("UIHelpers", "UIHelpers.bas"), ("SWBomImport", "SWBomImport.bas"),
           ("JobTools", "JobTools.bas")]
OLD_MASK = 'mask,(L="OK")*(TRIM(C)<>"")*(ISNUMBER(D))*(D>0)*(ISNUMBER(E))*(E>0)*(ROUND(E,0)=E),'
FITS = ("(MAXIFS('Stock Lumber'!$B$5:$B$103,'Stock Lumber'!$A$5:$A$103,TRIM(C),"
        "'Stock Lumber'!$C$5:$C$103,\"Yes\")>=IF(ISNUMBER(D),D,0))")
NEW_MASK = OLD_MASK[:-1] + "*" + FITS + ","
TOO_LONG_CF = ("=AND(ISNUMBER($D13),TRIM($C13)<>\"\",$D13>MAXIFS('Stock Lumber'!$B$5:$B$103,"
               "'Stock Lumber'!$A$5:$A$103,TRIM($C13),'Stock Lumber'!$C$5:$C$103,\"Yes\"))")


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pre-pack3b") as (xl, wb):
        for name, fn in MODULES:
            set_module_code(wb, name, (VBA / fn).read_text(encoding="utf-8"))
        ws = wb.Worksheets(DES)
        ws.Unprotect("")
        cl = wb.Worksheets("Cut List")
        ps = wb.Worksheets("Purchase Summary")

        f = cl.Range("A6").Formula2
        if OLD_MASK in f:
            cl.Range("A6").Formula2 = f.replace(OLD_MASK, NEW_MASK)
        assert "MAXIFS" in cl.Range("A6").Formula2, "Cut List mask not updated"

        rng = ws.Range("D13:D42")
        for i in range(rng.FormatConditions.Count, 0, -1):
            fc = rng.FormatConditions(i)
            try:
                if "MAXIFS" in fc.Formula1:
                    fc.Delete()
            except Exception:
                pass
        c = rng.FormatConditions.Add(2, 1, TOO_LONG_CF)
        c.Interior.Color = 0xE2E2FE  # RGB(254,226,226)
        c.Font.Color = 0x1B1B99
        c.Font.Bold = True
        c.StopIfTrue = False

        cl.Range("A1").Value = "Cut List — Rev S (lumber sticks | panels in columns J+)"
        cl.Range("J1").Value = "Panel Cut List — Rev S (sheets)"
        ps.Range("A1").Value = "Purchase Summary — Rev S (lumber + sheets)"

        run_macro(xl, "GenerateCrate", True)
        run_macro(xl, "SetupTravelerPrint")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()

        assert str(ws.Range("P7").Value).startswith("Nest OK"), ws.Range("P7").Value
        assert cl.PageSetup.FitToPagesWide == 1 and cl.PageSetup.Orientation == 2, (cl.PageSetup.FitToPagesWide, cl.PageSetup.Orientation)
        assert cl.PageSetup.PrintTitleRows == "$1:$5", cl.PageSetup.PrintTitleRows
        assert ps.PageSetup.FitToPagesWide == 1, ps.PageSetup.FitToPagesWide
        print("Cut List header:", cl.PageSetup.LeftHeader, "|", cl.PageSetup.RightFooter)
        print("T10:", ws.Range("T10").Value)


if __name__ == "__main__":
    main()
