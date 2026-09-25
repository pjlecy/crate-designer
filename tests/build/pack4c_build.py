"""Pack 4 C (workbook side): one revision name AppRev used by every title, J8 / A58 texts, old AE9/AE10
dropdowns removed, traveler print areas incl. Layout. VBA for C3-C5 is imported with the modules.
Usage: python pack4c_build.py <RevS.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import edit_workbook, run_macro, set_module_code  # noqa: E402
from pack4_build import MODULES, VBA  # noqa: E402
from rev_scan import scan, stale_hits  # noqa: E402

DES = "Designer Calculator"
REV = "Rev S"
DASH = "\u2014"
TITLES = {
    ("Cut List", "A1"): f'="Cut List {DASH} "&AppRev&" (lumber sticks | panels in columns J+)"',
    ("Purchase Summary", "A1"): f'="Purchase Summary {DASH} "&AppRev&" (lumber + sheets)"',
    ("Stock Lumber", "A1"): f'="Stock Lumber {DASH} "&AppRev',
    ("Stock Sheets", "A1"): f'="Stock Sheets {DASH} "&AppRev&" (plywood / OSB)"',
    (DES, "J8"): '=AppRev&": Generate, then Export to SolidWorks"',
}
A58 = "Kerf = D3 on this sheet (0 to 0.5 in). Instructions: README.md in the workbook folder."


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pre-pack4c") as (xl, wb):
        for name, fn in MODULES:
            set_module_code(wb, name, (VBA / fn).read_text(encoding="utf-8"))
        for i in range(wb.Names.Count, 0, -1):
            if wb.Names(i).Name == "AppRev":
                wb.Names(i).Delete()
        wb.Names.Add("AppRev", f'="{REV}"')

        ws = wb.Worksheets(DES)
        ws.Unprotect("")
        a1 = ws.Range("A1").Formula
        if "AppRev" not in a1:
            assert '"Crate Designer Calculator - Rev S"' in a1, a1
            ws.Range("A1").Formula = a1.replace('"Crate Designer Calculator - Rev S"', '"Crate Designer Calculator - "&AppRev')
        print("A58 was:", ws.Range("A58").Value)
        assert "Instructions sheet" in str(ws.Range("A58").Value) or ws.Range("A58").Value == A58, ws.Range("A58").Value
        ws.Range("A58").Value = A58
        for (sheet, addr), f in TITLES.items():
            sh = wb.Worksheets(sheet)
            prot = sh.ProtectContents
            if prot:
                sh.Unprotect("")
            sh.Range(addr).Formula = f
            if prot and sheet != DES:
                sh.Protect("", False, True, True)

        old = ws.Range("AD9:AH10")
        print("AD9:AH10 before:", [c.Formula for c in old])
        old.UnMerge()
        old.Validation.Delete()
        old.Clear()

        run_macro(xl, "RefreshPanelNest")
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        run_macro(xl, "SetupTravelerPrint")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()

        for addr in ("AE9", "AE10"):
            try:
                t = ws.Range(addr).Validation.Type
            except Exception:
                t = None
            assert t is None, f"{addr} still has validation type {t}"
        cl = wb.Worksheets("Cut List")
        for sheet, addr in [(DES, "A1"), (DES, "J8"), ("Cut List", "A1"), ("Cut List", "J1"), ("Purchase Summary", "A1"),
                            ("Stock Lumber", "A1"), ("Stock Sheets", "A1")]:
            v = str(wb.Worksheets(sheet).Range(addr).Value)
            print(f"{sheet}!{addr}: {v}")
            assert REV in v, f"{sheet}!{addr} = {v!r}"
        stale = stale_hits(scan(wb), "S")
        assert not stale, "stale revision text: " + " | ".join(stale)
        print("Designer print area:", ws.PageSetup.PrintArea, "| Layout:", wb.Worksheets("Layout").PageSetup.PrintArea)
        print("traveler:", run_macro(xl, "TravelerSheetNames"))
        assert cl.Range("J1").Value and "#" not in str(cl.Range("J1").Text)


if __name__ == "__main__":
    main()
