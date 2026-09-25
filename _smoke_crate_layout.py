"""Smoke-test Layout tab: pallet + crate member counts and shape refresh."""
from pathlib import Path

import win32com.client as win32

DST = Path(r"c:\Users\fp6016aa\Documents\crate designer\Lumber_Efficiency_Designer_Calculator_RevR.xlsm")


def main() -> None:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass

    wb = excel.Workbooks.Open(str(DST.resolve()))
    try:
        ws = wb.Worksheets("Designer Calculator")
        try:
            ws.Unprotect("")
        except Exception:
            pass
        ws.Range("AI2").Value = "SILENT"

        # --- Pallet ---
        ws.Range("K2").Value = 48
        ws.Range("M2").Value = 40
        ws.Range("K3").Value = 0
        excel.Run("GenerateCrateFromSize")
        n = excel.Run("SWExportMemberCount")
        lay = wb.Worksheets("Layout")
        shapes1 = lay.Shapes.Count
        b5 = lay.Range("B5").Value
        print("PALLET members", n, "Layout B5", b5, "shapes", shapes1)
        assert n == b5, "pallet count mismatch"
        assert shapes1 == n * 3 + 3, f"expected {n*3+3} shapes, got {shapes1}"

        # --- Crate ---
        ws.Range("K3").Value = 36
        excel.Run("GenerateCrateFromSize")
        n2 = excel.Run("SWExportMemberCount")
        shapes2 = lay.Shapes.Count
        b5b = lay.Range("B5").Value
        print("CRATE members", n2, "Layout B5", b5b, "shapes", shapes2, "status", lay.Range("B3").Value)
        assert n2 == b5b, "crate count mismatch"
        assert shapes2 == n2 * 3 + 3, f"expected {n2*3+3} shapes, got {shapes2}"
        assert n2 > n, "crate should have more members than pallet"

        # Re-generate should not accumulate shapes
        excel.Run("GenerateCrateFromSize")
        shapes3 = lay.Shapes.Count
        print("RE-GEN shapes", shapes3)
        assert shapes3 == shapes2, "shape leak on regenerate"

        print("ALL OK")
        wb.Save()
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
