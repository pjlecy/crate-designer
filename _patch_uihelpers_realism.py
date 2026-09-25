"""Patch UIHelpers crate BOM then smoke-test Generate."""
from pathlib import Path

import win32com.client as win32

ROOT = Path(r"c:\Users\fp6016aa\Documents\crate designer")
DST = ROOT / "Lumber_Efficiency_Designer_Calculator_RevR.xlsm"


def main() -> None:
    review = (ROOT / "_review_vba" / "UIHelpers.bas").read_text(encoding="utf-8")
    r0 = review.find('ws.Range("B" & lumberRow).Value = "Bottom header "')
    if r0 < 0:
        raise SystemExit("review missing Bottom header")
    block_start = review.rfind("If Not palletOnly Then", 0, r0)
    r1 = review.find("panelRow = 13", r0)
    new_block = review[block_start:r1]
    print("new_block has Side diagonal:", "Side diagonal" in new_block)

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass

    wb = excel.Workbooks.Open(str(DST.resolve()))
    try:
        cm = wb.VBProject.VBComponents("UIHelpers").CodeModule
        text = cm.Lines(1, cm.CountOfLines)
        search_from = text.find('ws.Range("B13:F42").ClearContents')
        w0 = text.find("If Not palletOnly Then", search_from)
        w1 = text.find("panelRow = 13", w0)
        if w0 < 0 or w1 < 0:
            raise SystemExit(f"markers missing w0={w0} w1={w1}")
        print("replacing workbook block chars", w1 - w0, "->", len(new_block))
        text2 = text[:w0] + new_block + text[w1:]
        cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(text2)
        wb.Save()
        print("UIHelpers saved")

        ws = wb.Worksheets("Designer Calculator")
        try:
            ws.Unprotect("")
        except Exception:
            pass
        ws.Range("AI2").Value = "SILENT"
        ws.Range("K2").Value = 48
        ws.Range("M2").Value = 40
        ws.Range("K3").Value = 36
        ws.Range("K5").Value = "2x6"
        ws.Range("M5").Value = None
        ws.Range("K6").Value = "(none)"

        print("running Generate...")
        excel.Run("GenerateCrateFromSize")
        print("Generate done")

        bom = []
        for r in range(13, 35):
            b = ws.Range(f"B{r}").Value
            if not b:
                break
            bom.append((str(b), float(ws.Range(f"D{r}").Value or 0), float(ws.Range(f"E{r}").Value or 0)))
        for row in bom:
            print(" BOM", row)

        assert any("header" in x[0].lower() for x in bom)
        assert any("Side diagonal" in x[0] for x in bom)
        assert any("End diagonal" in x[0] for x in bom)
        rail = next(x for x in bom if x[0].startswith("Bottom rail"))
        assert abs(rail[1] - 45) < 0.2, rail

        sw = wb.Worksheets("SW Export")
        last = int(sw.Cells(sw.Rows.Count, 1).End(-4162).Row)
        groups = {}
        header_z = stringer_z = None
        for r in range(2, last + 1):
            g = str(sw.Cells(r, 2).Value or "")
            groups[g] = groups.get(g, 0) + 1
            z1 = float(sw.Cells(r, 7).Value or 0)
            if g == "BottomEnd":
                header_z = z1
            if g == "Stringer" and stringer_z is None:
                stringer_z = z1
        print("groups", groups)
        print("z str/hdr", stringer_z, header_z)
        assert groups.get("SideDiag") == 2 and groups.get("EndDiag") == 2
        assert header_z > stringer_z + 0.5

        n = excel.Run("SWExportMemberCount")
        print("members", n, "Layout", wb.Worksheets("Layout").Range("B5").Value)

        ws.Range("K3").Value = 0
        excel.Run("GenerateCrateFromSize")
        print("pallet members", excel.Run("SWExportMemberCount"))

        wb.Save()
        print("ALL OK")
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
