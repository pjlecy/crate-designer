"""Inject Rev R realism upgrade: headers, diagonals, post-seated rails."""
from __future__ import annotations

import time
from pathlib import Path

import win32com.client as win32

ROOT = Path(r"c:\Users\fp6016aa\Documents\crate designer")
DST = ROOT / "Lumber_Efficiency_Designer_Calculator_RevR.xlsm"


def strip_bas(text: str) -> str:
    lines = text.splitlines()
    out: list[str] = []
    started = False
    for line in lines:
        if not started:
            if line.strip().startswith("Attribute VB_Name"):
                continue
            if line.strip() == "":
                continue
            started = True
        out.append(line)
    return "\n".join(out) + "\n"


def replace_module(vbproj, name: str, code: str) -> None:
    try:
        comp = vbproj.VBComponents(name)
    except Exception:
        comp = vbproj.VBComponents.Add(1)
        comp.Name = name
    cm = comp.CodeModule
    n = cm.CountOfLines
    if n > 0:
        cm.DeleteLines(1, n)
    cm.AddFromString(code)


def patch_generate_crate_bom(cm) -> None:
    text = cm.Lines(1, cm.CountOfLines)
    old_start = 'ws.Range("B" & lumberRow).Value = "Bottom end member "'
    new_start = 'ws.Range("B" & lumberRow).Value = "Bottom header "'
    if "Bottom header " in text and "Side diagonal 2x4" in text:
        print("UIHelpers crate BOM already patched")
        return
    if old_start not in text and "Bottom end member " not in text:
        # maybe already header without diagonals
        if 'Value = "Bottom header "' in text and "Side diagonal" not in text:
            pass
        else:
            raise RuntimeError("Could not find crate BOM block to patch")

    # Pull replacement from review UIHelpers
    review = (ROOT / "_review_vba" / "UIHelpers.bas").read_text(encoding="utf-8")
    marker = 'If Not palletOnly Then'
    # Find the crate lumber block in review: from Bottom header through Lid brace line before panelRow
    r0 = review.find('ws.Range("B" & lumberRow).Value = "Bottom header "')
    if r0 < 0:
        r0 = review.find('ws.Range("B" & lumberRow).Value = "Bottom end member "')
    r1 = review.find("panelRow = 13", r0)
    if r0 < 0 or r1 < 0:
        raise RuntimeError("review crate BOM markers missing")
    # include a bit before: Dim postInset block starts at If Not palletOnly
    block_start = review.rfind("If Not palletOnly Then", 0, r0)
    new_block = review[block_start:r1]

    w0 = text.find("If Not palletOnly Then")
    # find the Generate one near lumber — there may be only one in Generate
    # Prefer the one that contains Bottom end/header after lumberRow clears
    search_from = text.find('ws.Range("B13:F42").ClearContents')
    w0 = text.find("If Not palletOnly Then", search_from)
    w1 = text.find("panelRow = 13", w0)
    if w0 < 0 or w1 < 0:
        raise RuntimeError("workbook crate BOM markers missing")
    text2 = text[:w0] + new_block + text[w1:]
    n = cm.CountOfLines
    cm.DeleteLines(1, n)
    cm.AddFromString(text2)
    print("UIHelpers crate BOM replaced")


def main() -> None:
    for ver in ("16.0", "15.0"):
        try:
            import winreg

            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                rf"Software\Microsoft\Office\{ver}\Excel\Security",
                0,
                winreg.KEY_SET_VALUE,
            )
            winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, 1)
            winreg.CloseKey(key)
        except OSError:
            pass

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass
    time.sleep(1)

    wb = excel.Workbooks.Open(str(DST.resolve()))
    try:
        vb = wb.VBProject
        replace_module(vb, "SWExport", strip_bas((ROOT / "_review_vba" / "SWExport.bas").read_text(encoding="utf-8")))
        print("SWExport OK")
        replace_module(vb, "CrateLayout", strip_bas((ROOT / "_review_vba" / "CrateLayout.bas").read_text(encoding="utf-8")))
        print("CrateLayout OK")
        patch_generate_crate_bom(vb.VBComponents("UIHelpers").CodeModule)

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
        ws.Range("M5").Value = ""
        ws.Range("K6").Value = "(none)"
        excel.Run("GenerateCrateFromSize")

        # BOM smoke
        bom = []
        for r in range(13, 30):
            b = ws.Range(f"B{r}").Value
            if not b:
                break
            bom.append((str(b), ws.Range(f"D{r}").Value, ws.Range(f"E{r}").Value))
        print("BOM lines:")
        for row in bom:
            print(" ", row)

        assert any("header" in x[0].lower() for x in bom), "missing header"
        assert any("Side diagonal" in x[0] for x in bom), "missing side diagonal"
        assert any("End diagonal" in x[0] for x in bom), "missing end diagonal"
        rail = next(x for x in bom if x[0].startswith("Bottom rail"))
        assert abs(float(rail[1]) - 45) < 0.2, f"rail cut expected ~45, got {rail[1]}"

        sw = wb.Worksheets("SW Export")
        last = int(sw.Cells(sw.Rows.Count, 1).End(-4162).Row)
        groups = {}
        header_z = None
        stringer_z = None
        for r in range(2, last + 1):
            g = str(sw.Cells(r, 2).Value or "")
            groups[g] = groups.get(g, 0) + 1
            z1 = float(sw.Cells(r, 7).Value or 0)
            if g == "BottomEnd":
                header_z = z1
            if g == "Stringer" and stringer_z is None:
                stringer_z = z1
        print("groups", groups)
        assert groups.get("SideDiag", 0) == 2
        assert groups.get("EndDiag", 0) == 2
        assert groups.get("BottomEnd", 0) == 2
        assert header_z is not None and stringer_z is not None
        assert header_z > stringer_z + 0.5, f"header should sit on skids: hdr={header_z} str={stringer_z}"

        n = excel.Run("SWExportMemberCount")
        lay = wb.Worksheets("Layout")
        print("members", n, "Layout B5", lay.Range("B5").Value, "shapes", lay.Shapes.Count)
        assert n == lay.Range("B5").Value

        # pallet still works
        ws.Range("K3").Value = 0
        excel.Run("GenerateCrateFromSize")
        n_p = excel.Run("SWExportMemberCount")
        print("pallet members", n_p)
        assert n_p < n

        wb.Save()
        print("Saved OK")
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
