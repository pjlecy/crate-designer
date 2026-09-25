"""Inject Rev R SW-export fixes into the .xlsm VBA project."""
from __future__ import annotations

import time
from pathlib import Path

import win32com.client as win32

ROOT = Path(r"c:\Users\fp6016aa\Documents\crate designer")
DST = ROOT / "Lumber_Efficiency_Designer_Calculator_RevR.xlsm"
SW_SRC = ROOT / "_review_vba" / "SWExport.bas"
UI_SRC = ROOT / "_review_vba" / "UIHelpers.bas"


def strip_bas_header(text: str) -> str:
    lines = text.splitlines()
    # Drop Attribute VB_Name / leading blanks; keep Option Explicit onward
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
        comp = vbproj.VBComponents.Add(1)  # vbext_ct_StdModule
        comp.Name = name
    cm = comp.CodeModule
    n = cm.CountOfLines
    if n > 0:
        cm.DeleteLines(1, n)
    cm.AddFromString(code)


def patch_uihelpers_export_section(vbproj) -> None:
    """Replace ExportPlacementCsvNow through end of FindSolidWorksExe from review file."""
    ui_text = UI_SRC.read_text(encoding="utf-8", errors="replace")
    marker = "Public Sub ExportPlacementCsvNow()"
    idx = ui_text.find(marker)
    if idx < 0:
        raise RuntimeError("ExportPlacementCsvNow not found in review UIHelpers.bas")
    new_tail = ui_text[idx:]

    comp = vbproj.VBComponents("UIHelpers")
    cm = comp.CodeModule
    full = cm.Lines(1, cm.CountOfLines)
    old_idx = full.find(marker)
    if old_idx < 0:
        raise RuntimeError("ExportPlacementCsvNow not found in workbook UIHelpers")
    # Find 1-based start line
    start_line = None
    for i, line in enumerate(full.splitlines(), start=1):
        if line.startswith("Public Sub ExportPlacementCsvNow()"):
            start_line = i
            break
    if start_line is None:
        raise RuntimeError("could not locate ExportPlacementCsvNow line")

    end_line = cm.CountOfLines
    cm.DeleteLines(start_line, end_line - start_line + 1)
    cm.AddFromString(new_tail)


def main() -> None:
    # Ensure root pointers exist for SW macro even before Excel Generate
    (ROOT / "Exports").mkdir(exist_ok=True)
    (ROOT / "sw_macros").mkdir(exist_ok=True)
    for p in (ROOT / "Exports" / "crate_root.txt", ROOT / "sw_macros" / "crate_root.txt"):
        p.write_text(str(ROOT) + "\n", encoding="ascii")

    sw_code = strip_bas_header(SW_SRC.read_text(encoding="utf-8", errors="replace"))

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass

    # Trust access to VBA project
    try:
        import winreg

        for ver in ("16.0", "15.0", "14.0"):
            try:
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
    except Exception:
        pass

    time.sleep(1)
    wb = excel.Workbooks.Open(str(DST.resolve()))
    try:
        vbproj = wb.VBProject
        replace_module(vbproj, "SWExport", sw_code)
        print("SWExport replaced")
        patch_uihelpers_export_section(vbproj)
        print("UIHelpers export section replaced")

        # Hide SW Export if present
        try:
            sh = wb.Worksheets("SW Export")
            sh.Visible = 0  # xlSheetHidden
            print("SW Export hidden")
        except Exception as e:
            print("SW Export hide skip:", e)

        wb.Save()
        print("Saved", DST.name)
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
