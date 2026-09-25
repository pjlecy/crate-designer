"""Inject style inference: sheathed walls drop diags; panels on Layout."""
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


def group_counts(sw) -> dict[str, int]:
    last = int(sw.Cells(sw.Rows.Count, 1).End(-4162).Row)
    groups: dict[str, int] = {}
    for r in range(2, last + 1):
        g = str(sw.Cells(r, 2).Value or "")
        if not g:
            continue
        groups[g] = groups.get(g, 0) + 1
    return groups


def bom_names(ws) -> list[str]:
    names: list[str] = []
    for r in range(13, 40):
        b = ws.Range(f"B{r}").Value
        if not b:
            break
        names.append(str(b))
    return names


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
        for mod in ("SWExport", "CrateLayout", "UIHelpers"):
            replace_module(
                vb,
                mod,
                strip_bas((ROOT / "_review_vba" / f"{mod}.bas").read_text(encoding="utf-8")),
            )
            print(f"{mod} OK")

        ws = wb.Worksheets("Designer Calculator")
        try:
            ws.Unprotect("")
        except Exception:
            pass
        ws.Range("AI2").Value = "SILENT"
        ws.Range("K2").Value = 48
        ws.Range("M2").Value = 40
        ws.Range("K3").Value = 36
        ws.Range("K4").Value = "4x4"
        ws.Range("M4").Value = 3
        ws.Range("K5").Value = "2x6"
        ws.Range("M5").Value = ""
        ws.Range("K6").Value = "(none)"
        ws.Range("K7").Value = "(none)"

        # --- OPEN crate: no walls/lid → lumber diagonals ---
        ws.Range("N4").Value = "(none)"
        ws.Range("N5").Value = "(none)"
        excel.Run("GenerateCrateFromSize")
        sw = wb.Worksheets("SW Export")
        g_open = group_counts(sw)
        bom_open = bom_names(ws)
        lay = wb.Worksheets("Layout")
        n_open = excel.Run("SWExportMemberCount")
        print("OPEN groups", g_open)
        print("OPEN style", lay.Range("B6").Value, "members", n_open, "shapes", lay.Shapes.Count)
        assert g_open.get("SideDiag", 0) == 2, g_open
        assert g_open.get("EndDiag", 0) == 2, g_open
        assert g_open.get("PanelWall", 0) == 0, g_open
        assert any("Side diagonal" in x for x in bom_open), bom_open
        assert "diagonal" in str(lay.Range("B6").Value).lower() or "open" in str(lay.Range("B6").Value).lower()
        assert n_open == lay.Range("B5").Value

        # --- SHEATHED crate: ply walls+lid → panels, no diags ---
        ws.Range("N4").Value = "Plywood 3/4"
        ws.Range("N5").Value = "Plywood 1/2"
        excel.Run("GenerateCrateFromSize")
        g_sheath = group_counts(sw)
        bom_sheath = bom_names(ws)
        n_sheath = excel.Run("SWExportMemberCount")
        print("SHEATH groups", g_sheath)
        print("SHEATH style", lay.Range("B6").Value, "members", n_sheath, "shapes", lay.Shapes.Count)
        assert g_sheath.get("SideDiag", 0) == 0, g_sheath
        assert g_sheath.get("EndDiag", 0) == 0, g_sheath
        assert g_sheath.get("PanelWall", 0) == 4, g_sheath
        assert g_sheath.get("PanelLid", 0) == 1, g_sheath
        assert not any("diagonal" in x.lower() for x in bom_sheath), bom_sheath
        assert "sheath" in str(lay.Range("B6").Value).lower()
        assert n_sheath == lay.Range("B5").Value
        assert lay.Shapes.Count == n_sheath * 3 + 3, (
            f"expected {n_sheath * 3 + 3} shapes, got {lay.Shapes.Count}"
        )

        # sheathed should add panels but drop 4 diags vs open baseline (open had 4 diags, sheath has 5 panels)
        assert n_sheath == n_open - 4 + 5, f"open={n_open} sheath={n_sheath}"

        wb.Save()
        print("Saved OK — style inference live")
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
