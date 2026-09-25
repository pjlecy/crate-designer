"""Inject pallet-across-stringers Generate + SWExport + Layout bbox fix."""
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


def patch_uihelpers_deck(cm) -> None:
    """Patch Generate deck qty/cut in-place (workbook module order may differ)."""
    text = cm.Lines(1, cm.CountOfLines)
    replacements = [
        (
            "topQty = Application.Max(2, Int(W / topFace + 0.0000001))",
            "topQty = Application.Max(2, Int(L / topFace + 0.0000001))",
        ),
        (
            "botQty = Application.Max(3, Int(W / botFace + 0.0000001))",
            "botQty = Application.Max(3, Int(L / botFace + 0.0000001))",
        ),
        (
            'ws.Range("B" & lumberRow).Value = "Top deck board " & topDeck\r\n'
            '        ws.Range("C" & lumberRow).Value = topDeck\r\n'
            '        ws.Range("D" & lumberRow).Value = L\r\n'
            '        ws.Range("E" & lumberRow).Value = topQty',
            'ws.Range("B" & lumberRow).Value = "Top deck board " & topDeck\r\n'
            '        ws.Range("C" & lumberRow).Value = topDeck\r\n'
            '        ws.Range("D" & lumberRow).Value = W\r\n'
            '        ws.Range("E" & lumberRow).Value = topQty',
        ),
        (
            'ws.Range("B" & lumberRow).Value = "Bottom deck board " & botDeck\r\n'
            '        ws.Range("C" & lumberRow).Value = botDeck\r\n'
            '        ws.Range("D" & lumberRow).Value = L\r\n'
            '        ws.Range("E" & lumberRow).Value = botQty',
            'ws.Range("B" & lumberRow).Value = "Bottom deck board " & botDeck\r\n'
            '        ws.Range("C" & lumberRow).Value = botDeck\r\n'
            '        ws.Range("D" & lumberRow).Value = W\r\n'
            '        ws.Range("E" & lumberRow).Value = botQty',
        ),
    ]
    # Also handle \n only
    new = text
    for old, repl in replacements:
        if old in new:
            new = new.replace(old, repl, 1)
        else:
            old2 = old.replace("\r\n", "\n")
            repl2 = repl.replace("\r\n", "\n")
            if old2 in new:
                new = new.replace(old2, repl2, 1)
            else:
                print("WARN missing patch chunk:", old[:60].replace("\r\n", " | "))

    # modeMsg soft updates if present
    soft = [
        (
            '"Stringers: " & stringerQty & " x " & stringerProf & vbCrLf & _\r\n'
            '                  "Top deck: " & IIf(hasTopDeck, topDeck & " x" & topQty, "(none)") & vbCrLf & _\r\n'
            '                  "Bottom deck: " & IIf(hasBotDeck, botDeck & " x" & botQty, "(none) — skid-style") & vbCrLf & _',
            '"Stringers: " & stringerQty & " x " & stringerProf & " along length" & vbCrLf & _\r\n'
            '                  "Top deck: " & IIf(hasTopDeck, topDeck & " x" & topQty & " across stringers (cut " & Format(W, "0.##") & ")", "(none)") & vbCrLf & _\r\n'
            '                  "Bottom deck: " & IIf(hasBotDeck, botDeck & " x" & botQty & " across stringers", "(none) — skid-style") & vbCrLf & _',
        ),
    ]
    for old, repl in soft:
        if old in new:
            new = new.replace(old, repl, 1)
        else:
            old2 = old.replace("\r\n", "\n")
            repl2 = repl.replace("\r\n", "\n")
            if old2 in new:
                new = new.replace(old2, repl2, 1)

    if new == text:
        raise RuntimeError("UIHelpers deck patches did not apply")
    n = cm.CountOfLines
    cm.DeleteLines(1, n)
    cm.AddFromString(new)
    print("UIHelpers deck patches applied")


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
        patch_uihelpers_deck(vb.VBComponents("UIHelpers").CodeModule)

        ws = wb.Worksheets("Designer Calculator")
        try:
            ws.Unprotect("")
        except Exception:
            pass
        ws.Range("AI2").Value = "SILENT"
        ws.Range("K2").Value = 48
        ws.Range("M2").Value = 40
        ws.Range("K3").Value = 0
        ws.Range("K5").Value = "2x6"
        ws.Range("M5").Value = ""  # auto qty
        ws.Range("K6").Value = "(none)"
        excel.Run("GenerateCrateFromSize")

        # BOM checks
        print("BOM D13 stringer cut", ws.Range("D13").Value, "E", ws.Range("E13").Value)
        print("BOM D14 deck cut", ws.Range("D14").Value, "E", ws.Range("E14").Value, "C", ws.Range("C14").Value)

        n = excel.Run("SWExportMemberCount")
        lay = wb.Worksheets("Layout")
        print("members", n, "Layout size", lay.Range("B4").Value, "B5", lay.Range("B5").Value)

        sw = wb.Worksheets("SW Export")
        last = int(sw.Cells(sw.Rows.Count, 1).End(-4162).Row)  # xlUp
        decks_ok = 0
        stringers_ok = 0
        for r in range(2, last + 1):
            g = str(sw.Cells(r, 2).Value or "")
            x1 = float(sw.Cells(r, 5).Value or 0)
            y1 = float(sw.Cells(r, 6).Value or 0)
            x2 = float(sw.Cells(r, 8).Value or 0)
            y2 = float(sw.Cells(r, 9).Value or 0)
            length = float(sw.Cells(r, 11).Value or 0)
            if g == "TopDeck":
                assert abs(x1 - x2) < 0.01, f"deck should be along Y, row {r} {x1}->{x2}"
                assert abs(length - 40) < 0.25, f"deck cut should be W=40, got {length}"
                decks_ok += 1
            if g == "Stringer":
                assert abs(y1 - y2) < 0.01, f"stringer along X, row {r}"
                assert abs(length - 48) < 0.25, f"stringer cut L=48, got {length}"
                stringers_ok += 1
        print("decks_ok", decks_ok, "stringers_ok", stringers_ok)
        assert decks_ok >= 2 and stringers_ok >= 2

        size = str(lay.Range("B4").Value)
        print("size string", size)
        assert "50.75" not in size, "bbox still wrong"
        # span should be about 48 x 40
        parts = size.replace(" ", "").split("×")
        assert abs(float(parts[0]) - 48) < 1.5, parts
        assert abs(float(parts[1]) - 40) < 1.5, parts
        wb.Save()
        print("Saved OK")
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
