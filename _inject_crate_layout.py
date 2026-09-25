"""Inject CrateLayout module + updated SWExport into Rev R."""
from __future__ import annotations

import time
from pathlib import Path

import win32com.client as win32

from _safe_xl import open_for_edit, target_path

ROOT = Path(__file__).resolve().parent
DST = target_path(__doc__)
CRATE_SRC = ROOT / "_review_vba" / "CrateLayout.bas"
SW_SRC = ROOT / "_review_vba" / "SWExport.bas"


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
        comp = vbproj.VBComponents.Add(1)  # std module
        comp.Name = name
    cm = comp.CodeModule
    n = cm.CountOfLines
    if n > 0:
        cm.DeleteLines(1, n)
    cm.AddFromString(code)


def main() -> None:
    with open_for_edit(DST) as (excel, wb):
        vbproj = wb.VBProject
        replace_module(vbproj, "CrateLayout", strip_bas(CRATE_SRC.read_text(encoding="utf-8")))
        print("CrateLayout injected")
        replace_module(vbproj, "SWExport", strip_bas(SW_SRC.read_text(encoding="utf-8")))
        print("SWExport replaced")

        # Create Layout sheet + first draw if SW Export has data
        try:
            excel.Run("RefreshCrateLayout")
            print("RefreshCrateLayout ran")
        except Exception as ex:
            print("RefreshCrateLayout first run:", ex)

        names = [s.Name for s in wb.Worksheets]
        print("sheets:", names)
        if "Layout" in names:
            lay = wb.Worksheets("Layout")
            print("Layout visible=", lay.Visible, "B3=", lay.Range("B3").Value, "B5=", lay.Range("B5").Value)
            print("shapes", lay.Shapes.Count)



if __name__ == "__main__":
    main()
