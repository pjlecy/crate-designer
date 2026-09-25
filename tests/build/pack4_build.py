"""Pack 4 A+B: sheathing laps the perimeter base member, one-splice-per-member planner, laminated skids,
shop-standard INPUT block (blank = warning) and hardware BOM on the Designer.
Usage: python pack4_build.py <RevS.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import edit_workbook, run_macro, set_module_code  # noqa: E402

VBA = HERE.parent.parent / "vba" if (HERE.parent.parent / "vba").is_dir() else HERE / "vba"
DES = "Designer Calculator"
MODULES = [("SWExport", "SWExport.bas"), ("Splices", "Splices.bas"), ("UIHelpers", "UIHelpers.bas"),
           ("SWBomImport", "SWBomImport.bas"), ("JobTools", "JobTools.bas"), ("PanelTools", "PanelTools.bas"),
           ("Sheet1", "Sheet1.cls")]

HEAD_FILL = 0x483824      # RGB(36,56,72), same as the other Designer section bands
INPUT_FILL = 0xE4F5FC     # RGB(252,245,228) input cream
WHITE = 0xFFFFFF

# name, label, DV (type, operator, f1, f2) with type 2 decimal / 1 whole / 3 list; operator 1 = between
SHOP = [
    ("GroundClear", "Ground clearance below sheathing (in)", (2, 1, "0", "12")),
    ("BaseNailSpacing", "Base nail spacing (in)", (2, 1, "0.5", "48")),
    ("ScabLenFactor", "Scab length (x member depth)", (2, 1, "0.5", "20")),
    ("GussetThick", "Gusset thickness, light members (in)", (2, 1, "0.125", "1.5")),
    ("SpliceFastPerSide", "Splice fasteners per side of joint", (1, 1, "1", "50")),
    ("SpliceFastType", "Splice fastener type (clinched nails / bolts)", (3, None, "clinched nails,bolts", None)),
    ("SpliceKeepOut", "Splice keep-out from ends / forks / loads / lifts (in)", (2, 1, "0", "60")),
    ("SpliceStagger", "Splice stagger, adjacent members (in)", (2, 1, "0", "120")),
    ("LiftPoints", "Lift / tie-down points (in from each end)", (2, 1, "1", "240")),
    ("LamLayerProf", "Laminated skid layer profile (blank = splice)", (3, None, "=StockProfiles", None)),
]
FIRST = 14


def band(ws, addr: str, text: str) -> None:
    r = ws.Range(addr)
    r.Merge()
    r.Value = text
    r.Interior.Color = HEAD_FILL
    r.Font.Color = WHITE
    r.Font.Bold = True
    r.Font.Size = 9
    r.HorizontalAlignment = -4131


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pre-pack4ab") as (xl, wb):
        for name, fn in MODULES:
            set_module_code(wb, name, (VBA / fn).read_text(encoding="utf-8"))
        ws = wb.Worksheets(DES)
        ws.Unprotect("")

        blk = ws.Range("AD11:AH42")
        blk.UnMerge()
        blk.Validation.Delete()
        blk.Clear()
        for i in range(wb.Names.Count, 0, -1):
            if wb.Names(i).Name in {n for n, _l, _d in SHOP} | {"HardwareBOM"}:
                wb.Names(i).Delete()

        band(ws, "AD13:AH13", "SHOP STANDARDS - INPUT (blank = warning until set)")
        for k, (name, label, dv) in enumerate(SHOP):
            r = FIRST + k
            lab = ws.Range(f"AD{r}:AG{r}")
            lab.Merge()
            lab.Value = label
            lab.Font.Size = 8
            lab.Font.Color = 0x8B7464  # RGB(100,116,139)
            lab.HorizontalAlignment = -4152
            cell = ws.Range(f"AH{r}")
            cell.ClearContents()
            cell.Interior.Color = INPUT_FILL
            cell.Font.Bold = True
            cell.Locked = False
            cell.Borders.LineStyle = 1
            cell.Borders.Color = 0xC0C0C0
            t, op, f1, f2 = dv
            if t == 3:
                cell.Validation.Add(3, 1, 1, f1)
                cell.Validation.ShowError = name != "SpliceFastType"
            else:
                cell.Validation.Add(t, 1, op, f1, f2)
            cell.Validation.IgnoreBlank = True
            cell.Validation.InputTitle = "Shop standard"
            cell.Validation.InputMessage = "Blank = not set: Generate warns and does not apply this rule."
            wb.Names.Add(name, f"='{DES}'!$AH${r}")
        note = ws.Range(f"AD{FIRST + len(SHOP)}:AH{FIRST + len(SHOP)}")
        note.Merge()
        note.Value = "Blank = not set: Generate shows a warning in T10 and the rule is not applied."
        note.Font.Size = 7
        note.Font.Italic = True
        note.Font.Color = 0x8B7464

        band(ws, "AD25:AH25", "HARDWARE BOM (fasteners, from Generate)")
        heads = [("AD26:AE26", "Item"), ("AF26", "Qty"), ("AG26:AH26", "Note")]
        for addr, txt in heads:
            h = ws.Range(addr)
            if h.Count > 1:
                h.Merge()
            h.Value = txt
            h.Font.Bold = True
            h.Font.Size = 8
            h.Interior.Color = 0xF0E8E2  # RGB(226,232,240)
        for r in range(27, 33):
            ws.Range(f"AD{r}:AE{r}").Merge()
            ws.Range(f"AG{r}:AH{r}").Merge()
            ws.Range(f"AD{r}:AH{r}").Font.Size = 8
            ws.Range(f"AG{r}:AH{r}").ShrinkToFit = True
            ws.Range(f"AD{r}:AE{r}").ShrinkToFit = True
            ws.Range(f"AD{r}:AH{r}").Borders(9).LineStyle = 1
            ws.Range(f"AD{r}:AH{r}").Borders(9).Color = 0xE0E0E0
        wb.Names.Add("HardwareBOM", f"='{DES}'!$AD$27:$AH$32")

        print("widths AD..AH:", [ws.Columns(c).ColumnWidth for c in range(30, 35)])
        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        run_macro(xl, "SetupTravelerPrint")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()

        for name, _l, _d in SHOP:
            v = wb.Names(name).RefersToRange.Value
            assert v in (None, ""), f"{name} not blank: {v!r}"
        t10 = str(ws.Range("T10").Value)
        assert str(ws.Range("P7").Value).startswith("Nest OK"), ws.Range("P7").Value
        assert "Ground clearance below sheathing (in) (AH14) is blank" in t10, t10[:300]
        print("E6:", ws.Range("E6").Value, "| P10:", ws.Range("P10").Value, "| K13:", ws.Range("K13").Value)
        print("panels:", [(ws.Cells(r, 15).Value, ws.Cells(r, 17).Value, ws.Cells(r, 18).Value, ws.Cells(r, 20).Value)
                          for r in range(13, 18) if ws.Cells(r, 15).Value])
        print("T10:", t10)


if __name__ == "__main__":
    main()
