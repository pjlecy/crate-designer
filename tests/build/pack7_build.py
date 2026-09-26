"""Pack 7: construction options in RevU (byte copy of RevT).
- pushes every vba/ module,
- greys superseded SkidBuild (AH35), adds NotchWidth/NotchDepth (AH58/59),
- CONSTRUCTION OPTIONS block AD62:AH81 with named cells and DV lists,
- opt_WallSheath / opt_LidSheath on N4/N5 as absolute names $N$4 / $N$5 (shown in the block as mirrors),
- stock lumber rows (no second PLY sheet SKU), Purchase Summary TBD formulas,
- AppRev = Rev U, reference crate Generate (44 pieces).
Usage: python pack7_build.py <RevU.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import ROOT, edit_workbook, run_macro, set_module_code  # noqa: E402

DES = "Designer Calculator"
REV = "Rev U"
HEAD_FILL = 0x483824
INPUT_FILL = 0xE4F5FC
GREY_FILL = 0xF4EFEC
SLATE = 0x8B7464
WHITE = 0xFFFFFF
REF = " - reference value, confirm"

# pack 5 house inputs (AH36:AH57 after SkidBuild greyed at AH35)
HOUSE = [
    ("ForkHMin", "fork_h_min: lowest fork-entry height (in), blank = not checked", None, (2, "0.5", "24")),
    ("ForkGapMin", "fork_gap_min: least clear gap between skids (in), blank = not checked", None, (2, "0.5", "240")),
    ("PSkidMax", "P_skid_max: max skid centre spacing (in)" + REF, 27.25, (2, "5.5", "240")),
    ("SStrMax", "S_str_max: max stringer centre spacing (in)" + REF, 12.8125, (2, "5.5", "240")),
    ("SVertMax", "S_vert_max: max clear run between wall verticals (in)" + REF, 53, (2, "1", "240")),
    ("HRailMax", "H_rail_max: max clear height between wall rails (in)" + REF, 29, (2, "1", "240")),
    ("SLidMax", "S_lid_max: max clear run between lid cross cleats (in)" + REF, 56.125, (2, "1", "240")),
    ("SLidShortMax", "S_lid_short_max: max clear run between lid long cleats (in)" + REF, 28, (2, "1", "240")),
    ("DeckGapMin", "Deck g_min: least gap between deck boards (in)" + REF, 0.1, (2, "0", "5")),
    ("DeckGapMax", "Deck g_max: largest gap before a ripped filler board (in), blank = no filler", None, (2, "0.01", "12")),
    ("DeckFit", "Deck fit clearance: deck length = clear width - this (in)", 0, (2, "0", "2")),
    ("DiagBracing", "Diagonal bracing in every wall bay (option)", "No", (3, "No,Yes", None)),
    ("StackLid", "Stackable lid: 2x4 joists on edge under the lid sheet (option)", "No", (3, "No,Yes", None)),
    ("LidJoistMaxSp", "Stackable-lid joist max centre spacing (in), blank = end joists only", None, (2, "1", "240")),
    ("TierWA", "Tier A max gross weight W_A (lb), blank = weight not checked", None, (2, "1", "100000")),
    ("TierWB", "Tier B max gross weight W_B (lb)", None, (2, "1", "100000")),
    ("TierWC", "Tier C max gross weight W_C (lb); heavier = engineer it", None, (2, "1", "100000")),
    ("TierTB", "Tier B sheathing thickness t_B (in)", None, (2, "0.1", "3")),
    ("TierTC", "Tier C sheathing thickness t_C (in)", None, (2, "0.1", "3")),
    ("FastType", "Fastener type, sheathing to frame (blank = no fastener lines)", None, None),
    ("FastSpacing", "Fastener spacing along each frame member (in)", None, (2, "0.5", "48")),
    ("SpeciesGrade", "Lumber species / grade (text, shown in the notes)", None, None),
    ("NotchWidth", "4-way NotchWidth (in), solid skids only" + REF, 9, (2, "1", "48")),
    ("NotchDepth", "4-way NotchDepth (in), solid skids only" + REF, 1.5, (2, "0.25", "6")),
]

OPTIONS = [
    ("opt_Skid", "Skid", "2x6 stacked flat x2,2x6 on edge,4x4,4x6 flat,4x6 on edge,6x6,2x6 stacked flat x3",
     "Skid size / build: skid height h_skid, skid face, fork height, OD height"),
    ("opt_StrProf", "Stringer size", "2x6,2x4,2x8", "Stringer lumber: stringer face, count and spacing"),
    ("opt_StrOrient", "Stringer orientation", "flat,on edge", "flat = 1.5 in high; on edge = the lumber width high (raises deck and OD)"),
    ("opt_Deck", "Deck", "2x6 boards,2x4 boards,2x8 boards,PLY 3/4 solid,PLY 1/2 solid",
     "Boards: count and gap; PLY solid: sheets, seams on stringers / blocking"),
    ("_mirror_wall", "Wall sheathing", None, "Input is N4 (name opt_WallSheath)"),
    ("opt_WallFrame", "Wall frame", "2x4 flat,2x4 on edge,2x6 flat", "Frame depth and face: bo, member counts, seam members (on edge = doubled)"),
    ("_mirror_lid", "Lid sheathing", None, "Input is N5 (name opt_LidSheath)"),
    ("opt_LidCleat", "Lid cleats", "2x4,2x6", "Lid cleat face: long cleat count and cross pieces"),
    ("opt_ForkEntry", "Fork entry", "2-way,4-way",
     "4-way = partial 4-way: end-entry openings W x D; forks from the long faces as before"),
]

HOUSE_HEAD = 34
SKID_ROW = 35
HOUSE_FIRST = 36
OPT_HEAD = 62
OPT_FIRST = 64

E10_NOTE = (
    "House style (pack 7): enter the product L x W x H (+ gaps); Generate sizes skids, stringers, deck, "
    "walls and lid from the clear size. K4:M7 show the counts. Limits: HOUSE STYLE INPUTS AD34:AH59; "
    "member choices: CONSTRUCTION OPTIONS AD62:AH81 (blank = default)."
)

STOCK_LUMBER = [
    ("2x8", 120, "Yes", "TBD", "price TBD - enter unit cost"),
    ("2x8", 144, "Yes", "TBD", "price TBD - enter unit cost"),
    ("2x8", 192, "Yes", "TBD", "price TBD - enter unit cost"),
    ("4x4", 192, "Yes", "TBD", "price TBD - enter unit cost"),
    ("4x6", 192, "Yes", "TBD", "price TBD - enter unit cost"),
    ("6x6", 96, "Yes", "TBD", "price TBD - enter unit cost"),
    ("6x6", 120, "Yes", "TBD", "price TBD - enter unit cost"),
    ("6x6", 144, "Yes", "TBD", "price TBD - enter unit cost"),
    ("6x6", 192, "Yes", "TBD", "price TBD - enter unit cost"),
]
# Plywood stays on the priced "Plywood 1/2" / "Plywood 3/4" rows already on Stock Sheets.
# "PLY 1/2" and "PLY 3/4" are aliases of those SKUs, not extra rows and not extra prices.


def band(ws, addr: str, text: str) -> None:
    r = ws.Range(addr)
    r.Merge()
    r.Value = text
    r.Interior.Color = HEAD_FILL
    r.Font.Color = WHITE
    r.Font.Bold = True
    r.Font.Size = 9
    r.HorizontalAlignment = -4131


def grey(cell) -> None:
    cell.Validation.Delete()
    cell.Interior.Color = GREY_FILL
    cell.Font.Color = SLATE
    cell.Font.Bold = True
    cell.Locked = True


def add_dv(cell, lst: str) -> None:
    cell.Validation.Delete()
    cell.Validation.Add(3, 1, 1, lst)
    cell.Validation.IgnoreBlank = True
    cell.Validation.InCellDropdown = True


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pack7") as (xl, wb):
        for m in sorted((ROOT / "vba").iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
        ws = wb.Worksheets(DES)
        ws.Unprotect("")

        wb.Names("AppRev").RefersTo = f'="{REV}"'
        ws.Range("E10").Value = E10_NOTE

        # SkidBuild superseded (kept for old jobs)
        grey(ws.Range("AH35"))
        ws.Range("AH35").Value = "2-ply 2x6"
        ws.Range("AD35").Value = "SUPERSEDED (pack 7): Skid build - use the Skid option (opt_Skid); kept for old jobs"

        # House style inputs AH36:AH59
        note_row = HOUSE_FIRST + len(HOUSE)
        blk = ws.Range(f"AD{HOUSE_HEAD}:AH{note_row}")
        blk.UnMerge()
        blk.Validation.Delete()
        band(ws, f"AD{HOUSE_HEAD}:AH{HOUSE_HEAD}", "HOUSE STYLE INPUTS (pack 5) - spans pre-filled with the reference values, confirm")
        for k, (name, label, default, dv) in enumerate(HOUSE):
            r = HOUSE_FIRST + k
            lab = ws.Range(f"AD{r}:AG{r}")
            lab.Merge()
            lab.Value = label
            lab.Font.Size = 8
            lab.Font.Color = SLATE
            lab.HorizontalAlignment = -4152
            cell = ws.Range(f"AH{r}")
            cell.Interior.Color = INPUT_FILL
            cell.Font.Bold = True
            cell.Locked = False
            cell.Borders.LineStyle = 1
            if dv:
                t, f1, f2 = dv
                if t == 3:
                    add_dv(cell, f1)
                else:
                    cell.Validation.Add(2, 1, 1, f1, f2)
                    cell.Validation.IgnoreBlank = True
            if default is not None:
                cell.Value = default
            try:
                wb.Names(name).Delete()
            except Exception:
                pass
            wb.Names.Add(name, f"='{DES}'!$AH${r}")
        ws.Range(f"AD{note_row}:AH{note_row}").Merge()
        ws.Range(f"AD{note_row}").Value = (
            "Span limits and 4-way notch size are required (reference crate values until the shop sets its own). "
            "Other blanks = not checked / no line, shown as a NOTE or WARNING in T10."
        )
        ws.Range(f"AD{note_row}").Font.Size = 7
        ws.Range(f"AD{note_row}").Font.Italic = True
        ws.Range(f"AD{note_row}").Font.Color = SLATE

        # N4/N5 names and sheathing DV
        sheet_dv = "OSB 7/16,Plywood 1/2,Plywood 3/4,(none),Plywood 1/4,Plywood 3/8,Plywood 5/8,OSB 1/2"
        for addr, nm in (("$N$4", "opt_WallSheath"), ("$N$5", "opt_LidSheath")):
            try:
                wb.Names(nm).Delete()
            except Exception:
                pass
            wb.Names.Add(nm, f"='{DES}'!{addr}")
            add_dv(ws.Range(addr), sheet_dv)
            ws.Range(addr).Value = "OSB 7/16"

        # CONSTRUCTION OPTIONS block
        opt_end = OPT_FIRST + len(OPTIONS) * 2
        ws.Range(f"AD{OPT_HEAD}:AH{opt_end}").UnMerge()
        band(ws, f"AD{OPT_HEAD}:AH{OPT_HEAD}", "CONSTRUCTION OPTIONS (pack 7) - blank = default (first entry in each list)")
        ws.Range(f"AD{OPT_HEAD + 1}:AH{OPT_HEAD + 1}").Merge()
        try:
            wb.Names("ForkOpening").Delete()
        except Exception:
            pass
        wb.Names.Add("ForkOpening", f"='{DES}'!$AD${OPT_HEAD + 1}")
        ws.Range(f"AD{OPT_HEAD + 1}").Font.Size = 8
        ws.Range(f"AD{OPT_HEAD + 1}").Font.Color = SLATE

        r = OPT_FIRST
        for name, label, lst, note in OPTIONS:
            lab = ws.Range(f"AD{r}:AE{r}")
            lab.Merge()
            lab.Value = label
            lab.Font.Size = 8
            lab.Font.Color = SLATE
            val = ws.Range(f"AF{r}:AH{r}")
            val.Merge()
            val.ClearContents()
            if name == "_mirror_wall":
                val.Formula = '=IF(TRIM($N$4)="","OSB 7/16",$N$4)'
                grey(val)
                ws.Range(f"AD{r + 1}:AH{r + 1}").Merge()
                ws.Range(f"AD{r + 1}").Value = note
            elif name == "_mirror_lid":
                val.Formula = '=IF(TRIM($N$5)="","OSB 7/16",$N$5)'
                grey(val)
                ws.Range(f"AD{r + 1}:AH{r + 1}").Merge()
                ws.Range(f"AD{r + 1}").Value = note
            else:
                val.Interior.Color = INPUT_FILL
                val.Font.Bold = True
                val.Locked = False
                add_dv(val, lst)
                try:
                    wb.Names(name).Delete()
                except Exception:
                    pass
                wb.Names.Add(name, f"='{DES}'!$AF${r}")
                ws.Range(f"AD{r + 1}:AH{r + 1}").Merge()
                ws.Range(f"AD{r + 1}").Value = note
            ws.Range(f"AD{r + 1}").Font.Size = 7
            ws.Range(f"AD{r + 1}").Font.Italic = True
            ws.Range(f"AD{r + 1}").Font.Color = SLATE
            r += 2

        run_macro(xl, "ApplyOptionDropdowns")

        # Stock Lumber new rows (after existing 4x6 @ 144 = row 30)
        sl = wb.Worksheets("Stock Lumber")
        r0 = 31
        for i, (prof, ln, act, sup, notes) in enumerate(STOCK_LUMBER):
            r = r0 + i
            sl.Cells(r, 1).Value = prof
            sl.Cells(r, 2).Value = ln
            sl.Cells(r, 3).Value = act
            sl.Cells(r, 4).Value = sup
            sl.Cells(r, 5).Value = notes
            sl.Cells(r, 6).Value = None
            sl.Cells(r, 7).Value = None
            sl.Cells(r, 8).Value = None
        # Drop alias sheet rows (ClearContents, not Delete: purchase formulas are row-indexed).
        ss = wb.Worksheets("Stock Sheets")
        for r in range(5, 55):
            alias = str(ss.Cells(r, 1).Value or "").replace(" ", "").lower()
            if alias in ("ply1/2", "ply3/4"):
                ss.Range(ss.Cells(r, 1), ss.Cells(r, 7)).ClearContents()

        # Purchase Summary TBD
        ps = wb.Worksheets("Purchase Summary")
        for r in range(40, 140):
            ps.Cells(r, 6).Formula = (
                f"=IF(OR('Stock Lumber'!A{r - 35}=\"\",'Stock Lumber'!A{r - 35}=0),\"\","
                f"IF(N('Stock Lumber'!F{r - 35})<=0,\"TBD\",'Stock Lumber'!F{r - 35}))"
            )
            ps.Cells(r, 7).Formula = (
                f'=IF(OR(A{r}="",D{r}=0),"",IF(OR(F{r}="TBD",F{r}=""),"TBD",D{r}*F{r}))'
            )
        for r in range(160, 210):
            ps.Cells(r, 6).Formula = (
                f"=IF(OR('Stock Sheets'!A{r - 155}=\"\",'Stock Sheets'!G{r - 155}=\"\"),\"\","
                f"IF(N('Stock Sheets'!G{r - 155})<=0,\"TBD\",'Stock Sheets'!G{r - 155}))"
            )
            ps.Cells(r, 7).Formula = (
                f'=IF(OR(A{r}="",D{r}=0),"",IF(OR(F{r}="TBD",F{r}=""),"TBD",D{r}*F{r}))'
            )
        ps.Range("A6").Formula = (
            '=IF(COUNTIF(G40:G139,"TBD")+COUNTIF(G160:G209,"TBD")=0,"",'
            '"excludes "&COUNTIF(G40:G139,"TBD")+COUNTIF(G160:G209,"TBD")&" TBD items")'
        )
        ps.Range("G5").Formula = '=SUMIF($G$40:$G$139,"<>TBD",$G$40:$G$139)'
        ps.Range("G26").Formula = '=SUMIF($G$160:$G$209,"<>TBD",$G$160:$G$209)'

        run_macro(xl, "ApplyRevVWorkbookFixes")

        # Reference crate inputs
        ws.Range("K2").Value = 56.125
        ws.Range("M2").Value = 31.125
        ws.Range("K3").Value = 33
        ws.Range("M3").Value = 0
        for addr in ("AF64", "AF66", "AF68", "AF70", "AF74", "AF78", "AF80"):
            ws.Range(addr).Value = ""

        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        run_macro(xl, "SetupTravelerPrint")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()

        t10 = str(ws.Range("T10").Value)
        pcs = (ws.Range("C6").Value or 0) + (ws.Range("P6").Value or 0)
        print("P10:", ws.Range("P10").Value, "| pieces:", pcs)
        print("T10:", t10[:200])
        assert pcs == 44, (ws.Range("C6").Value, ws.Range("P6").Value)
        assert t10.startswith("Geometry OK"), t10[:200]


if __name__ == "__main__":
    main()
