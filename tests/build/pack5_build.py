"""Pack 5: house-style crate generator (Peter's reference crate) in RevT.
- pushes every vba/ module (HouseStyle is new),
- adds the HOUSE STYLE INPUTS block (Designer AD34:AH58, named cells),
- retires the old stringer / deck / floor-sheet / header-spacing inputs (K4:K7, M4:M6, K10) and the
  superseded pack 4 shop cells (AH14 ground clearance, AH15 base nail spacing, AH23 laminated layer):
  grey, locked, relabelled; K4:M7 now show the house-style counts written by Generate,
- wall / lid material default to OSB 7/16, AppRev = "Rev T",
- inputs set to the reference crate (56.125 x 31.125 x 33) and Generate run so the saved file shows it.
Usage: python pack5_build.py <RevT.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import ROOT, edit_workbook, run_macro, set_module_code  # noqa: E402

DES = "Designer Calculator"
REV = "Rev T"
HEAD_FILL = 0x483824      # RGB(36,56,72), same as the other Designer section bands
INPUT_FILL = 0xE4F5FC     # RGB(252,245,228) input cream
GREY_FILL = 0xF4EFEC      # RGB(236,239,244) retired / output
SLATE = 0x8B7464          # RGB(100,116,139)
WHITE = 0xFFFFFF

REF = " - reference value, confirm"
# name, label, default, DV (type 2 decimal / 3 list, f1, f2) or None
HOUSE = [
    ("SkidBuild", "Skid build (2-ply 2x6 = 3.0 in, 3-ply 2x6 = 4.5, 4x6 flat = 3.5)", "2-ply 2x6",
     (3, "2-ply 2x6,3-ply 2x6,4x6 flat", None)),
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
]
HEAD_ROW = 34
FIRST = 35

RETIRED_SHOP = {
    "AH14": "RETIRED (pack 5): ground clearance - side sheathing sits on the skids",
    "AH15": "RETIRED (pack 5): base nail spacing - see fastener spacing AH56",
    "AH23": "RETIRED (pack 5): laminated skid layer - skids are 2x6 plies",
}
# Old input -> house-style output shown in its place (label cell, label text)
OUTPUTS = [("J4", "Skids (house style)"), ("L4", "Fork gap (in)"), ("J5", "Stringers (2x6 flat)"),
           ("L5", "Deck boards (2x6)"), ("J6", "Deck gap (in)"), ("L6", "Skid height (in)"), ("J7", "Weight tier")]
OUTPUT_CELLS = ["K4", "M4", "K5", "M5", "K6", "M6", "K7"]
E10_NOTE = ("House style (pack 5): enter the product L x W x H (+ gaps); Generate sizes skids, stringers, deck, "
            "walls and lid from the clear size. K4:M7 show the counts. Limits and options: HOUSE STYLE INPUTS AD34:AH58.")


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
    cell.ClearContents()
    cell.Interior.Color = GREY_FILL
    cell.Font.Color = SLATE
    cell.Font.Bold = True
    cell.Locked = True


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pre-pack5") as (xl, wb):
        for m in sorted((ROOT / "vba").iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
        ws = wb.Worksheets(DES)
        ws.Unprotect("")

        wb.Names("AppRev").RefersTo = f'="{REV}"'

        # Retired inputs K4:K7, M4:M6 become locked outputs; K10 retired.
        for addr in OUTPUT_CELLS:
            grey(ws.Range(addr))
        for addr, text in OUTPUTS:
            ws.Range(addr).Value = text
        # Sizes are 1/16 in values (56.125, fork gap 21.75): the old 0 / 0.00 formats rounded them on screen.
        for addr in ["K2", "M2", "K3", "M3", "K11", "M11", "Q10:S11"] + OUTPUT_CELLS:
            ws.Range(addr).NumberFormat = "General"
        grey(ws.Range("K10"))
        ws.Range("J10").Value = "RETIRED (pack 5): top header spacing"
        ws.Range("J10").Font.Color = SLATE
        ws.Range("E10").Value = E10_NOTE

        for addr, text in RETIRED_SHOP.items():
            grey(ws.Range(addr))
            ws.Range("AD" + addr[2:]).Value = text
        ws.Range("AD24").Value = ("Blank = not set: Generate shows a warning in T10 and the rule is not applied. "
                                  "RETIRED rows are ignored (names kept for old jobs).")

        blk = ws.Range(f"AD{HEAD_ROW}:AH{FIRST + len(HOUSE)}")
        blk.UnMerge()
        blk.Validation.Delete()
        blk.Clear()
        names = {n for n, *_ in HOUSE}
        for i in range(wb.Names.Count, 0, -1):
            if wb.Names(i).Name in names:
                wb.Names(i).Delete()
        band(ws, f"AD{HEAD_ROW}:AH{HEAD_ROW}", "HOUSE STYLE INPUTS (pack 5) - spans pre-filled with the reference values, confirm")
        for k, (name, label, default, dv) in enumerate(HOUSE):
            r = FIRST + k
            lab = ws.Range(f"AD{r}:AG{r}")
            lab.Merge()
            lab.Value = label
            lab.Font.Size = 8
            lab.Font.Color = SLATE
            lab.HorizontalAlignment = -4152
            lab.ShrinkToFit = True
            cell = ws.Range(f"AH{r}")
            cell.Interior.Color = INPUT_FILL
            cell.Font.Bold = True
            cell.Locked = False
            cell.Borders.LineStyle = 1
            cell.Borders.Color = 0xC0C0C0
            if dv is not None:
                t, f1, f2 = dv
                if t == 3:
                    cell.Validation.Add(3, 1, 1, f1)
                else:
                    cell.Validation.Add(2, 1, 1, f1, f2)
                cell.Validation.IgnoreBlank = True
                cell.Validation.InputTitle = "House style"
                cell.Validation.InputMessage = ("Reference value pre-filled: confirm or replace." if REF in label
                                                else "Blank = not set: Generate shows a note or warning.")
            if default is not None:
                cell.Value = default
            wb.Names.Add(name, f"='{DES}'!$AH${r}")
        note = ws.Range(f"AD{FIRST + len(HOUSE)}:AH{FIRST + len(HOUSE)}")
        note.Merge()
        note.Value = ("Span limits are required (reference crate values until the shop sets its own). "
                      "Other blanks = not checked / no line, shown as a NOTE or WARNING in T10.")
        note.Font.Size = 7
        note.Font.Italic = True
        note.Font.Color = SLATE

        ws.Range("N4").Value = "OSB 7/16"
        ws.Range("N5").Value = "OSB 7/16"
        ws.Range("K2").Value = 56.125
        ws.Range("M2").Value = 31.125
        ws.Range("K3").Value = 33
        ws.Range("M3").Value = 0

        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        run_macro(xl, "SetupTravelerPrint")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()

        t10 = str(ws.Range("T10").Value)
        print("P10:", ws.Range("P10").Value, "| P11:", ws.Range("P11").Value)
        print("K4..K7:", [ws.Range(a).Value for a in OUTPUT_CELLS])
        print("A6/C6/E6:", ws.Range("A6").Value, ws.Range("C6").Value, ws.Range("E6").Value, "| O6/P6/T6:",
              ws.Range("O6").Value, ws.Range("P6").Value, ws.Range("T6").Value, "| P7:", ws.Range("P7").Value)
        for r in range(13, 43):
            if ws.Cells(r, 2).Value:
                print("  L", r, [ws.Cells(r, c).Value for c in range(2, 7)], ws.Cells(r, 12).Value)
        for r in range(13, 43):
            if ws.Cells(r, 15).Value:
                print("  P", r, [ws.Cells(r, c).Value for c in range(15, 21)])
        print("T10:", t10)
        assert ws.Range("Q10").Value == 60 and ws.Range("R10").Value == 35 and abs(ws.Range("S10").Value - 40.9375) < 1e-9, \
            ws.Range("P10").Value
        assert ws.Range("C6").Value + ws.Range("P6").Value == 44, (ws.Range("C6").Value, ws.Range("P6").Value)
        assert t10.startswith("Geometry OK"), t10[:200]


if __name__ == "__main__":
    main()
