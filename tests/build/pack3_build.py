"""Pack 3 (CURSOR_FIX_PACK_RevS_pack3.md) sections A and B workbook edits.
Usage: python pack3_build.py <RevS.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import edit_workbook, run_macro, set_module_code  # noqa: E402

VBA = HERE / "vba"
DES = "Designer Calculator"
XL_PASTE_FORMATS = -4122
MODULES = [("SWExport", "SWExport.bas"), ("CrateLayout", "CrateLayout.bas"), ("PanelTools", "PanelTools.bas"),
           ("SWBomImport", "SWBomImport.bas"), ("UIHelpers", "UIHelpers.bas"), ("JobTools", "JobTools.bas"),
           ("Sheet1", "Sheet1.cls"), ("ThisWorkbook", "ThisWorkbook.cls")]

JOB_FIELDS = [("AE2", "Job #", "JobNo"), ("AE3", "Customer", "JobCustomer"), ("AE4", "Product description", "JobProduct"),
              ("AE5", "Date", "JobDate"), ("AE6", "Designed by", "JobDesigner"), ("AE7", "Product weight (lb)", "JobWeight")]

TITLE = '="Crate Designer Calculator - Rev S"&IF(JobNo="",""," | Job "&JobNo&IF(JobCustomer="",""," - "&JobCustomer))'
PRICE_LINE = (
    "=LET(ld,LumberPriceDate,sd,SheetPriceDate,mc,N('Stock Lumber'!$F$3)+N('Stock Sheets'!$F$3),"
    'msg,TEXTJOIN(" | ",TRUE,'
    'IF(OR(ld="",sd=""),"price date not set on Stock Lumber / Stock Sheets",""),'
    'IF(AND(ISNUMBER(ld),TODAY()-N(ld)>90),"lumber prices are over 90 days old",""),'
    'IF(AND(ISNUMBER(sd),TODAY()-N(sd)>90),"sheet prices are over 90 days old",""),'
    'IF(mc>0,mc&" active stock item(s) have no price (TBD)","")),'
    'IF(msg="","Stock profiles & lengths live on the Stock Lumber sheet. Prices are current.","PRICE WARNING: "&msg))'
)


def status_formula(date_cell: str) -> str:
    return (f'=IF({date_cell}="","Enter the price date (prices are ballpark until then)",'
            f'IF(TODAY()-N({date_cell})>90,"Prices are "&TEXT(TODAY()-N({date_cell}),"0")&" days old - update them",'
            f'"Prices current ("&TEXT(TODAY()-N({date_cell}),"0")&" days old)"))')


def copy_format(xl, ws, src: str, dst: str) -> None:
    ws.Range(src).Copy()
    ws.Range(dst).PasteSpecial(XL_PASTE_FORMATS)
    xl.CutCopyMode = False


def add_dv(rng, typ: int, lo: str, hi: str, title: str, msg: str, err: str) -> None:
    v = rng.Validation
    v.Delete()
    v.Add(typ, 1, 1, lo, hi)
    v.IgnoreBlank = True
    v.InputTitle = title[:32]
    v.InputMessage = msg[:255]
    v.ErrorTitle = title[:32]
    v.ErrorMessage = err[:255]


def add_list_dv(rng, items: str, title: str, msg: str) -> None:
    v = rng.Validation
    v.Delete()
    v.Add(3, 1, 1, items)
    v.InCellDropdown = True
    v.InputTitle = title[:32]
    v.InputMessage = msg[:255]


def set_name(wb, name: str, refers: str) -> None:
    try:
        wb.Names(name).Delete()
    except Exception:
        pass
    wb.Names.Add(Name=name, RefersTo=refers)


def designer(xl, wb, ws) -> None:
    ws.Range("AI2").ClearContents()  # A1: leftover SILENT flag

    # Job header in the dead AD1:AH8 block (B2)
    ws.Range("AD1:AH8").UnMerge()
    ws.Range("AD1:AH8").Clear()
    ws.Columns("AD").ColumnWidth = 18
    ws.Range("AE:AH").ColumnWidth = 9
    copy_format(xl, ws, "J1", "AD1:AH1")
    ws.Range("AD1:AH1").Merge()
    ws.Range("AD1").Value = "JOB HEADER (printed on every page)"
    for addr, label, name in JOB_FIELDS:
        r = addr[2:]
        copy_format(xl, ws, "J2", f"AD{r}")
        copy_format(xl, ws, "K2", f"AE{r}:AH{r}")
        ws.Range(f"AE{r}:AH{r}").Merge()
        ws.Range(f"AD{r}").Value = label
        ws.Range(f"AE{r}:AH{r}").Locked = False
        ws.Range(f"AE{r}").HorizontalAlignment = -4131  # left
        ws.Range(f"AE{r}").NumberFormat = "@"
        set_name(wb, name, f"='{DES}'!${addr[:2]}${r}")
    ws.Range("AE5").NumberFormat = "yyyy-mm-dd"
    ws.Range("AE7").NumberFormat = "#,##0"
    add_dv(ws.Range("AE5"), 4, "=DATE(2000,1,1)", "=DATE(2100,12,31)", "Job date", "Date of this design (yyyy-mm-dd).",
           "Enter a date such as 2026-09-25.")
    add_dv(ws.Range("AE7"), 2, "0", "20000", "Product weight", "Product weight in pounds (0 to 20,000).",
           "Enter the product weight in pounds, from 0 to 20,000.")

    # Buttons under the job header: Save job / Load job / Print traveler
    for nm in ("btnSaveJob", "btnLoadJob", "btnPrintTraveler"):
        try:
            ws.Shapes(nm).Delete()
        except Exception:
            pass
    left, top = ws.Range("AD8").Left, ws.Range("AD8").Top + 1
    width = ws.Range("AD8:AH8").Width
    h = ws.Range("AD8").Height - 2
    tmpl = ws.Shapes("btnCutList")
    w = (width - 8) / 3
    for i, (nm, text, macro) in enumerate((("btnSaveJob", "Save job", "SaveJob"), ("btnLoadJob", "Load job", "LoadJob"),
                                          ("btnPrintTraveler", "Print traveler", "PrintTraveler"))):
        dup = tmpl.Duplicate()
        shp = ws.Shapes(dup.Name)
        shp.Name = nm
        shp.Left, shp.Top, shp.Width, shp.Height = left + i * (w + 4), top, w, h
        shp.TextFrame.Characters().Text = text
        shp.OnAction = f"'{wb.Name}'!{macro}"

    # Import units cell (A4) replaces the stale Rev P note in E3:I3
    ws.Range("E3:I3").UnMerge()
    ws.Range("E3:I3").ClearContents()
    ws.Range("E3:F3").Merge()
    ws.Range("E3").Value = "SW import units"
    ws.Range("E3").HorizontalAlignment = -4152  # right
    ws.Range("E3").Font.Bold = True
    copy_format(xl, ws, "D3", "G3")
    ws.Range("G3").NumberFormat = "@"
    ws.Range("G3").Value = "in"
    ws.Range("G3").Locked = False
    add_list_dv(ws.Range("G3"), "in,mm", "SW import units",
                "Units of a SolidWorks BOM that has no unit column or mm/in suffix. Default in.")
    ws.Range("H3:I3").Merge()
    ws.Range("H3").Value = "used when the BOM has no unit column / suffix"
    ws.Range("H3").Font.Size = 8
    ws.Range("H3").Font.Italic = True
    set_name(wb, "ImportUnits", f"='{DES}'!$G$3")

    # B1 input validation
    add_dv(ws.Range("K2"), 2, "0.01", "480", "Product length", "Product length in inches (more than 0, up to 480).",
           "Product length must be a number more than 0 and up to 480 in.")
    add_dv(ws.Range("M2"), 2, "0.01", "480", "Product width", "Product width in inches (more than 0, up to 480).",
           "Product width must be a number more than 0 and up to 480 in.")
    add_dv(ws.Range("K3"), 2, "0", "240", "Product height", "Product height in inches, 0 = pallet only (up to 240).",
           "Product height must be a number from 0 (pallet) to 240 in.")
    add_dv(ws.Range("M3"), 2, "0", "24", "Air gap per side", "Clearance on each side of the product, 0 to 24 in.",
           "Air gap must be a number from 0 to 24 in.")
    add_dv(ws.Range("M4"), 1, "2", "20", "Stringer qty", "Number of skids, 2 to 20.", "Stringer qty must be a whole number from 2 to 20.")
    for a, t in (("M5", "Top deck qty"), ("M6", "Bottom deck qty")):
        add_dv(ws.Range(a), 1, "1", "100", t, "Blank = automatic; otherwise 1 to 100 boards.",
               f"{t} must be blank or a whole number from 1 to 100.")

    set_name(wb, "LumberPriceDate", "='Stock Lumber'!$J$3")
    set_name(wb, "SheetPriceDate", "='Stock Sheets'!$J$3")
    ws.Range("A1").Formula2 = TITLE
    ws.Range("A4").Formula2 = PRICE_LINE
    fc = ws.Range("A4").FormatConditions
    fc.Delete()
    c = fc.Add(2, 1, '=LEFT($A$4,5)="PRICE"')
    c.Font.Color = 0x1B1B99  # RGB(153,27,27)
    c.Font.Bold = True


def stock_tables(xl, wb) -> None:
    sl = wb.Worksheets("Stock Lumber")
    have = {(str(sl.Cells(r, 1).Value), sl.Cells(r, 2).Value) for r in range(5, 105)}
    r = 5
    while sl.Cells(r, 1).Value not in (None, ""):
        r += 1
    for length in (96, 120, 144):
        if ("4x6", float(length)) in have:
            continue
        sl.Range(f"A{r - 1}:F{r - 1}").Copy()
        sl.Range(f"A{r}:F{r}").PasteSpecial(XL_PASTE_FORMATS)
        xl.CutCopyMode = False
        sl.Range(f"A{r}:F{r}").Value = ("4x6", length, "Yes", "TBD", "price TBD - enter unit cost", None)
        r += 1
    copy_format(xl, sl, "F4", "G4:H4")
    sl.Range("G4").Value = "Grade"
    sl.Range("H4").Value = "ISPM-15 heat treated"
    copy_format(xl, sl, "D5:D104", "G5:H104")
    add_list_dv(sl.Range("H5:H104"), "Yes,No", "ISPM-15", "Yes = heat treated and stamped (needed for export crates).")
    sl.Columns("G").ColumnWidth = 12
    sl.Columns("H").ColumnWidth = 12
    sl.PageSetup.PrintArea = "$A$4:$H$104"

    ss = wb.Worksheets("Stock Sheets")
    have = {str(ss.Cells(r, 1).Value) for r in range(5, 55)}
    r = 5
    while ss.Cells(r, 1).Value not in (None, ""):
        r += 1
    for mat in ("Plywood 1/4", "Plywood 3/8", "Plywood 5/8", "OSB 1/2"):
        if mat in have:
            continue
        ss.Range(f"A{r - 1}:G{r - 1}").Copy()
        ss.Range(f"A{r}:G{r}").PasteSpecial(XL_PASTE_FORMATS)
        xl.CutCopyMode = False
        ss.Range(f"A{r}:G{r}").Value = (mat, 48, 96, "Yes", "TBD", "price TBD - enter unit cost", None)
        r += 1

    for sh in (sl, ss):
        copy_format(xl, sh, "A3", "I3")
        sh.Range("I3").Value = "Prices as of"
        copy_format(xl, sh, "B5", "J3")
        sh.Range("J3").ClearContents()
        sh.Range("J3").NumberFormat = "yyyy-mm-dd"
        sh.Range("J3").Interior.Color = 0xE4F5FC  # RGB(252,245,228) input
        add_dv(sh.Range("J3"), 4, "=DATE(2000,1,1)", "=DATE(2100,12,31)", "Price date",
               "Date these unit costs were last checked. A warning shows after 90 days.", "Enter a date such as 2026-09-25.")
        sh.Range("K3").Formula = status_formula("$J$3")
        sh.Range("K3").Font.Italic = True
        sh.Columns("I").ColumnWidth = max(sh.Columns("I").ColumnWidth, 12)
        sh.Columns("J").ColumnWidth = max(sh.Columns("J").ColumnWidth, 11)


def purchase(xl, wb) -> None:
    ps = wb.Worksheets("Purchase Summary")
    for r in (8, 39):
        copy_format(xl, ps, f"I{r}", f"J{r}:K{r}")
        ps.Range(f"J{r}").Value = "Grade"
        ps.Range(f"K{r}").Value = "ISPM-15 HT"
    copy_format(xl, ps, "I40:I139", "J40:K139")
    ps.Range("J40:J139").Formula = "=IF($A40=\"\",\"\",IF('Stock Lumber'!G5=\"\",\"\",'Stock Lumber'!G5))"
    ps.Range("K40:K139").Formula = "=IF($A40=\"\",\"\",IF('Stock Lumber'!H5=\"\",\"\",'Stock Lumber'!H5))"
    f = ps.Range("A9").Formula2
    if "A40:I139" in f:
        ps.Range("A9").Formula2 = f.replace("A40:I139", "A40:K139")
    ps.Columns("J").ColumnWidth = max(ps.Columns("J").ColumnWidth, 10)
    ps.Columns("K").ColumnWidth = max(ps.Columns("K").ColumnWidth, 10)
    ps.Range("A3").Formula = f"=IF(LEFT('{DES}'!A4,5)=\"PRICE\",'{DES}'!A4,\"\")"
    ps.Range("A3").Font.Color = 0x1B1B99
    ps.Range("A3").Font.Bold = True


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pre-pack3") as (xl, wb):
        for name, fn in MODULES:
            set_module_code(wb, name, (VBA / fn).read_text(encoding="utf-8"))
        ws = wb.Worksheets(DES)
        ws.Unprotect("")
        stock_tables(xl, wb)
        designer(xl, wb, ws)
        purchase(xl, wb)

        cl = wb.Worksheets("Cut List")
        last = cl.Cells(cl.Rows.Count, 10).End(-4162).Row
        if last > 500:
            cl.Range(f"J501:S{last}").Clear()  # A2: stale 197-sheet OSB job
        wb.Worksheets("Layout").Range("A1").Value = "CRATE / PALLET LAYOUT — preview, verify in SolidWorks"

        run_macro(xl, "GenerateCrate", True)
        run_macro(xl, "SetupTravelerPrint")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()

        ws.Unprotect("")
        assert ws.Range("AI2").Value in (None, ""), ws.Range("AI2").Value
        assert str(ws.Range("P7").Value).startswith("Nest OK"), ws.Range("P7").Value
        assert (ws.Range("Q11").Value, ws.Range("R11").Value) == (48, 40)
        assert cl.Range("M3").Formula == "='Designer Calculator'!P6", cl.Range("M3").Formula
        assert cl.Cells(cl.Rows.Count, 10).End(-4162).Row < 100
        assert wb.Worksheets("Layout").Range("B3").Value.startswith("OK — preview"), wb.Worksheets("Layout").Range("B3").Value
        run_macro(xl, "ShowViewLumber")
        assert ws.Columns("AJ").Hidden and not ws.Columns("AD").Hidden
        run_macro(xl, "ShowViewBoth")
        assert not ws.Columns("AJ").Hidden
        print("A1:", ws.Range("A1").Text)
        print("A4:", ws.Range("A4").Text)
        print("T10:", ws.Range("T10").Value)
        print("Purchase A9 head:", [wb.Worksheets("Purchase Summary").Cells(8, c).Value for c in range(1, 12)])
        run_macro(xl, "ProtectDesignerSheet")


if __name__ == "__main__":
    main()
