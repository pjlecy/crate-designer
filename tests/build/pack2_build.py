"""Pack 2 (CURSOR_FIX_PACK_RevS_geometry.md) edits: frame placement / outside dims (#2),
top headers + deck direction (#3), orientation / lay-down (#10).
Usage: python pack2_build.py <RevS.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import edit_workbook, run_macro, set_module_code  # noqa: E402

VBA = HERE / "vba"
DES = "Designer Calculator"
XL_PASTE_FORMATS = -4122

M7 = ('=IF(OR(N(K2)<=0,N(M2)<=0),"",TEXT(N(K2)+2*N(M3),"0.00")&" x "&TEXT(N(M2)+2*N(M3),"0.00")'
      '&IF(N(K3)>0," x "&TEXT(N(K3)+IF(ISNUMBER(K11),K11,N(M3))+N(M11),"0.00"),"")'
      '&IF(AND(N(K3)>0,UPPER(TRIM(M10))="YES")," (as entered)",""))')
G10 = '=IF(N(K3)<=0,TEXT(N(K2)+2*N(M3),"0.00")&" x "&TEXT(N(M2)+2*N(M3),"0.00")&" (pallet)",M7)'


def copy_format(xl, ws, src: str, dst: str) -> None:
    ws.Range(src).Copy()
    ws.Range(dst).PasteSpecial(XL_PASTE_FORMATS)
    xl.CutCopyMode = False


def add_decimal_dv(rng, lo: str, hi: str, title: str, msg: str) -> None:
    v = rng.Validation
    v.Delete()
    v.Add(Type=2, AlertStyle=1, Operator=1, Formula1=lo, Formula2=hi)
    v.IgnoreBlank = True
    v.InputTitle = title[:32]
    v.InputMessage = msg[:255]
    v.ErrorTitle = title[:32]
    v.ErrorMessage = f"Enter a number from {lo} to {hi}."


def setup_cells(xl, ws) -> None:
    ws.Range("J1").Value = "PRODUCT SIZE -> GENERATE"
    ws.Range("J2").Value = "Product length (in)"
    ws.Range("L2").Value = "Product width (in)"
    ws.Range("J3").Value = "Product height (0=pallet)"
    ws.Range("L7").Value = "Clear inside"

    ws.Range("L11:M11").ClearContents()
    ws.Range("L11:M11").Validation.Delete()
    for src, dst in (("J2", "J10:J11"), ("K2", "K10:K11"), ("L2", "L10:L11"), ("M2", "M10:M11")):
        copy_format(xl, ws, src, dst)
    ws.Range("J10").Value = "Max top header spacing (in)"
    ws.Range("K10").ClearContents()
    ws.Range("L10").Value = "Allow lay-down / any orient."
    ws.Range("M10").Value = "No"
    ws.Range("J11").Value = "Top gap (in) blank = air gap"
    ws.Range("K11").ClearContents()
    ws.Range("L11").Value = "Bottom cushion gap (in) 0=off"
    ws.Range("M11").Value = 0
    ws.Range("J10:J11").WrapText = True
    ws.Range("L10:L11").WrapText = True
    for c in ("J10:J11", "L10:L11"):
        ws.Range(c).Font.Size = 8

    add_decimal_dv(ws.Range("K10"), "1", "240", "Max top header spacing",
                   "Shop standard: maximum on-center spacing of headers under the top deck and under the lid. "
                   "Blank = only end headers (a warning shows until this is filled in).")
    add_decimal_dv(ws.Range("K11"), "0", "24", "Top gap", "Clearance above the product. Blank = same as the side air gap (M3).")
    add_decimal_dv(ws.Range("M11"), "0", "24", "Bottom cushion gap",
                   "Cushioning under the product (in). 0 = no cushion; clear height = product + top gap.")
    v = ws.Range("M10").Validation
    v.Delete()
    v.Add(3, 1, 1, "No,Yes")
    v.InCellDropdown = True
    v.InputTitle = "Allow lay-down"
    v.InputMessage = "No = keep L/W/H as entered (H up). Yes = the smallest dimension may be turned vertical (warns when it does)."

    ws.Range("N10").Value = "Outside L x W x H"
    ws.Range("N11").Value = "Clear inside L x W x H"
    for c in ("N10:O10", "N11:O11"):
        ws.Range(c).Merge()
        ws.Range(c).Font.Size = 8
        ws.Range(c).Font.Bold = True
        ws.Range(c).WrapText = True
    ws.Range("P10:S11").NumberFormat = "0.00"
    ws.Range("P10:P11").NumberFormat = "@"
    ws.Range("P10:P11").Font.Bold = True
    ws.Range("T10:AA11").Merge()
    ws.Range("T10").WrapText = True
    ws.Range("T10").Font.Size = 8
    ws.Range("T10").VerticalAlignment = -4160  # xlTop
    ws.Range("M7").Formula2 = M7
    ws.Range("G10").Formula2 = G10


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pre-pack2") as (xl, wb):
        for name, fn in (("SWExport", "SWExport.bas"), ("CrateLayout", "CrateLayout.bas"),
                         ("UIHelpers", "UIHelpers.bas"), ("Sheet1", "Sheet1.cls")):
            set_module_code(wb, name, (VBA / fn).read_text(encoding="utf-8"))
        ws = wb.Worksheets(DES)
        ws.Unprotect("")
        setup_cells(xl, ws)
        ws.Range("AI2").Value = "SILENT"
        run_macro(xl, "GenerateCrateFromSize")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()

        ws.Unprotect("")
        assert str(ws.Range("P7").Value).startswith("Nest OK"), ws.Range("P7").Value
        assert (ws.Range("Q11").Value, ws.Range("R11").Value) == (48, 40), (ws.Range("Q11").Value, ws.Range("R11").Value)
        assert "blank" in str(ws.Range("T10").Value), ws.Range("T10").Value
        print("outside", ws.Range("P10").Value, "| clear", ws.Range("P11").Value)
        print("warn", ws.Range("T10").Value)
        run_macro(xl, "ProtectDesignerSheet")


if __name__ == "__main__":
    main()
