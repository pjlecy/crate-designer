"""Pack 1 (CURSOR_FIX_PACK_RevS.md) workbook edits: #4 Cut List stock, #5 kerf validation,
#6 waste %, #7 panel nest kerf. Usage: python pack1_build.py <RevS.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import edit_workbook, run_macro, set_module_code  # noqa: E402

VBA = HERE / "vba"
DES = "Designer Calculator"

OLD_PREFS = "prefs,FILTER(G,mask),"
NEW_PREFS = ('prefs,MAP(FILTER(C,mask),LAMBDA(p,IFERROR(INDEX(FILTER(G,'
             '(TRIM(C)=TRIM(p))*(G<>"pooled")*(G<>"")),1),""))),')


def fix_cut_list(wb) -> None:
    cl = wb.Worksheets("Cut List")
    f = cl.Range("A6").Formula2
    if NEW_PREFS in f:
        print("A6 already fixed")
        return
    assert f.count(OLD_PREFS) == 1, "Cut List!A6 prefs segment not found exactly once"
    cl.Range("A6").Formula2 = f.replace(OLD_PREFS, NEW_PREFS)


def fix_kerf_dv(ws) -> None:
    v = ws.Range("D3").Validation
    v.Delete()
    v.Add(Type=2, AlertStyle=1, Operator=1, Formula1="0", Formula2="0.5")
    v.IgnoreBlank = False
    v.InputTitle = "Saw kerf (in)"
    v.InputMessage = "Blade kerf in inches, 0 to 0.5 (typical 0.125)."
    v.ErrorTitle = "Kerf out of range"
    v.ErrorMessage = "Enter a kerf from 0 to 0.5 inches (e.g. 0.125)."
    v.ShowInput = True
    v.ShowError = True


def fix_waste(ws) -> None:
    for r in range(13, 43):
        c = ws.Range(f"K{r}")
        f = c.Formula2
        if f"$AB{r}" in f:
            continue
        assert f.count(f"$R{r}") == 2, f"K{r}: expected two $R{r} refs"
        c.Formula2 = f.replace(f"$R{r}", f"$AB{r}")


def board_rows(wb) -> int:
    cl = wb.Worksheets("Cut List")
    vals = cl.Range("A6:A2000").Value
    return sum(1 for (v,) in vals if v == "BOARD")


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pre-pack1") as (xl, wb):
        set_module_code(wb, "PanelTools", (VBA / "PanelTools.bas").read_text(encoding="utf-8"))
        ws = wb.Worksheets(DES)
        ws.Unprotect("")
        fix_cut_list(wb)
        fix_kerf_dv(ws)
        fix_waste(ws)
        xl.CalculateFull()
        run_macro(xl, "RefreshPanelNest")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()

        status = str(ws.Range("P7").Value)
        assert status.startswith("Nest OK"), f"nest status: {status}"
        e6 = ws.Range("E6").Value
        boards = board_rows(wb)
        assert boards == e6, f"Cut List boards {boards} != E6 {e6}"
        print(f"E6={e6} CutList boards={boards} K13={ws.Range('K13').Text} T6={ws.Range('T6').Value}")


if __name__ == "__main__":
    main()
