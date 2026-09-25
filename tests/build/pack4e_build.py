"""Pack 4 E1/E2 (workbook side):
E1  Designer AC13:AC42 (hidden) = the stock plan the Designer's mixed packing used for a "Mixed" profile
    ("144|96" = board 1 is 144 in, board 2 is 96 in). The Cut List takes board k's stock from that plan instead of
    its own MIN(stock >= cut) fallback, so both always pack with the same per-profile stock.
E2  Lines longer than the longest active stock are listed as EXCEEDS rows at the end of the Cut List and counted in
    G3:H3 instead of being dropped silently.
Usage: python pack4e_build.py <RevS.xlsm>"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import edit_workbook, run_macro, set_module_code  # noqa: E402
from pack4_build import MODULES, VBA  # noqa: E402

DES = "Designer Calculator"
SL = "'Stock Lumber'!"
MX = f"MAXIFS({SL}$B$5:$B$103,{SL}$A$5:$A$103,TRIM(C),{SL}$C$5:$C$103,\"Yes\")"

PLAN_TAIL = (",plan,REDUCE(HSTACK(0,\"\"),sorted,LAMBDA(acc,cut,LET(rem,INDEX(acc,1,1),p,INDEX(acc,1,2),need,cut+kerf,"
             "IF(AND(p<>\"\",rem>=need),HSTACK(rem-need,p),LET(ns,IFERROR(MIN(FILTER(cands,(cands>=cut)*(cands>0))),\"\"),"
             "IF(OR(ns=\"\",ns=0),acc,HSTACK(ns-cut,IF(p=\"\",\"\"&ns,p&\"|\"&ns)))))))),INDEX(plan,1,2)))")


def plan_formula(g13: str) -> str:
    a = g13.index("LET(prof,TRIM($C13)")
    b = g13.index(",maxCut,")
    return '=IF($G13<>"Mixed","",' + g13[a:b] + PLAN_TAIL


def cut_list_formula(f: str) -> str:
    old_stock = "IFERROR(--INDEX(TEXTSPLIT(plan,\"|\"),1,newNo),0)"
    if old_stock in f:
        return f.replace(old_stock, "IFERROR(--TEXTBEFORE(TEXTAFTER(\"|\"&plan&\"|\",\"|\",newNo),\"|\"),0)")
    if "EXCEEDS" in f:
        return f
    old_mask = f"mask,(L=\"OK\")*(TRIM(C)<>\"\")*(ISNUMBER(D))*(D>0)*(ISNUMBER(E))*(E>0)*(ROUND(E,0)=E)*({MX}>=IF(ISNUMBER(D),D,0)),"
    assert old_mask in f, "Cut List mask not found"
    new_head = ("AC,'Designer Calculator'!$AC$13:$AC$42,\n"
                f"mx,{MX},\n"
                "valid,(TRIM(C)<>\"\")*(ISNUMBER(D))*(D>0)*(ISNUMBER(E))*(E>0)*(ROUND(E,0)=E),\n"
                "over,valid*(mx<IF(ISNUMBER(D),D,0)),\n"
                "mask,(L=\"OK\")*valid*(mx>=IF(ISNUMBER(D),D,0)),\n"
                "boards,")
    f = f.replace(old_mask, new_head, 1)

    pref = "prefs,MAP(FILTER(C,mask),LAMBDA(p,IFERROR(INDEX(FILTER(G,(TRIM(C)=TRIM(p))*(G<>\"pooled\")*(G<>\"\")),1),\"\"))),"
    assert pref in f, "prefs not found"
    f = f.replace(pref, pref + "\nplans,MAP(FILTER(C,mask),LAMBDA(p,IFERROR(INDEX(FILTER(AC,(TRIM(C)=TRIM(p))*(AC<>\"\")),1),\"\"))),", 1)
    ppref = "pPref,MAP(SEQUENCE(n),LAMBDA(i,INDEX(prefs,MATCH(TRUE,cum>=i,0)))),"
    assert ppref in f
    f = f.replace(ppref, ppref + "\npPlan,MAP(SEQUENCE(n),LAMBDA(i,INDEX(plans,MATCH(TRUE,cum>=i,0)))),", 1)
    spref = "sPref,INDEX(pPref,ord),"
    assert spref in f
    f = f.replace(spref, spref + "\nsPlan,INDEX(pPlan,ord),", 1)

    a = f.index("stock,IF(ISNUMBER(pref),pref,IFERROR(MIN(FILTER(")
    b = f.index("row,IF(OR(NOT(same),prevRem=0,need>prevRem),")
    f = f[:a] + ("plan,INDEX(sPlan,i),\nnewNo,IF(same,prevB+1,1),\n"
                 "stock,IF(ISNUMBER(pref),pref,IFERROR(--TEXTBEFORE(TEXTAFTER(\"|\"&plan&\"|\",\"|\",newNo),\"|\"),0)),\n") + f[b:]
    f = f.replace("HSTACK(IF(same,prevB+1,1),IF(stock=0,0,stock-cut),stock,prof),",
                  "HSTACK(newNo,IF(stock=0,0,stock-cut),stock,prof),", 1)

    ex = ("exRows,IF(SUM(over)=0,\"\",LET(oi,FILTER(SEQUENCE(30),over),HSTACK(MAP(oi,LAMBDA(i,\"EXCEEDS\")),"
          "MAP(oi,LAMBDA(i,IF(INDEX(mx,i)=0,\"no active stock for this profile\","
          "\"exceeds stock, splice or longer stock (longest \"&INDEX(mx,i)&\" in)\"))),"
          "INDEX(C,oi),INDEX(Bdesc,oi),INDEX(D,oi),oi,INDEX(E,oi),MAP(oi,LAMBDA(i,\"\"))))),\n"
          "IF(SUM(over)=0,boards,IF(SUM(mask)=0,exRows,VSTACK(boards,exRows))))")
    assert f.rstrip().endswith(")")
    return f.rstrip()[:-1] + ",\n" + ex


J_OLD = "sumCuts,SUM(FILTER($D$13:$D$42*$E$13:$E$42,mask)),sumQty,SUM(FILTER($E$13:$E$42,mask)),"
J_NEW = "fitP,FILTER(sorted,sorted<=MAX(cands),0),sumCuts,SUM(fitP),sumQty,SUM(--(fitP>0)),"


def fix_remnant(ws) -> None:
    """J13:J42: the remnant subtracted every cut, also pieces longer than any stock that the packing skipped
    (they are on the Cut List as EXCEEDS), so waste went negative. Count only the pieces that were packed."""
    f = ws.Range("J13").Formula2
    if J_NEW in f:
        return
    assert f.count(J_OLD) == 1, "J13 remnant formula not recognised"
    ws.Range("J13:J42").Formula2 = f.replace(J_OLD, J_NEW)
    assert J_NEW in ws.Range("J42").Formula2 and "$C42" in ws.Range("J42").Formula2


def main() -> None:
    target = Path(sys.argv[1])
    with edit_workbook(target, need_vbom=True, tag="pre-pack4e") as (xl, wb):
        for name, fn in MODULES:
            set_module_code(wb, name, (VBA / fn).read_text(encoding="utf-8"))
        ws = wb.Worksheets(DES)
        ws.Unprotect("")
        cl = wb.Worksheets("Cut List")
        prot = cl.ProtectContents
        cl.Unprotect("")

        fix_remnant(ws)
        ws.Range("AC12").Value = "Stock plan (Mixed)"
        ws.Range("AC13:AC42").Formula2 = plan_formula(ws.Range("G13").Formula2)
        ws.Range("AC13:AC42").Locked = True

        f = cut_list_formula(cl.Range("A6").Formula2)
        cl.Range("A6").Formula2 = f
        assert "EXCEEDS" in cl.Range("A6").Formula2, "Cut List formula not accepted"
        cl.Range("G3").Value = "Exceeds stock"
        cl.Range("H3").Formula2 = '=IFERROR(SUM(--(INDEX(A6#,0,1)="EXCEEDS")),0)'
        if prot:
            cl.Protect("", False, True, True)

        run_macro(xl, "SetTestInputOverrides", "")
        run_macro(xl, "GenerateCrate", True)
        run_macro(xl, "SetupTravelerPrint")
        run_macro(xl, "ProtectDesignerSheet")
        xl.CalculateFull()
        boards = sum(1 for r in cl.Range("A6:A400").Value if r[0] == "BOARD")
        print("Cut List boards:", boards, "| E6:", ws.Range("E6").Value, "| H3:", cl.Range("H3").Value,
              "| AC13:", ws.Range("AC13").Value, "| G13:", ws.Range("G13").Value)
        assert boards == 15 == ws.Range("E6").Value, (boards, ws.Range("E6").Value)
        assert cl.Range("H3").Value == 0


if __name__ == "__main__":
    main()
