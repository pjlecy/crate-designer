"""Read-only debug of the Cut List board state on a temp copy: manual BOM lines, then the REDUCE state.
Usage: python cutlist_debug.py <xlsm> "desc,prof,cut,qty;..." """
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from xl_safe import excel_app, run_macro  # noqa: E402

src = sys.argv[1]
lines = [tuple(x.split(",")) for x in sys.argv[2].split(";")]
d = Path(tempfile.mkdtemp())
p = d / "t.xlsm"
shutil.copy2(src, p)
with excel_app() as xl:
    wb = xl.Workbooks.Open(str(p))
    ws = wb.Worksheets("Designer Calculator")
    ws.Unprotect("")
    xl.EnableEvents = False
    run_macro(xl, "ClearDesignerBOMSilent")
    for i, (a, b, c, q) in enumerate(lines):
        ws.Range(f"B{13 + i}:E{13 + i}").Value = (a, b, float(c), int(q))
    xl.CalculateFull()
    print("G", ws.Range("G13:G16").Value, "AC", ws.Range("AC13:AC16").Value)
    cl = wb.Worksheets("Cut List")
    cl.Unprotect("")
    f = cl.Range("A6").Formula2
    j = f.index("boards,")
    head = f[:j]
    inner = f[j + len("boards,"):]
    body = inner[inner.index("LET("):]
    body = body[:body.index("boardNo,CHOOSECOLS(state,1),")] + "HSTACK(sPlan,sPref,state))"
    cl.Range("Z1").Formula2 = '=LET(p,"144|96",--INDEX(TEXTSPLIT(p,"|"),1,2))'
    cl.Range("Z3").Formula2 = head + "x," + body + ",x)"
    xl.CalculateFull()
    print("Z1", cl.Range("Z1").Value)
    for r in cl.Range("Z3:AE8").Value:
        print(r)
    wb.Close(False)
