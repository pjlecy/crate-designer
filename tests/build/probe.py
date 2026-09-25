"""Read-only probe of a few Designer cells (validation, hidden columns, print setup)."""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from crate_checks import DES, dv_summary  # noqa: E402
from xl_safe import ROOT, open_readonly  # noqa: E402


def main() -> None:
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "Lumber_Efficiency_Designer_Calculator_RevS.xlsm"
    with open_readonly(path) as (xl, wb):
        ws = wb.Worksheets(DES)
        for a in ("AE9", "AE10", "D3", "K4", "K5", "K6", "K7", "N4", "N5", "M10", "K10", "AE5", "AE7"):
            print(a, repr(ws.Range(a).Value), dv_summary(ws.Range(a)))
        for c in ("Y", "Z", "AA", "AB", "AC", "AD", "AI", "AJ", "AO"):
            col = ws.Columns(c)
            print("col", c, "hidden", col.Hidden, "width", col.ColumnWidth)
        for a in ("AD10", "AH11", "AD22", "B13", "O13"):
            r = ws.Range(a)
            print(a, "locked", r.Locked, "fill", r.Interior.Color, "merge", r.MergeCells)
        print("protected", ws.ProtectContents)
        print("Designer print", ws.PageSetup.PrintArea)
        print("Layout print", wb.Worksheets("Layout").PageSetup.PrintArea)
        lay = wb.Worksheets("Layout")
        bottoms = [s.BottomRightCell.Address for s in lay.Shapes][:3]
        print("layout shapes", lay.Shapes.Count, bottoms)
        nd = [s for s in ws.Shapes if s.Name.startswith("NestDiag")]
        print("nest diag shapes", len(nd), max((s.BottomRightCell.Row for s in nd), default=0))


if __name__ == "__main__":
    main()
