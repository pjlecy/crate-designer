"""Run one Generate on a TEMP copy with given inputs and test-only INPUT overrides; print BOM, T10,
hardware and SW export rows. Never touches the real workbook.
Usage: python scenario_probe.py <RevS.xlsm> "K2=150;M2=40;K3=40;K10=24" "ScabLenFactor=4;SpliceKeepOut=6" """
from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import excel_app, run_macro  # noqa: E402


def parse(spec: str) -> list[tuple[str, str]]:
    return [tuple(p.split("=", 1)) for p in spec.split(";") if "=" in p]


def main() -> None:
    src = Path(sys.argv[1]).resolve()
    cells = parse(sys.argv[2]) if len(sys.argv) > 2 else []
    ovr = sys.argv[3] if len(sys.argv) > 3 else ""
    tmp = Path(tempfile.mkdtemp()) / src.name
    shutil.copy2(src, tmp)
    with excel_app(need_vbom=False) as xl:
        wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
        try:
            ws = wb.Worksheets("Designer Calculator")
            ws.Unprotect("")
            xl.EnableEvents = False
            for a, v in cells:
                ws.Range(a).Value = None if v == "" else (float(v) if v.replace(".", "", 1).isdigit() else v)
            xl.EnableEvents = True
            run_macro(xl, "SetTestInputOverrides", ovr)
            run_macro(xl, "GenerateCrate", True, timeout=120)
            xl.CalculateFull()
            print("T10:", ws.Range("T10").Value)
            print("E6:", ws.Range("E6").Value, "P10:", ws.Range("P10").Value)
            for r in range(13, 43):
                if ws.Cells(r, 2).Value:
                    print("  L", r, [ws.Cells(r, c).Value for c in range(2, 7)], "G", ws.Cells(r, 7).Value, "I", ws.Cells(r, 9).Value,
                          "L", ws.Cells(r, 12).Value)
            for r in range(13, 43):
                if ws.Cells(r, 15).Value:
                    print("  P", r, [ws.Cells(r, c).Value for c in range(15, 21)])
            for r in range(27, 33):
                if ws.Cells(r, 30).Value:
                    print("  H", r, ws.Cells(r, 30).Value, ws.Cells(r, 32).Value, ws.Cells(r, 33).Value)
            sw = wb.Worksheets("SW Export")
            last = sw.Cells(sw.Rows.Count, 1).End(-4162).Row
            groups: dict[str, int] = {}
            for r in range(2, last + 1):
                g = sw.Cells(r, 2).Value
                if g:
                    groups[g] = groups.get(g, 0) + 1
                if sw.Cells(r, 16).Value or "-v" in sys.argv:
                    print("  SW", [sw.Cells(r, c).Value for c in (1, 2, 3, 5, 6, 7, 8, 9, 10, 11, 16)])
            print("SW groups:", groups, "total", sum(groups.values()))
            cl = wb.Worksheets("Cut List")
            print("Cut List hdr:", [cl.Cells(3, c).Value for c in range(1, 9)])
        finally:
            wb.Close(False)
    print("temp copy left in place:", tmp)


if __name__ == "__main__":
    main()
