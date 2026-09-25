"""Before/after measurements for pack 1. Opens temp COPIES only, never saves.
Usage: python pack1_verify.py label=path [label=path ...]"""
from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from crate_checks import (DES, cut_list_boards, dv_summary, error_cells, fmt_boards,  # noqa: E402
                          panel_nest, purchase_boards, total)
from xl_safe import excel_app, run_macro  # noqa: E402

EDGE_CASES = {
    "shelf 24x30+24x20 on 48x96": [("Edge A", "Plywood 3/4", 24, 30, 2), ("Edge B", "Plywood 3/4", 24, 20, 2)],
    "grid 24x24 x4 on 48x96": [("Edge G", "Plywood 3/4", 24, 24, 4)],
    "mixed 47.9x20 + 23.9x10": [("Wide", "Plywood 3/4", 47.9, 20, 2), ("Half", "Plywood 3/4", 23.9, 10, 4)],
}


def measure(xl, wb) -> dict:
    ws = wb.Worksheets(DES)
    ps = wb.Worksheets("Purchase Summary")
    cl = wb.Worksheets("Cut List")
    cb = cut_list_boards(wb)
    pb = purchase_boards(wb)
    return {
        "E6": ws.Range("E6").Value, "CutList F3": cl.Range("F3").Value, "Purchase C5": ps.Range("C5").Value,
        "Cut List BOARD rows": total(cb), "Cut List stock": fmt_boards(cb), "Purchase stock": fmt_boards(pb),
        "stock match": cb == pb,
        "K13": ws.Range("K13").Text, "J13": ws.Range("J13").Value, "AB13": ws.Range("AB13").Value,
        "D3 validation": dv_summary(ws.Range("D3")),
        "T6 sheets": ws.Range("T6").Value, "nest": panel_nest(wb),
        "errors": error_cells(wb, 5),
    }


def edge_tests(xl, wb) -> dict:
    ws = wb.Worksheets(DES)
    ws.Unprotect("")
    res = {}
    for name, rows in EDGE_CASES.items():
        xl.EnableEvents = False
        ws.Range("O13:T42").ClearContents()
        for i, (d, m, w, h, q) in enumerate(rows):
            r = 13 + i
            ws.Range(f"O{r}").Value = d
            ws.Range(f"P{r}").Value = m
            ws.Range(f"Q{r}").Value = w
            ws.Range(f"R{r}").Value = h
            ws.Range(f"S{r}").Value = q
        xl.EnableEvents = True
        run_macro(xl, "RefreshPanelNest")
        xl.Calculate()
        ws.Unprotect("")
        res[name] = {"T6": ws.Range("T6").Value, **panel_nest(wb)}
    return res


def main() -> None:
    lines = ["# Pack 1 verification", ""]
    results = {}
    with excel_app(need_vbom=False) as xl:
        for arg in sys.argv[1:]:
            label, path = arg.split("=", 1)
            tmp = Path(tempfile.mkdtemp()) / Path(path).name
            shutil.copy2(path, tmp)
            wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
            try:
                xl.CalculateFull()
                m = measure(xl, wb)
                m["edge"] = edge_tests(xl, wb)
                results[label] = m
            finally:
                wb.Close(False)
    labels = list(results)
    keys = [k for k in results[labels[0]] if k != "edge"]
    lines.append("| Check | " + " | ".join(labels) + " |")
    lines.append("|---|" + "---|" * len(labels))
    for k in keys:
        lines.append(f"| {k} | " + " | ".join(str(results[l][k]) for l in labels) + " |")
    for case in EDGE_CASES:
        lines.append(f"| kerf edge: {case} | " + " | ".join(str(results[l]["edge"][case]) for l in labels) + " |")
    text = "\n".join(lines) + "\n"
    (HERE / "pack1_report.md").write_text(text, encoding="utf-8")
    sys.stdout.reconfigure(encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
