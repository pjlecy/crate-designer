"""Before/after acceptance checks for pack 2 (geometry). Temp copies only, never saved.
Usage: python pack2_verify.py label=path [label=path ...]"""
from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from crate_checks import DES, placement_geometry, read_placement  # noqa: E402
from xl_safe import excel_app, run_macro  # noqa: E402

BASE = {"K2": 48, "M2": 40, "K3": 36, "M3": 0, "K4": "4x4", "M4": 3, "K5": "2x6", "M5": None, "K6": "(none)",
        "K7": "(none)", "N4": "Plywood 3/4", "N5": "Plywood 1/2", "K10": None, "M10": "No", "K11": None, "M11": 0}
CASES = [
    ("48x40x36 gap 0", {}),
    ("48x40x36 gap 2", {"M3": 2}),
    ("24x24x60 lay-down off", {"K2": 24, "M2": 24, "K3": 60}),
    ("24x24x60 lay-down on", {"K2": 24, "M2": 24, "K3": 60, "M10": "Yes"}),
    ("40x60x30 (W>L)", {"K2": 40, "M2": 60, "K3": 30}),
    ("96x48x48 max hdr 24", {"K2": 96, "M2": 48, "K3": 48, "K10": 24}),
    ("100x40x30 OSB floor, no deck, hdr 30", {"K2": 100, "M2": 40, "K3": 30, "K5": "(none)", "K7": "OSB 23/32", "K10": 30}),
    ("48x40 pallet", {"K3": 0}),
]


def run_case(xl, wb, csv_path: Path, inputs: dict) -> dict:
    ws = wb.Worksheets(DES)
    ws.Unprotect("")
    vals = dict(BASE, **inputs)
    for addr, v in vals.items():
        ws.Range(addr).Value = "" if v is None else v
    try:
        run_macro(xl, "GenerateCrate", True)  # Rev S and later: explicit silent parameter
    except TimeoutError:
        raise
    except Exception:
        ws.Range("AI2").Value = "SILENT"  # Rev R: silent flag cell
        run_macro(xl, "GenerateCrateFromSize")
    xl.Calculate()
    ws.Unprotect("")
    out = {
        "sheet clear": tuple(ws.Range(a).Value for a in ("Q11", "R11", "S11")),
        "sheet outside": tuple(ws.Range(a).Value for a in ("Q10", "R10", "S10")),
        "warnings": ws.Range("T10").Value,
        "BOM": [(ws.Range(f"B{r}").Value, ws.Range(f"D{r}").Value, ws.Range(f"E{r}").Value)
                for r in range(13, 43) if ws.Range(f"B{r}").Value],
        "panels": [(ws.Range(f"O{r}").Value, ws.Range(f"Q{r}").Value, ws.Range(f"R{r}").Value)
                   for r in range(13, 43) if ws.Range(f"O{r}").Value],
    }
    out.update(placement_geometry(read_placement(csv_path)))
    return out


def fmt(v) -> str:
    if isinstance(v, float):
        return f"{v:g}"
    if isinstance(v, tuple):
        return " x ".join(fmt(x) for x in v)
    return str(v)


def main() -> None:
    results: dict[str, dict] = {}
    with excel_app() as xl:
        for arg in sys.argv[1:]:
            label, path = arg.split("=", 1)
            tmpdir = Path(tempfile.mkdtemp())
            tmp = tmpdir / Path(path).name
            shutil.copy2(path, tmp)
            wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
            try:
                results[label] = {name: run_case(xl, wb, tmpdir / "Exports" / "sw_placement.csv", inp) for name, inp in CASES}
            finally:
                wb.Close(False)
    keys = ["clear_L", "clear_W", "clear_H", "sheet clear", "sheet outside", "outside", "intrusions",
            "deck_min_supports", "zero_size_rows", "warnings"]
    lines = ["# Pack 2 verification (measured from each copy's Exports\\sw_placement.csv)", ""]
    for name, _ in CASES:
        lines += [f"## {name}", "", "| Check | " + " | ".join(results) + " |", "|---|" + "---|" * len(results)]
        for k in keys:
            lines.append(f"| {k} | " + " | ".join(fmt(results[l][name].get(k)) for l in results) + " |")
        for l in results:
            lines.append(f"\n{l} BOM: " + "; ".join(f"{d} {fmt(c)}x{q}" for d, c, q in results[l][name]["BOM"]))
            lines.append(f"{l} panels: " + "; ".join(f"{d} {fmt(w)}x{fmt(h)}" for d, w, h in results[l][name]["panels"]))
        lines.append("")
    text = "\n".join(lines) + "\n"
    (HERE / "pack2_report.md").write_text(text, encoding="utf-8")
    sys.stdout.reconfigure(encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
