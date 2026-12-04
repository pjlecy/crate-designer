"""Inspect lumber Profile dropdown (data validation) across revs."""
from pathlib import Path

import win32com.client as win32

ROOT = Path(__file__).resolve().parents[2]
FILES = [
    "_archive/old_revisions/Lumber_Efficiency_Designer_Calculator_RevQ.xlsm",
    "_archive/old_revs/Lumber_Efficiency_Designer_Calculator_RevR.xlsm",
]


def inspect(path: Path) -> None:
    print("====", path.name)
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass
    wb = excel.Workbooks.Open(str(path.resolve()))
    try:
        ws = wb.Worksheets("Designer Calculator")
        # header row
        for r in range(10, 15):
            print(f"  header R{r}:", [ws.Cells(r, c).Value for c in range(1, 6)])

        for addr in ["C13", "C14", "C22", "C42", "N4", "N5", "K5", "K6", "K7", "O4"]:
            cell = ws.Range(addr)
            try:
                v = cell.Validation
                print(
                    f"  {addr}: Type={v.Type} Formula1={v.Formula1!r} "
                    f"IMEMode={getattr(v, 'IMEMode', None)}"
                )
            except Exception as ex:
                print(f"  {addr}: NO DV ({ex})")

        # Circles / count validations via SpecialCells? iterate known BOM
        print("  --- names with list/prof ---")
        for n in wb.Names:
            nm = str(n.Name)
            low = nm.lower()
            if any(k in low for k in ("prof", "lumber", "list", "stock", "panel", "mat")):
                try:
                    print(f"  {nm} -> {n.RefersTo}")
                except Exception:
                    print(f"  {nm}")

        # Look for Lists sheet
        print("  sheets:", [s.Name for s in wb.Worksheets])
    finally:
        wb.Close(False)
        excel.Quit()


def main() -> None:
    for name in FILES:
        p = ROOT / name
        if p.exists():
            inspect(p)
        else:
            print("missing", name)


if __name__ == "__main__":
    main()
