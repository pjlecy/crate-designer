"""Find where Profile dropdowns still work; inspect StockProfiles."""
from pathlib import Path

import win32com.client as win32

ROOT = Path(r"c:\Users\fp6016aa\Documents\crate designer")
CANDIDATES = sorted(ROOT.glob("Lumber_Efficiency_Designer_Calculator_Rev*.xlsm")) + sorted(
    ROOT.glob("Lumber_Efficiency_Designer_Calculator_Rev*.xlsx")
)


def check(path: Path) -> None:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass
    try:
        wb = excel.Workbooks.Open(str(path.resolve()), ReadOnly=True)
    except Exception as ex:
        print(path.name, "OPEN FAIL", ex)
        excel.Quit()
        return
    try:
        names = [s.Name for s in wb.Worksheets]
        if "Designer Calculator" not in names:
            print(path.name, "no Designer Calculator")
            return
        ws = wb.Worksheets("Designer Calculator")
        has = False
        formula = None
        try:
            v = ws.Range("C13").Validation
            has = True
            formula = v.Formula1
        except Exception:
            has = False
        # StockProfiles
        stock_z = None
        if "Stock Lumber" in names:
            st = wb.Worksheets("Stock Lumber")
            stock_z = [st.Range(f"Z{r}").Value for r in range(4, 12)]
        # stringer dropdown cell
        k4 = None
        try:
            k4 = ws.Range("K4").Validation.Formula1
        except Exception:
            k4 = "NO"
        print(f"{path.name}: C13_DV={has} Formula1={formula!r} K4={k4!r} StockZ={stock_z}")
    finally:
        wb.Close(False)
        excel.Quit()


def main() -> None:
    for p in CANDIDATES:
        check(p)


if __name__ == "__main__":
    main()
