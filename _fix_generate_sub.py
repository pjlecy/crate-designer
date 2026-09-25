"""Replace GenerateCrateFromSize in workbook from review UIHelpers.bas."""
from pathlib import Path

import win32com.client as win32

ROOT = Path(r"c:\Users\fp6016aa\Documents\crate designer")
DST = ROOT / "Lumber_Efficiency_Designer_Calculator_RevR.xlsm"


def extract_sub(text: str, name: str) -> str:
    start = text.find(f"Public Sub {name}")
    if start < 0:
        raise RuntimeError(f"missing {name}")
    # find matching End Sub at procedure scope (first End Sub after start that closes it)
    # naive: next "Public Sub" / "Private Sub" / "Public Function" after start
    rest = text[start:]
    lines = rest.splitlines(keepends=True)
    out = [lines[0]]
    for line in lines[1:]:
        if line.startswith("Public Sub ") or line.startswith("Private Sub ") or line.startswith(
            "Public Function "
        ) or line.startswith("Private Function "):
            break
        out.append(line)
    # ensure ends with End Sub
    body = "".join(out)
    if "End Sub" not in body[-80:]:
        # include through End Sub
        end = rest.find("\nEnd Sub")
        if end < 0:
            raise RuntimeError("no End Sub")
        body = rest[: end + len("\nEnd Sub") + 1]
    return body if body.endswith("\n") else body + "\n"


def replace_sub(cm, name: str, new_code: str) -> None:
    text = cm.Lines(1, cm.CountOfLines)
    start = None
    end = None
    lines = text.splitlines()
    for i, line in enumerate(lines, start=1):
        if line.startswith(f"Public Sub {name}") or line.startswith(f"Private Sub {name}"):
            start = i
        elif start is not None and end is None and line.strip() == "End Sub":
            end = i
            break
    if start is None or end is None:
        raise RuntimeError(f"could not bound {name}: {start} {end}")
    cm.DeleteLines(start, end - start + 1)
    cm.InsertLines(start, new_code)
    print(f"replaced {name} lines {start}-{end}")


def main() -> None:
    review = (ROOT / "_review_vba" / "UIHelpers.bas").read_text(encoding="utf-8")
    # Move Dim postInset to procedure header in review content before extract
    if "Dim postInset As Double" in review:
        review2 = review.replace(
            """    If Not palletOnly Then
        Dim postInset As Double
        Dim railCut As Double, stileCut As Double
        Dim sideDiagCut As Double, endDiagCut As Double
        postInset = 1.5
""",
            """    If Not palletOnly Then
        postInset = 1.5
""",
        )
        # add dims near other Dim in Generate
        needle = "    Dim hasBotDeck As Boolean\n"
        insert = (
            "    Dim hasBotDeck As Boolean\n"
            "    Dim postInset As Double\n"
            "    Dim railCut As Double, stileCut As Double\n"
            "    Dim sideDiagCut As Double, endDiagCut As Double\n"
        )
        if "Dim postInset As Double" not in review2.split("Public Sub GenerateCrateFromSize")[1][:800]:
            review2 = review2.replace(needle, insert, 1)
        review = review2
        (ROOT / "_review_vba" / "UIHelpers.bas").write_text(review, encoding="utf-8")

    gen = extract_sub(review, "GenerateCrateFromSize")
    print("extract has header", "Bottom header" in gen, "diag", "Side diagonal" in gen, "MsgBox", "MsgBox(modeMsg" in gen)
    print("extract has Dim postInset at top area", "Dim postInset" in gen[:1200])

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass

    wb = excel.Workbooks.Open(str(DST.resolve()))
    try:
        cm = wb.VBProject.VBComponents("UIHelpers").CodeModule
        replace_sub(cm, "GenerateCrateFromSize", gen)

        ws = wb.Worksheets("Designer Calculator")
        try:
            ws.Unprotect("")
        except Exception:
            pass
        ws.Range("AI2").Value = "SILENT"
        ws.Range("K2").Value = 48
        ws.Range("M2").Value = 40
        ws.Range("K3").Value = 36
        ws.Range("K5").Value = "2x6"
        ws.Range("M5").Value = None
        ws.Range("K6").Value = "(none)"

        print("Generate...")
        excel.Run("GenerateCrateFromSize")
        print("done")

        for r in range(13, 28):
            b = ws.Range(f"B{r}").Value
            if not b:
                break
            print(" ", b, ws.Range(f"D{r}").Value, ws.Range(f"E{r}").Value)

        n = excel.Run("SWExportMemberCount")
        print("members", n)
        assert n >= 35

        sw = wb.Worksheets("SW Export")
        last = int(sw.Cells(sw.Rows.Count, 1).End(-4162).Row)
        hz = sz = None
        diags = 0
        for r in range(2, last + 1):
            g = str(sw.Cells(r, 2).Value or "")
            if g == "BottomEnd":
                hz = float(sw.Cells(r, 7).Value)
            if g == "Stringer" and sz is None:
                sz = float(sw.Cells(r, 7).Value)
            if g in ("SideDiag", "EndDiag"):
                diags += 1
        print("z", sz, hz, "diags", diags)
        assert hz > sz + 0.5 and diags == 4

        ws.Range("K3").Value = 0
        excel.Run("GenerateCrateFromSize")
        print("pallet", excel.Run("SWExportMemberCount"))

        wb.Save()
        print("ALL OK")
    finally:
        wb.Close(True)
        excel.Quit()


if __name__ == "__main__":
    main()
