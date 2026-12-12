"""Pure-Python static and regression checks (no Excel or SolidWorks required).

Run: python tests/test_static_checks.py
"""
from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
VBA_DIRS = (ROOT / "vba", ROOT / "sw_macros")
FAILS: list[str] = []


def check(label: str, ok: bool, detail: str = "") -> None:
    if ok:
        print(f"ok    {label}")
    else:
        FAILS.append(f"{label}: {detail}")
        print(f"FAIL  {label}: {detail}")


def vba_files() -> list[Path]:
    out: list[Path] = []
    for d in VBA_DIRS:
        if d.exists():
            out.extend(sorted(p for p in d.iterdir() if p.suffix.lower() in (".bas", ".cls")))
    return out


def rd(rel: str) -> str:
    return (ROOT / rel).read_text(encoding="utf-8")


def main() -> int:
    # 1. Generated SWDirectBuild.bas matches sw_macros/ExportCrateWeldment.bas
    r = subprocess.run(
        [sys.executable, str(ROOT / "tests" / "build" / "make_sw_excel_module.py"), "check"],
        capture_output=True,
        text=True,
        cwd=str(ROOT),
    )
    check("SWDirectBuild.bas up to date", r.returncode == 0, (r.stdout or r.stderr).strip())

    # 2. Every .bas / .cls declares Option Explicit and contains pure ASCII only
    files = vba_files()
    check("VBA source files found", len(files) >= 20, f"found {len(files)}")

    missing_opt_exp: list[str] = []
    non_ascii: list[str] = []
    av_hits: list[str] = []
    av_pat = re.compile(r'WScript|ADODB|RegRead|RegWrite|\bShell\(|CreateObject\("(?!Scripting)', re.I)

    for p in files:
        rel = str(p.relative_to(ROOT))
        text = p.read_text(encoding="utf-8")
        if not re.search(r"^\s*Option\s+Explicit\b", text, re.M | re.I):
            missing_opt_exp.append(rel)
        for lineno, line in enumerate(text.splitlines(), 1):
            if any(ord(ch) > 127 for ch in line):
                non_ascii.append(f"{rel}:{lineno}")
        for m in av_pat.finditer(text):
            av_hits.append(f"{rel}:{m.group(0)}")

    check("all VBA files have Option Explicit", not missing_opt_exp, ", ".join(missing_opt_exp))
    check("all VBA files are pure ASCII (no raw UTF-8 mojibake)", not non_ascii, ", ".join(non_ascii[:10]))
    check("AV-safe VBA (no WScript/ADODB/RegRead/Shell/non-Scripting CreateObject)", not av_hits, ", ".join(av_hits[:10]))

    # 3. Regression checks for review fixes
    jt = rd("vba/JobTools.bas")
    co = rd("vba/CrateOptions.bas")
    sw = rd("vba/SWExport.bas")
    mac = rd("sw_macros/ExportCrateWeldment.bas")
    sh1 = rd("vba/Sheet1.cls")
    cl = rd("vba/CrateLog.bas")
    ui = rd("vba/UIHelpers.bas")
    sn = rd("vba/StockNest.bas")

    m_wb = re.search(r"Private Sub WriteBinary\b.*?End Sub", jt, re.S)
    check("WriteBinary truncates/deletes existing file before binary write",
          bool(m_wb and "DeleteFile" in m_wb.group(0)))
    check("LoadJobFromFile refreshes Stock Plan in Rev AD+",
          "RefreshPanelNest" in jt and "If LayoutRevAtLeastAD() Then RefreshStockPlan" in jt)

    check("RevWSetBlankHint closes quote after defaultTxt",
          '""blank = " & defaultTxt & ""","""")"' in co)

    check("ExportCrateWeldment PARTIAL requires builtMembers > 0 and weldFeat",
          "builtMembers > 0 And Not weldFeat Is Nothing And saveRet" in mac)
    check("ExportCrateWeldment preserves SaveAs4 errors across Save3",
          "save4Errors = errors" in mac and 'SaveAs4 returned False (errors=" & save4Errors' in mac)

    check("SWExport WriteNotchRows checks skid Y-range overlap for spliced skids",
          "nyMid >= yLo - 0.001 And nyMid <= yHi + 0.001" in sw)
    check("SWExport WritePlacementCsv logs errors instead of silent Resume Next",
          "On Error GoTo CsvFail" in sw and "gLastCsvWriteOk" in sw)

    check("Sheet1.cls marks geometry stale on AF82 and AH84:AH93",
          "AF62:AH82" in sh1 and "AH84:AH93" in sh1)
    check("CrateLog OpenCrateLog initializes gLogPath before LogTail",
          "gLogPath = p" in cl)
    check("UIHelpers CheckExcelVersion probes LAMBDA/REDUCE",
          "REDUCE(0,{1},LAMBDA" in ui)
    check("StockNest RemainingUpper accounts for kerf when hasPrev is True",
          "hasPrev As Boolean" in sn and "If hasPrev Then kerfs = pieces Else kerfs = pieces - 1" in sn)
    check("StockNest has no invalid first-dimension ReDim Preserve on 2D array",
          not re.search(r"ReDim Preserve pcs\([^)]*,", sn))

    print(f"\nFAILS: {len(FAILS)}")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main())
