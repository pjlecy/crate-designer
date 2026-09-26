"""Pure-Python checks for Rev W (fix pack 8 section 5 + test infrastructure). No Excel and no SolidWorks.

Run: python tests/test_revw_checks.py
"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))

from sw_macro_port import exp_groups, load_members, norm_key  # noqa: E402

FAILS: list[str] = []


def check(label: str, ok: bool, detail: str = "") -> None:
    if ok:
        print(f"ok  {label}")
    else:
        FAILS.append(f"{label}: {detail}")
        print(f"FAIL  {label}: {detail}")


def main() -> int:
    macro = (ROOT / "sw_macros" / "ExportCrateWeldment.bas").read_text(encoding="utf-8")
    check("DesignerRoot checks LOCALAPPDATA crate_root.txt",
               'Environ$("LOCALAPPDATA") & "\\CrateDesigner\\crate_root.txt"' in macro)
    check("macro defines ApplyNotchedCutKeys", "Sub ApplyNotchedCutKeys" in macro)
    check("ApplyNotchCuts calls ApplyNotchedCutKeys after a successful cut",
          "ApplyNotchedCutKeys notchFor" in macro)
    check("CreateBodyFromBox3 keeps CVar array args",
          "CreateBodyFromBox3(CVar(bd))" in macro and "CreateTransform(CVar(arr))" in macro)

    partial = load_members(HERE / "fixtures" / "partial_notched_skid.csv")
    groups = exp_groups(partial, skip_notch=True)
    plain = f"{norm_key('4x4')}|43.875"
    notched = f"{norm_key('4x4')}|43.875|notched 2@9x1.5"
    check("partial notching splits plain and notched skids into two groups",
          groups.get(plain) == 1 and groups.get(notched) == 2,
          str(sorted(groups.items())))
    check("partial notching group count matches (no merge)",
          len(groups) == 3 and groups[notched] + groups[plain] == 3,
          str(groups))

    u5 = load_members(HERE / "fixtures" / "u5_notched_4x4.csv")
    u5_groups = exp_groups(u5, skip_notch=True)
    skid_key = f"{norm_key('4x4')}|43.875|notched 2@9x1.5"
    check("all-notched skids share one notched cut key", u5_groups.get(skid_key) == 3, str(u5_groups.get(skid_key)))

    xl_safe = (ROOT / "tests" / "xl_safe.py").read_text(encoding="utf-8")
    check("xl_safe protects RevU and RevV", "revu.xlsm" in xl_safe and "revv.xlsm" in xl_safe)
    check("xl_safe run_macro does not taskkill Excel", "taskkill" not in xl_safe.lower())

    revw_build = (ROOT / "tests" / "build" / "revw_build.py").read_text(encoding="utf-8")
    check("revw_build calls ApplyRevWWorkbookFixes", "ApplyRevWWorkbookFixes" in revw_build)
    check("revw_build asserts 44 pieces and Geometry OK",
          "pcs == 44" in revw_build and 'startswith("Geometry OK")' in revw_build)
    check("revw_build activates Designer A1 and blanks P8 before save",
          'Range("A1").Select()' in revw_build and 'Range("P8").Value = ""' in revw_build)

    harness = (ROOT / "tests" / "run_crate_tests.py").read_text(encoding="utf-8")
    check("harness default workbook is RevW", "RevW.xlsm" in harness and "DEFAULT_WB" in harness)
    check("harness uses _archive/old_revs for RevT/RevU paths", "old_revs" in harness)
    check("harness defines revw_fixes_case", "def revw_fixes_case" in harness)
    check("harness defines revw_harness_case", "def revw_harness_case" in harness)

    opts = (ROOT / "vba" / "CrateOptions.bas").read_text(encoding="utf-8")
    check("ApplyRevWWorkbookFixes is in CrateOptions.bas", "ApplyRevWWorkbookFixes" in opts)

    tw = (ROOT / "vba" / "ThisWorkbook.cls").read_text(encoding="utf-8")
    check("Workbook_BeforeSave blanks P8", "Workbook_BeforeSave" in tw and 'Range("P8").Value = ""' in tw)

    if FAILS:
        print(f"\n{len(FAILS)} Rev W FAIL")
        return 1
    print("\nall Rev W checks passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
