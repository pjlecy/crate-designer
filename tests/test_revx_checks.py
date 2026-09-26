"""Pure-Python checks for Rev X (fix pack 9 section 5). No Excel and no SolidWorks.

Run: python tests/test_revx_checks.py
"""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))

FAILS: list[str] = []


def check(label: str, ok: bool, detail: str = "") -> None:
    if ok:
        print(f"ok  {label}")
    else:
        FAILS.append(f"{label}: {detail}")
        print(f"FAIL  {label}: {detail}")


def main() -> int:
    xl_safe = (ROOT / "tests" / "xl_safe.py").read_text(encoding="utf-8")
    check("xl_safe protects RevW", "revw.xlsm" in xl_safe)
    check("xl_safe protects RevU and RevV", "revu.xlsm" in xl_safe and "revv.xlsm" in xl_safe)
    check("xl_safe run_macro does not taskkill Excel", "taskkill" not in xl_safe.lower())

    revx_build = (ROOT / "tests" / "build" / "revx_build.py").read_text(encoding="utf-8")
    check("revx_build present", (ROOT / "tests" / "build" / "revx_build.py").exists())
    check("revx_build calls ApplyRevWWorkbookFixes", "ApplyRevWWorkbookFixes" in revx_build)
    check("revx_build calls ApplyRevXTextFit", "ApplyRevXTextFit" in revx_build)
    check("revx_build sets AppRev X", '="Rev X"' in revx_build)
    check("revx_build asserts 44 pieces and Geometry OK",
          "pcs == 44" in revx_build and 'startswith("Geometry OK")' in revx_build)
    check("revx_build activates Designer A1 and blanks P8 before save",
          'Range("A1").Select()' in revx_build and 'Range("P8").Value = ""' in revx_build)

    harness = (ROOT / "tests" / "run_crate_tests.py").read_text(encoding="utf-8")
    check("harness default workbook is RevX", "RevX.xlsm" in harness and "DEFAULT_WB" in harness)
    check("harness runs W/X layout cases for Rev X", 'REV in ("W", "X")' in harness or "revx_textfit_case" in harness)

    opts = (ROOT / "vba" / "CrateOptions.bas").read_text(encoding="utf-8")
    check("ApplyRevXTextFit is in CrateOptions.bas", "ApplyRevXTextFit" in opts)
    check("LayoutRevAtLeastW helper present", "LayoutRevAtLeastW" in opts)
    check("LayoutRevAtLeastX helper present", "LayoutRevAtLeastX" in opts)

    ui = (ROOT / "vba" / "UIHelpers.bas").read_text(encoding="utf-8")
    check("ApplyT10Message in UIHelpers.bas", "ApplyT10Message" in ui)
    check("StatusLineShort in UIHelpers.bas", "StatusLineShort" in ui)

    if FAILS:
        print(f"\n{len(FAILS)} Rev X FAIL")
        return 1
    print("\nall Rev X checks passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
