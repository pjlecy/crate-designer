"""Pure-Python checks for Rev AA (fix pack 12). No Excel and no SolidWorks.

Run: python tests/test_revaa_checks.py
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
    check("xl_safe protects RevZ", "revz.xlsm" in xl_safe)

    opts = (ROOT / "vba" / "CrateOptions.bas").read_text(encoding="utf-8")
    check("AppRevOrdinal function", "Function AppRevOrdinal" in opts)
    check("LayoutRevAtLeastAA function", "Function LayoutRevAtLeastAA" in opts)
    check("LayoutRevAtLeastZ uses AppRevOrdinal", "AppRevOrdinalFromText(\"Rev Z\")" in opts or "AppRevOrdinal()" in opts)

    polish = (ROOT / "vba" / "RevAAPolish.bas").read_text(encoding="utf-8")
    check("RevAAPolish module exists", (ROOT / "vba" / "RevAAPolish.bas").exists())
    check("ApplyRevAAPolish macro", "Sub ApplyRevAAPolish" in polish)
    check("AA deck gap label", "Deck gap (in)" in polish)
    check("AA purchase G5 =C22", "=C22" in polish)
    check("AA notes block header", "NOTES & REFERENCE" in polish)

    rules = (ROOT / "vba" / "DesignRules.bas").read_text(encoding="utf-8")
    check("AA stack not checked wording", "stack not checked" in rules)
    check("AD7 weight label gated", "LayoutRevAtLeastAA" in rules)

    revaa_build = (ROOT / "tests" / "build" / "revaa_build.py").read_text(encoding="utf-8")
    check("revaa_build uses RevZ_src", "RevZ_src.xlsm" in revaa_build)
    check("revaa_build builds in temp", "revaa" in revaa_build and "build" in revaa_build)
    check("revaa_build copies to repo root", "copyfile" in revaa_build)
    check("revaa_build sets AppRev AA", '="Rev AA"' in revaa_build)
    check("revaa_build runs ApplyRevAAPolish", "ApplyRevAAPolish" in revaa_build)
    check("revaa_build asserts 67 default-rule pieces", "67" in revaa_build)

    harness = (ROOT / "tests" / "run_crate_tests.py").read_text(encoding="utf-8")
    check("harness default workbook is RevAA or later", ("RevAA.xlsm" in harness or "RevAB.xlsm" in harness or "RevAC.xlsm" in harness) and "DEFAULT_WB" in harness)
    check("harness REV regex accepts AA", "Rev([A-Z]{1,2})" in harness)
    check("harness rev_at_least helper", "def rev_at_least" in harness)
    check("harness has revaa polish cases", "revaa_polish" in harness or "revaa_weight_label" in harness)

    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    check("README Rev AA section", "Rev AA" in readme)

    if FAILS:
        print(f"\n{len(FAILS)} Rev AA FAIL")
        return 1
    print("\nall Rev AA checks passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
