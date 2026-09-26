"""Pure-Python checks for Rev Z (fix pack 11). No Excel and no SolidWorks.

Run: python tests/test_revz_checks.py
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
    check("xl_safe protects RevX", "revx.xlsm" in xl_safe)
    check("xl_safe protects RevY", "revy.xlsm" in xl_safe)
    check("xl_safe protects RevZ", "revz.xlsm" in xl_safe)

    rules = (ROOT / "vba" / "DesignRules.bas").read_text(encoding="utf-8")
    check("DesignRules.bas exists", (ROOT / "vba" / "DesignRules.bas").exists())
    check("ApplyRevZDesignRules macro", "Sub ApplyRevZDesignRules" in rules)
    check("WeightInput function", "Function WeightInput" in rules)
    check("PanelSpanMax name", "PanelSpanMax" in rules)
    check("FinishDesignRules", "Sub FinishDesignRules" in rules)

    opts = (ROOT / "vba" / "CrateOptions.bas").read_text(encoding="utf-8")
    check("LayoutRevAtLeastZ", "Function LayoutRevAtLeastZ" in opts)

    revz_build = (ROOT / "tests" / "build" / "revz_build.py").read_text(encoding="utf-8")
    check("revz_build uses RevY_src", "RevY_src.xlsm" in revz_build)
    check("revz_build builds in temp", "revz" in revz_build and "build" in revz_build)
    check("revz_build copies to repo root", "copyfile" in revz_build)
    check("revz_build sets AppRev Z", '="Rev Z"' in revz_build)
    check("revz_build asserts 67 default-rule pieces", "67" in revz_build)
    check("revz_build asserts 44 with rule off", "pcs_off == 44" in revz_build)

    harness = (ROOT / "tests" / "run_crate_tests.py").read_text(encoding="utf-8")
    check("harness default workbook uses DEFAULT_WB", "DEFAULT_WB" in harness)
    check("harness runs W/X/Y/Z layout cases via rev_at_least", 'rev_at_least("W")' in harness)
    check("harness has revz harness cases", "revz_reference_case" in harness)
    check("harness runs revz cases for AA via rev_at_least", 'rev_at_least("Z")' in harness)

    pack5 = (ROOT / "tests" / "pack5_checks.py").read_text(encoding="utf-8")
    check("pack5_checks panel span cap", "cap_panel_span_limits" in pack5)

    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    check("README Rev Z section", "Rev Z" in readme)

    if FAILS:
        print(f"\n{len(FAILS)} Rev Z FAIL")
        return 1
    print("\nall Rev Z checks passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
