"""Pure-Python checks for Rev Y (fix pack 10). No Excel and no SolidWorks.

Run: python tests/test_revy_checks.py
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

    macro = (ROOT / "sw_macros" / "ExportCrateWeldment.bas").read_text(encoding="utf-8")
    check("CsvToSw in ExportCrateWeldment.bas", "Sub CsvToSw" in macro and "CsvToSw e1" in macro)
    check("SwUpAxisPoint in ExportCrateWeldment.bas", "Public Function SwUpAxisPoint" in macro)

    gen = (ROOT / "tests" / "build" / "make_sw_excel_module.py").read_text(encoding="utf-8")
    check("make_sw_excel_module exports SwUpAxisPoint", "SwUpAxisPoint" in gen)

    swdir = (ROOT / "vba" / "SWDirectBuild.bas").read_text(encoding="utf-8")
    check("SWDirectBuild has CsvToSw", "Sub CsvToSw" in swdir)
    check("SWDirectBuild has SwUpAxisPoint", "Public Function SwUpAxisPoint" in swdir)

    port = (ROOT / "tests" / "sw_macro_port.py").read_text(encoding="utf-8")
    check("sw_macro_port member_sw_corners", "def member_sw_corners" in port)
    check("sw_macro_port sw_upright_summary", "def sw_upright_summary" in port)

    revy_build = (ROOT / "tests" / "build" / "revy_build.py").read_text(encoding="utf-8")
    check("revy_build present", (ROOT / "tests" / "build" / "revy_build.py").exists())
    check("revy_build uses RevX_src", "RevX_src.xlsm" in revy_build)
    check("revy_build sets AppRev Y", '="Rev Y"' in revy_build)
    check("revy_build asserts 44 pieces and Geometry OK",
          "pcs == 44" in revy_build and 'startswith("Geometry OK")' in revy_build)

    harness = (ROOT / "tests" / "run_crate_tests.py").read_text(encoding="utf-8")
    check("harness default workbook is RevY", "RevY.xlsm" in harness and "DEFAULT_WB" in harness)
    check("harness runs W/X/Y layout cases", 'REV in ("W", "X", "Y")' in harness)
    check("harness has sw_upright case", "sw_upright_harness_case" in harness)

    steps = (ROOT / "sw_macros" / "SW_REBUILD_STEPS.md").read_text(encoding="utf-8")
    check("SW_REBUILD_STEPS documents Y-up model", "Y-up" in steps or "base on the Top Plane" in steps)

    if FAILS:
        print(f"\n{len(FAILS)} Rev Y FAIL")
        return 1
    print("\nall Rev Y checks passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
