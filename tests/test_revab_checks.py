"""Pure-Python checks for Rev AB (runners, SW colours, manufacturability, rule 1 note). No Excel and no SolidWorks.

Run: python tests/test_revab_checks.py
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
FAILS: list[str] = []


def check(label: str, ok: bool, detail: str = "") -> None:
    if ok:
        print(f"ok  {label}")
    else:
        FAILS.append(f"{label}: {detail}")
        print(f"FAIL  {label}: {detail}")


def rd(rel: str) -> str:
    return (ROOT / rel).read_text(encoding="utf-8", errors="replace")


def main() -> int:
    check("xl_safe protects RevAA", "revaa.xlsm" in rd("tests/xl_safe.py"))
    hs = rd("vba/HouseStyle.bas")
    check("runner constants 1x4 0.75 x 3.5", 'RUNNER_PROF As String = "1x4"' in hs and "RUNNER_T As Double = 0.75" in hs
          and "RUNNER_W As Double = 3.5" in hs)
    check("runners read from opt_Runners", "opt_Runners" in hs)
    check("PlanRunners / FinishBase / RoundClearToCuts / MfgWall present",
          all(f"Sub {n}" in hs for n in ("PlanRunners", "FinishBase", "RoundClearToCuts", "MfgWall")))
    check("fork opening note", "fork opening height unchanged" in hs)
    check("house style default for runners is off (blank = No)", re.search(r'runners = \(OptionValue\(g, "opt_Runners"\) = "Yes"\)', hs) is not None)
    mf = rd("vba/Manufacture.bas")
    check("Manufacture: EvaluateCutRules + unique cut count", "Sub EvaluateCutRules" in mf and "unique cuts" in mf)
    check("Manufacture: colour map covers 8 groups", all(g in mf for g in ("Skids", "Stringers", "Deck", "OSB walls", "Wall frames", "Lid", "Braces", "Runners")))
    dr = rd("vba/DesignRules.bas")
    check("rule 1 note no longer hard-coded", "53 x 56.125" not in dr and "bays were up to" not in dr)
    check("rule 1 note uses LargestBay", "LargestBay" in dr)
    check("rule 4 wired into results", "WriteCutRuleResult" in dr and "CutsStatusShort" in dr)
    sw = rd("vba/SWExport.bas")
    check("SW Export Color column", '"Color"' in sw and "SWColorFor" in sw)
    setup = rd("vba/RevABSetup.bas")
    check("setup: colour table name and 1x4 TBD stock", "SWColorTable" in setup and '"TBD"' in setup)
    check("setup: CutRound 0.25 / CutMinLen 6 defaults", "0.25" in setup and "CutMinLen" in setup)
    mac = rd("sw_macros/ExportCrateWeldment.bas")
    check("macro: Runners folder", '"Runners"' in mac)
    check("macro: colour from CSV column Q, applied per body after the build", "Sub ColourBodies" in mac and "bd.MaterialPropertyValues2 = v" in mac)
    rgb_consts = re.findall(r"\b(110|160|222|230|190|150|200|90)\s*,\s*\d+\s*,\s*\d+", mac)
    check("macro: no hard-coded group colours", not rgb_consts, str(rgb_consts[:4]))
    check("macro: no per-feature appearance calls (26 Sep SW crash)", "ApplyColor" not in mac and "SetMaterialPropertyValues2" not in mac)
    check("macro: ColourBodies runs once after the last rebuild", "If APPLY_SW_COLOURS Then ColourBodies Part, nameIdx" in mac)
    sp = rd("vba/Splices.bas")
    check("splices use CutRound grid", "CutRound" in sp)
    bld = rd("tests/build/revab_build.py")
    check("build copies from RevAA temp copy, never saves RevAA", "RevAA_src" in bld)
    print(f"\n{len(FAILS)} failure(s)")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main())
