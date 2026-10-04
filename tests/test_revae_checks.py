"""Pure-Python and light Excel-COM checks for Rev AE (SolidWorks export diagnosability).

Run: python tests/test_revae_checks.py
"""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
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


def ascii_only_files(names: list[str]) -> list[str]:
    bad = []
    for name in names:
        p = ROOT / "vba" / name
        if not p.exists():
            bad.append(f"{name} missing")
            continue
        text = p.read_text(encoding="utf-8", errors="replace")
        for i, ch in enumerate(text):
            if ord(ch) > 127:
                bad.append(f"{p.name} offset {i} char U+{ord(ch):04X}")
                break
    return bad


def main() -> int:
    check("xl_safe protects RevAD", "revad.xlsm" in rd("tests/xl_safe.py"))
    check("xl_safe protects RevAE (Rev AF+)", "revae.xlsm" in rd("tests/xl_safe.py"))
    cl = rd("vba/CrateLog.bas")
    for fn in ("LogInit", "LogLine", "LogErr", "LogPath", "PreflightChecks", "RunCrateChecks", "OpenCrateLog"):
        check(f"CrateLog.{fn}", f"Public {fn}" in cl or f"Public Function {fn}" in cl or f"Public Sub {fn}" in cl)
    ui = rd("vba/UIHelpers.bas")
    check("Export clears stale P8 before build", "Building crate in SolidWorks" in ui)
    check("failure MsgBox always shown", "ShowExportFailure" in ui)
    check("no Program Files SOLIDWORKS path in UIHelpers", "Program Files\\SOLIDWORKS" not in ui)
    mac = rd("sw_macros/ExportCrateWeldment.bas")
    check("gBuildOk not set unconditionally before ShowReport",
          "gBuildOk = True\n    ShowReport" not in mac.replace("\r\n", "\n"))
    check("gBuildOk set only on full success", "gBuildOk = True" in mac and "builtMembers = expected" in mac and "failCause" in mac)
    check("no Program Files SOLIDWORKS path in macro", "Program Files\\SOLIDWORKS" not in mac)
    check("macro has SwLogInit", "SwLogInit" in mac)
    check("SaveAs4 return captured", "saveRet = Part.SaveAs4" in mac)
    bad_ascii = ascii_only_files(["CrateLog.bas", "UIHelpers.bas", "SWDirectBuild.bas"])
    check("Rev AE vba modules pure ASCII", not bad_ascii, "; ".join(bad_ascii[:5]))
    bld = rd("tests/build/revae_build.py")
    check("revae build copies from RevAD temp copy", "RevAD_src" in bld and 'AppRev").RefersTo = \'="Rev AE"\'' in bld)

    # generated module up to date
    import subprocess
    r = subprocess.run([sys.executable, str(ROOT / "tests" / "build" / "make_sw_excel_module.py"), "check"],
                       capture_output=True, text=True, cwd=str(ROOT))
    check("SWDirectBuild up to date", r.returncode == 0, (r.stdout or r.stderr).strip())

    # Excel COM preflight on a temp folder copy
    try:
        from xl_safe import edit_workbook, run_macro
    except ImportError:
        check("Excel COM preflight tests", False, "xl_safe / pywin32 not available")
    else:
        wb_src = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAD.xlsm"
        if not wb_src.exists():
            wb_src = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAC.xlsm"
        if wb_src.exists():
            tmp_root = Path(tempfile.mkdtemp(prefix="revae_pf_"))
            for sub in ("Exports", "sw_macros", "sw_profiles"):
                (tmp_root / sub).mkdir(parents=True)
            shutil.copy2(ROOT / "sw_macros" / "ExportCrateWeldment.bas", tmp_root / "sw_macros" / "ExportCrateWeldment.bas")
            good_csv = (ROOT / "Exports" / "sw_placement.csv")
            if good_csv.exists():
                shutil.copy2(good_csv, tmp_root / "Exports" / "sw_placement.csv")
            else:
                (tmp_root / "Exports" / "sw_placement.csv").write_text(
                    "MemberID,Group,ProfileKey,Qty,X1,Y1,Z1,X2,Y2,Z2,Length,Description,FaceIn,ThickIn,ThickAxis\n"
                    "M1,Base,2x6,1,0,0,0,60,3.5,0,60,test,5.5,1.5,Z\n", encoding="ascii")
            tmp_wb = tmp_root / "test_revae.xlsm"
            shutil.copy2(wb_src, tmp_wb)
            with edit_workbook(tmp_wb, need_vbom=True, tag="revae_pf") as (xl, wb):
                for m in sorted((ROOT / "vba").iterdir()):
                    if m.suffix.lower() in (".bas", ".cls"):
                        from xl_safe import set_module_code
                        set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
                ok_msg = run_macro(xl, "PreflightChecks", str(tmp_root))
                check("PreflightChecks good folder", ok_msg == "" or ok_msg is None, repr(ok_msg))
                bad = tmp_root / "bad"
                bad.mkdir()
                (bad / "Exports").mkdir()
                (bad / "sw_macros").mkdir()
                (bad / "Exports" / "sw_placement.csv").write_text("MemberID,Group\n", encoding="ascii")
                shutil.copy2(tmp_root / "sw_macros" / "ExportCrateWeldment.bas", bad / "sw_macros" / "ExportCrateWeldment.bas")
                bad_msg = run_macro(xl, "PreflightChecks", str(bad))
                check("PreflightChecks empty CSV fails", bad_msg and len(str(bad_msg)) > 0, repr(bad_msg))
                miss = tmp_root / "nomacro"
                miss.mkdir()
                (miss / "Exports").mkdir()
                shutil.copy2(tmp_root / "Exports" / "sw_placement.csv", miss / "Exports" / "sw_placement.csv")
                miss_msg = run_macro(xl, "PreflightChecks", str(miss))
                check("PreflightChecks missing .bas warns only (Rev AF)", miss_msg == "" or miss_msg is None, repr(miss_msg))
        else:
            check("Excel COM preflight tests", False, "no workbook source for temp copy")

    print()
    print("FAILS:", len(FAILS))
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main())
