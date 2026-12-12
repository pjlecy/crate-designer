"""Pure-Python and light Excel-COM checks for Rev AF (code-review fixes on Rev AE).

Run: python tests/test_revaf_checks.py
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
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


def log_proc_has_guard(text: str, proc: str) -> bool:
    pat = rf"(?:Public |Private )?(?:Sub|Function) {proc}\b"
    m = re.search(pat, text)
    if not m:
        return False
    chunk = text[m.start():m.start() + 600]
    return "On Error Resume Next" in chunk


def main() -> int:
    mac = rd("sw_macros/ExportCrateWeldment.bas")
    cl = rd("vba/CrateLog.bas")
    ui = rd("vba/UIHelpers.bas")
    jt = rd("vba/JobTools.bas")
    sw = rd("vba/SWExport.bas")
    docs = rd("FIRST_RUN_NEW_PC.md") + rd("READ ME FIRST.txt")

    for proc in ("SwLogInit", "SwLogLine", "SwLogErr"):
        check(f"macro {proc} has On Error Resume Next", log_proc_has_guard(mac, proc))
    for proc in ("LogInit", "LogLine", "LogErr", "LogTail"):
        check(f"CrateLog.{proc} has On Error Resume Next", log_proc_has_guard(cl, proc))

    check("SwBuildClass exists", "Public Function SwBuildClass" in ui)
    check("P8 amber colour RGB(180,83,9)", "RGB(180, 83, 9)" in ui)
    check("P8 green only for OK class", 'buildClass = "OK"' in ui)
    check("PARTIAL uses vbExclamation", 'buildClass = "PARTIAL"' in ui and "vbExclamation" in ui)

    for needle in (
        "SwLogErr \"MemberBody Fail\"",
        "SwLogErr \"OriginBox",
        "CreateFeatureFromBody3 returned Nothing",
        "RenameFeat:",
        "MakeFolder: InsertFeatureTreeFolder2 returned Nothing",
        "ColourBodies.MaterialPropertyValues2",
    ):
        check(f"macro logs {needle[:40]}", needle in mac)

    check("GetUserPreferenceStringValue(8) present", "GetUserPreferenceStringValue(8)" in mac)
    check("NewDocument template fallback", "NewDocument tmpl" in mac)
    check("SaveAs4 before ColourBodies", mac.find("SaveAs4") < mac.find("ColourBodies Part, nameIdx"))
    check("ColourBodies before Save3", mac.find("ColourBodies Part, nameIdx") < mac.find("Part.Save3"))
    check("no InsertStructuralWeldment5", "InsertStructuralWeldment5" not in mac)
    check("PARTIAL prefix in macro", '"PARTIAL:' in mac)
    check("Expected= Built= log line", "Expected=" in mac and "Built=" in mac)

    suspicious = re.findall(
        r'WScript|ADODB|RegRead|RegWrite|Shell\(|CreateObject\("(?!Scripting)',
        mac + cl + ui + jt + sw,
        flags=re.I,
    )
    check("no WScript/ADODB/RegRead/non-Scripting CreateObject", not suspicious, str(suspicious[:5]))
    check("no CopyFile of .bas in SWExport", "CopyFile" not in sw)
    check("JobTools no ADODB", "ADODB" not in jt)
    check("JobTools Utf8Encode binary IO", "Utf8Encode" in jt and "For Binary" in jt)

    check("xl_safe protects RevAE", "revae.xlsm" in rd("tests/xl_safe.py"))
    check("revad_build refuses overwrite without --force", "--force" in rd("tests/build/revad_build.py"))
    check("revae_build refuses overwrite without --force", "--force" in rd("tests/build/revae_build.py"))
    check("revaf_build exists", (ROOT / "tests/build/revaf_build.py").exists())
    check(".gitignore ignores .swp", "*.swp" in rd(".gitignore"))

    check("docs mention Rev AF", "Rev AF" in docs)
    check("docs say start SolidWorks first", "Start SolidWorks first" in docs or "START SOLIDWORKS FIRST" in docs)
    check("docs no 3DEXPERIENCE shortcut", "3DEXPERIENCE" not in docs)
    check("docs no LOCALAPPDATA .bas copy", "LOCALAPPDATA" not in docs or "CrateDesigner" not in docs)
    check("docs P8 colours", "Green" in docs and "Amber" in docs)

    r = subprocess.run(
        [sys.executable, str(ROOT / "tests" / "build" / "make_sw_excel_module.py"), "check"],
        capture_output=True,
        text=True,
        cwd=str(ROOT),
    )
    check("SWDirectBuild up to date", r.returncode == 0, (r.stdout or r.stderr).strip())

    try:
        from xl_safe import edit_workbook, run_macro, set_module_code
    except ImportError:
        check("Excel COM tests", False, "xl_safe / pywin32 not available")
    else:
        wb_src = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAD.xlsm"
        if not wb_src.exists():
            wb_src = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAE.xlsm"
        if wb_src.exists():
            tmp_root = Path(tempfile.mkdtemp(prefix="revaf_pf_"))
            good_csv = ROOT / "Exports" / "sw_placement.csv"
            csv_text = good_csv.read_text(encoding="ascii") if good_csv.exists() else (
                "MemberID,Group,ProfileKey,Qty,X1,Y1,Z1,X2,Y2,Z2,Length,Description,FaceIn,ThickIn,ThickAxis\n"
                "M1,Base,2x6,1,0,0,0,60,3.5,0,60,test,5.5,1.5,Z\n"
            )
            only_xlsm = tmp_root / "only_xlsm"
            (only_xlsm / "Exports").mkdir(parents=True)
            (only_xlsm / "Exports" / "sw_placement.csv").write_text(csv_text, encoding="ascii")

            good = tmp_root / "good"
            for sub in ("Exports", "sw_macros", "sw_profiles"):
                (good / sub).mkdir(parents=True)
            shutil.copy2(ROOT / "sw_macros" / "ExportCrateWeldment.bas", good / "sw_macros" / "ExportCrateWeldment.bas")
            (good / "Exports" / "sw_placement.csv").write_text(csv_text, encoding="ascii")

            tmp_wb = tmp_root / "test_revaf.xlsm"
            shutil.copy2(wb_src, tmp_wb)
            with edit_workbook(tmp_wb, need_vbom=True, tag="revaf_pf") as (xl, wb):
                for m in sorted((ROOT / "vba").iterdir()):
                    if m.suffix.lower() in (".bas", ".cls"):
                        set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))
                ok_only = run_macro(xl, "PreflightChecks", str(only_xlsm))
                check("Preflight only-xlsm folder OK", ok_only == "" or ok_only is None, repr(ok_only))
                ok_good = run_macro(xl, "PreflightChecks", str(good))
                check("Preflight good folder", ok_good == "" or ok_good is None, repr(ok_good))
                bad = tmp_root / "bad"
                bad.mkdir()
                (bad / "Exports").mkdir()
                (bad / "Exports" / "sw_placement.csv").write_text("MemberID,Group\n", encoding="ascii")
                bad_msg = run_macro(xl, "PreflightChecks", str(bad))
                check("Preflight empty CSV fails", bad_msg and len(str(bad_msg)) > 0, repr(bad_msg))

                dummy = good / "Exports" / "Crate_Weldment_test.SLDPRT"
                dummy.write_bytes(b"x" * 64)
                cls_ok = run_macro(xl, "SwBuildClass", "OK" + chr(10) + "Saved", str(good), "1/1/2020")
                cls_partial = run_macro(xl, "SwBuildClass", "PARTIAL: Built 40 of 44", str(good), "1/1/2020")
                cls_err = run_macro(xl, "SwBuildClass", "ERROR: no file", str(tmp_root / "noexports"), "1/1/2020")
                check("SwBuildClass OK", str(cls_ok) == "OK", repr(cls_ok))
                check("SwBuildClass PARTIAL", str(cls_partial) == "PARTIAL", repr(cls_partial))
                check("SwBuildClass FAIL", str(cls_err) == "FAIL", repr(cls_err))

                utf_path = tmp_root / "utf8_job.json"
                ws = wb.Worksheets("Designer Calculator")
                ws.Range("AE2").Value = "UTF8"
                ws.Range("AE3").Value = "caf\u00e9"
                ws.Range("AE4").Value = "2\u00d760\u00b0"
                run_macro(xl, "SaveJobToFile", str(utf_path))
                raw = utf_path.read_bytes()
                check("job save UTF-8 bytes", "caf\u00e9".encode("utf-8") in raw and "2\u00d760\u00b0".encode("utf-8") in raw,
                      f"len={len(raw)}")
                ws.Range("AE2:AE4").ClearContents
                n = run_macro(xl, "LoadJobFromFile", str(utf_path))
                cust = str(ws.Range("AE3").Value or "")
                prod = str(ws.Range("AE4").Value or "")
                check("job UTF-8 round trip", int(n) >= 1 and cust == "caf\u00e9" and prod == "2\u00d760\u00b0",
                      f"n={n} cust={cust!r} prod={prod!r}")

                # Overwriting a longer job file with a shorter one must truncate trailing bytes
                ws.Range("AE3").Value = "short"
                ws.Range("AE4").Value = "x"
                run_macro(xl, "SaveJobToFile", str(utf_path))
                raw2 = utf_path.read_bytes()
                check("job overwrite truncates file", len(raw2) < len(raw) and raw2.strip().endswith(b"}"),
                      f"before={len(raw)} after={len(raw2)}")

                run_macro(xl, "LogInit", str(good))
                run_macro(xl, "LogLine", "INFO", "log guard test")
                check("LogLine does not raise", True)
        else:
            check("Excel COM tests", False, "no workbook source for temp copy")

    print()
    print("FAILS:", len(FAILS))
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main())
