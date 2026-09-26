# Cursor fix pack 8: "Export to SolidWorks" builds the crate directly (no .swp, no manual import)

Branch: **revv-fixes** (current). Commit locally, **no push, no merge**.

## Why (play test, 2026-09-26)
Peter pressed Export to SolidWorks in RevV:
1. With no .swp: the CSV is written, then "The SolidWorks macro has not been built yet: import ... save as .swp".
   The manual VBA import was painful (the Import File dialog refused his Documents folder).
2. With the .swp he eventually saved (`sw_macros\ExportCrateWeldment.swp`, 05:12): `RunMacro2` fails for every
   module/procedure combination with swRunMacroError 22. Excel then falls back to "run the .swp in SolidWorks yourself".

The macro is plain late-bound VBA. Its only SolidWorks-host dependencies are `Application.SldWorks` (3 places) and
`swApp.GetCurrentMacroPathName` (root lookup). A Python/COM port of the same code has already built these crates in
the running SolidWorks from OUTSIDE the SolidWorks process. So the same VBA can run inside Excel and drive SolidWorks
over COM. **Goal: Excel's Export button writes the CSV AND builds the crate in SolidWorks. Nothing to import, no .swp.**

## Design (single source of truth stays `sw_macros\ExportCrateWeldment.bas`)
1. **Host abstraction in the .bas** (it must still work as a SolidWorks macro):
   - `#Const EXCEL_HOST = 0` near the top.
   - `Function GetSwApp() As Object`: under `#If EXCEL_HOST`, use `GetObject(, "SldWorks.Application")`, else
     `CreateObject("SldWorks.Application")`; under `#Else`, `Application.SldWorks`. Replace all 3
     `Set swApp = Application.SldWorks` with `Set swApp = GetSwApp()`.
   - `gRootOverride As String`: when set, the root lookup uses it and skips `GetCurrentMacroPathName` / crate_root.txt.
   - `gQuiet As Boolean` and `gSummary As String`: route EVERY `MsgBox` in the module through one helper
     (e.g. `Say(text, style, title)`) that appends to `gSummary` and shows the MsgBox only when `Not gQuiet`.
     The paged finish message goes into `gSummary` too.
   - `Public Function BuildCrateFromCsv(ByVal root As String, ByVal quiet As Boolean) As String`: sets
     `gRootOverride` and `gQuiet`, runs the existing `ExportCrateWeldment` logic, and returns `gSummary`. The text
     starts with "OK" or "ERROR:" and includes the saved part path, body count and cut-list line. `main` /
     `ExportCrateWeldment` behave exactly as before in SolidWorks.
   - No other behaviour changes (geometry, names, folders, cut list, notch cuts: all as in T.3 + 7b + RevV).
2. **Generated Excel module** `vba\SWDirectBuild.bas`, produced by a new script
   `tests\build\make_sw_excel_module.py` (never hand-edited; add a header comment saying so):
   - Copy the .bas, set `Attribute VB_Name = "SWDirectBuild"`, flip to `#Const EXCEL_HOST = 1`.
   - Make every non-Private `Sub` / `Function` / `Const` / module variable `Private`, except `BuildCrateFromCsv`.
     This prevents ambiguous-name clashes with workbook modules (NumTxt, FracTxt, PanelLabel, main, ...).
   - Add `check` mode: exit non-zero if `vba\SWDirectBuild.bas` is out of date. Call it from `tests\run_tests.bat`
     / the harness as a new test.
3. **`ExportToSolidWorksEx` (vba\UIHelpers.bas):** after the CSV is written:
   - Get SolidWorks with `GetObject(, "SldWorks.Application")`. If it isn't running, start it (existing
     `FindSolidWorksExe` + Shell) and poll up to ~120 s. Status cell: "Starting SolidWorks...".
   - Status "Building crate in SolidWorks..." (plus `Application.StatusBar`). Call
     `SWDirectBuild.BuildCrateFromCsv(ThisWorkbook.Path, True)`, then clear the status bar.
   - OK: status "Built in SolidWorks: n bodies, m cut-list items". Unless silent, show ONE MsgBox with the summary
     (part path, bodies, cut list, notch cuts) and "Switch to SolidWorks to see the part". Make SolidWorks visible.
   - ERROR / SolidWorks not found: one clear MsgBox. It says the CSV is written (path), what failed, and the exact
     fallback click steps below. Status cell in red.
   - Remove the `.swp` requirement and the RunMacro2 loop. (Optional: if the direct build raises an error AND a .swp
     exists, try `RunMacro2` once with module `ExportCrateWeldment`, proc `main`. Your call; document it.)
   - Excel must not hang on SolidWorks' "server busy" prompts. If there is a sane way to avoid the OLE-busy dialog
     during the build, use it and note what you chose. Otherwise leave it and note it.
4. **Fallback click steps** (in the MsgBox and in `sw_macros\SW_REBUILD_STEPS.md`; verify each step against
   SOLIDWORKS 2026 menus from the docs you have and keep them short):
   *In SolidWorks: Tools > Macro > New... > save as `C:\swmacro\ExportCrateWeldment.swp` > in the VBA editor:
   File > Import File... > type `C:\swmacro\ExportCrateWeldment.bas` in the File name box > Open > delete the
   empty Module1 > File > Save > close the editor > Tools > Macro > Run... > pick the .swp > main.* Put a copy of the
   .bas in `C:\swmacro\` from the Export flow (create the folder) so this short path always exists. The macro finds
   the CSV through crate_root.txt, so check that still works from `C:\swmacro` (Excel already writes
   `Exports\crate_root.txt`; also write a `C:\swmacro\crate_root.txt` with the workbook folder).
5. **Workbook:** Peter has `Lumber_Efficiency_Designer_Calculator_RevV.xlsm` OPEN in Excel right now. **Do not open,
   save, move or overwrite RevV.xlsm.** Build the updated workbook to
   `Lumber_Efficiency_Designer_Calculator_RevV_next.xlsm` with `tests\build\revv_build.py <RevU> <that path>` (or
   the sync tooling on a copy). The swap to RevV is done later, once Peter closes it. Keep AppRev "Rev V".
6. Docs: README ("Export to SolidWorks now builds the crate directly") and `SW_REBUILD_STEPS.md` (direct build first,
   the manual .swp route only as fallback, the generator script).

## Tests / checks (no SolidWorks: the SolidWorks run is done separately afterwards)
- `python tests\build\sw_macro_syntax_check.py` must print COMPILE OK for the .bas (and run it on SWDirectBuild.bas
  too if the checker allows).
- The VBA compile check on a TEMP copy of RevV_next compiles all modules, including SWDirectBuild.
- `tests\run_tests.bat` against RevV_next: no new FAILs, plus the new generator-up-to-date test.
- RevR / RevS / RevT / RevU SHA-256 unchanged (RevU `CAC9A4F7265B022F00D752FCB7D4D0155D33AFB85FBFC2C4BC8D8240C08B2B5F`).
  RevV.xlsm unchanged (don't touch it).

## HARD RULES
- **Never kill, stop or close ANY process** (no Stop-Process, taskkill, Get-Process | Stop-Process), especially
  EXCEL.EXE: Peter's Excel is open with RevV. Only create your own Excel with DispatchEx / xl_safe and Quit that
  instance through COM. If an instance of yours hangs, leave it and report it. Do not "clean up" Excel processes.
- Never attach to Peter's Excel (no GetObject on Excel, no GetActiveObject("Excel.Application")).
- Never save an .xlsm with openpyxl. Don't change macro-security / AccessVBOM / VBAWarnings registry values.
- Don't run or touch SolidWorks or its processes. Code that CALLS SolidWorks must not be executed by you.
- Never modify, move or delete RevR/RevS/RevT/RevU or RevV.xlsm. Move files, never delete.
- Leave `tests\run_tests.bat`'s pre-existing uncommitted change, `Exports\sw_placement.csv`,
  `sw_macros\ExportCrateWeldment.swp` and the untracked `reference\` files alone (don't commit them).
- Report: commits, files changed, test results, the exact fallback steps you wrote, and decisions.
