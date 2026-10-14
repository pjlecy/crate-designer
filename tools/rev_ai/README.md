# Rev AI build (no SolidWorks macro file)

`build_rev_ai.sh` turns `Lumber_Efficiency_Designer_Calculator_RevAH.xlsm` + `sw_macros/ExportCrateWeldment.bas`
into `Lumber_Efficiency_Designer_Calculator_RevAI.xlsm`:

1. `extract.py` pulls every module's source out of the Rev AH `vbaProject.bin`.
2. `transform.py` makes module `SWWeldment` from the SolidWorks macro (all procedures Private, entry
   `SWW_RunExport`, `Application.SldWorks` -> `GetObject`/`CreateObject("SldWorks.Application")`,
   designer folder = `ThisWorkbook.Path`, drawing cells read live via the `DrawingTemplate` / `DrawingExport` names)
   and patches `UIHelpers.ExportToSolidWorksEx` to call it instead of `RunMacro2` on a `.swp`.
   It also adds `EnsureDefaultProfiles` (writes `sw_profiles\profile_map.csv` when missing).
3. `build.py` writes a new `vbaProject.bin` (source only, `_VBA_PROJECT` version 0xFFFF so Excel
   recompiles on first open, `__SRP_*` caches dropped); `cfb.py` / `ovba.py` are the compound-file
   writer and MS-OVBA compressor. `AppRev` and cached titles change to Rev AI.

`vba_rev_ai/` holds the resulting module sources for review. Run from the repo root:
`pip install oletools olefile && bash tools/rev_ai/build_rev_ai.sh`.
