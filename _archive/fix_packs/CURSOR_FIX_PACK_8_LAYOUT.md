# Cursor fix pack 8 (layout): Rev W - layout, fitness and portability fixes from the RevV reviews

Peter approved these fixes (Sat 2026-09-26, 6:37 AM CT). They come from two reviews of Rev V (Polish, Will).
Build a **new** workbook `Lumber_Efficiency_Designer_Calculator_RevW.xlsm`. Work on the local branch
`revv-fixes` (it is local only, that is fine). Git: `D:\Git\cmd\git.exe`. Commit in logical steps. **No push, no merge.**

## 0. HARD RULES (read first, they override everything below)

1. **Never kill, stop or close any process** (no `Stop-Process`, `taskkill`, `.Kill()`, `Get-Process ... | Stop-Process`).
   Peter has Excel open with `Lumber_Efficiency_Designer_Calculator_RevV.xlsm` and SolidWorks open. A crash this
   morning already cost him a SolidWorks session. If an Excel instance YOU started via `DispatchEx` hangs, stop and
   report it; do not kill it.
2. Never attach to or touch Peter's Excel: no `GetObject`/`GetActiveObject("Excel.Application")`, no
   `win32com.client.Dispatch("Excel.Application")` (it can attach). Only `DispatchEx` through `tests\xl_safe.py`.
3. Do **not** open, edit, move or rename `Lumber_Efficiency_Designer_Calculator_RevV.xlsm` in the repo root (Peter has it
   open). RevR, RevS, RevT, RevU and RevV must stay byte-identical (SHA-256 below). Moving RevR/S/T/U into `_archive`
   (section 6) is allowed because moving does not change bytes; verify hashes after moving.
4. Never save any `.xlsm` with openpyxl (reading is fine). Save only through Excel COM (`xl_safe.edit_workbook`).
5. Do not change macro security, Trust Center, registry values or AccessVBOM.
6. **Do not run SolidWorks** (no `SldWorks.Application`, no RunMacro2). Grok tests SolidWorks after you finish.
7. Any new `MsgBox`/`InputBox` must only show when a person is using Excel
   (`Application.UserControl And Application.Visible` and not a `silent` call); otherwise write the text to the
   status line. The test harness runs Excel hidden and a modal box hangs it.
8. Keep all defined names (209 today) valid. If you move cells, use `Range.Cut Destination:=` so names, formulas and
   validation follow, then grep `vba\*.bas`, `vba\*.cls`, `tests\*.py`, `tests\build\*.py` for hard-coded addresses of
   the moved cells and update them.

Protected hashes (SHA-256):
- RevR `354CA0A1DCE08A04814572016758BD46A9F7352C40B92FF9E3F67738182F6511`
- RevS `BE0216C221F8F94405B9522979528C37D549648138170D6D821137FF73C471CE`
- RevT `1B1D597D7966DE01FB24B6F2C78828C7075573F207768A36F5E83444D856467B`
- RevU `CAC9A4F7265B022F00D752FCB7D4D0155D33AFB85FBFC2C4BC8D8240C08B2B5F`
- RevV `D6F25DCF17EB4AFFAD27864112F5B32ED91BE9F4763880D275510ED3145AB551`

## 1. Build setup

- **Source workbook:** `%TEMP%\revw\RevV_src.xlsm`. It is a byte-identical copy of the current RevV (same SHA-256 as
  above); use it because the real RevV is open in Peter's Excel. Do not modify it; copy it.
- New script `tests\build\revw_build.py <source.xlsm> <dest.xlsm>`, modelled on `tests\build\revv_build.py`:
  copy source to dest, then in `edit_workbook(dest, need_vbom=True, tag="revw")` push every module in `vba\`, run a new
  VBA macro `ApplyRevWWorkbookFixes` (the layout/format changes live in VBA so they are repeatable and testable), set
  `AppRev` to `="Rev W"`, set the reference case (K2 56.125, M2 31.125, K3 33, M3 0, N4/N5 "OSB 7/16", all option cells
  blank, `SetTestInputOverrides ""`), run `GenerateCrate True`, assert 44 pieces and a Geometry OK status, then leave
  the workbook in the saved state required by section 2 item 4 and 5.
- Output: `Lumber_Efficiency_Designer_Calculator_RevW.xlsm` in the repo root. Commit it (like RevV_next was).
- Add RevU, RevV and RevW-source protection to `xl_safe.PROTECTED` (RevU and RevV names) so no script can edit them.
- `tests\run_crate_tests.py`: default workbook RevW, `workbook_rev` must detect `W`; anything that reads RevT/RevU by
  root path must follow the files to `_archive\old_revs\` (section 6). `tests\build\rev_scan.py` should report no stale
  "Rev V:" strings in RevW.
- Keep `ApplyRevVWorkbookFixes` working (tests use it) or fold it into `ApplyRevWWorkbookFixes` and update the tests.

## 2. MUST-FIX (fitness)

1. **Failed Generate must never look current.** When `GenerateCrate` fails (validation error, design failed, any
   error path that calls `MarkExportStale "design failed"` or similar), clear the generated results: the lumber BOM rows
   and panel BOM rows it writes on the Designer sheet, the Cut List sheet lists, and the totals (so the combined $ total,
   pieces, boards show blank, not the old numbers). Also show the failure in the status line (item 2) in red, e.g.
   `GENERATE FAILED - <reason>. Old results cleared; fix the input and press Generate.` If some block cannot be cleared
   safely, overlay a large red `STALE - press Generate` banner on it instead. Manual BOM edits after Generate
   (existing `MarkGeometryStale`) must also show in the status line.
2. **Status/warnings line where the user looks.** Add a merged, wrapped status line right under the button row next to
   Generate (for example J9:N9, or the row directly under the buttons; make it at least 2 lines tall, 9-10 pt bold).
   Order: errors first (red), then the important unchecked notes in shop words (amber) - fork gap not checked, fork-entry
   height not checked, product weight not checked - each with the cell to fill, then `Geometry OK` (green) last.
   Example: `NOT CHECKED: fork gap (set Least gap between skids, AH37) | fork-entry height (AH36) | weight (AE...)  -  Geometry OK`.
   Keep T10 as the long detail if code depends on it, but the new line is the one people read. Give it a defined name
   (e.g. `StatusLine`). It must be visible in every view (section 3, view buttons) and when scrolling: freeze panes so
   rows 1 to the status row stay on screen.
3. **Unhide rows 48-55** (live inputs AD48:AH55 - stackable lid, lid joist spacing, weight tiers W_A/W_B/W_C,
   sheathing t_B/t_C, fastener type). Move the BOM help notes in A44:B58 ("REFERENCE", "SUMMARY MATH", "BOM RESULT
   COLUMNS" ...) to a place where they do not share rows with inputs (e.g. below all content in A:I, or into cell
   notes on the BOM headers). Nothing should be hidden that holds a live input.
4. **Open on Designer with A1 selected.** `Workbook_Open` activates "Designer Calculator", scrolls to row 1/col 1 and
   selects A1 (keep the existing OnAction re-binding). The saved file must also have Designer active, A1 selected and
   scrolled to the top-left (today it opens on "Layout"). The hidden build Excel may have no active window pane - make
   the workbook window visible for the save or set it through `wb.Windows(1)`.
5. **Clear the stale P8 export status before saving**: add `Workbook_BeforeSave` that blanks P8 (export status) and
   the build script saves with P8 blank. (The current file says "CSV ready - SolidWorks not installed on this PC".)

## 3. QUICK WINS (Polish's list)

Current Designer row-8 buttons (name: cells, Left pt): btnImportSWBom A8 (4), btnClearBom B8 (119), btnViewLumber C8,
btnViewPanels D8, btnViewBoth F8, btnCutList G8 (top 143, lower than the rest), btnPurchase I8 (581), btnGenerate K8 (687),
btnRecalcTiny "Nest" L8:M8 (793), btnExportSW L8:N8 (795, **covers Nest**), btnSaveJob AD8 (top 143), btnLoadJob AE8
(top 143), btnPrintTraveler AG8 (top 131). All have Placement = 1 (move and size with cells).

- Fix the Export/Nest overlap. No two buttons may overlap.
- Button order left to right in the main group: **Generate, Export to SolidWorks, Cut List, Purchase**; put
  **Clear All** (btnClearBom) visibly apart (gap and/or red text) so it is not hit by accident. Cut List, Save/Load and
  Print sit on one line (same Top and Height). Every button: `Placement = xlFreeFloating` (3) so they do not move or
  resize with cells. Keep shape names and OnAction targets (Workbook_Open re-binds them by name).
- Row 11 height 18 pt. Input cells 11 pt; labels at least 9 pt (today J2 labels are 8 pt, K2 is 12, M3/N4 8, AH58 7).
- Wall/lid material: today N3 = label "Wall material", N4 = wall input, N5 = lid input, N6 = label "Lid material"
  (label below its input). Put each label directly next to (left of, or above) its own input. Move the O5:O6
  "Panel lines" count into the panel summary area.
- Retired cells J10/K10, AD14:AH14, AD15:AH15, AD23:AH23, AD35:AH35: the BOM uses rows 13-42, so do not hide those
  rows. Give retired cells their own "Retired" style (light grey fill, grey italic text, e.g. "Retired - not used"),
  clearly different from results. Remove "pack 5" from their text.
- Add a small colour legend near the top (Input, Required input, Result, Retired, Warning, Error). Find the text
  "Yellow = editable" (search all sheets, notes and validation messages) and change it to match the real cream input
  fill.
- Mark editable inputs clearly and which are required (e.g. a `*` in the label + legend entry "* required"; required =
  product size, span limits, 4-way notch size - the ones AD60 already calls required). AH58 (notch width) must look like
  the other inputs (11 pt, input fill). AD63 ("Fork opening: 21.75 W x 3.0 H, long faces") is a result: give it the
  result style and a "Result:" label, or move it next to the fork option.
- Blank option cells (construction options AF64..AF80, and N4/N5) show a grey hint naming the default, e.g. a grey
  italic helper cell next to each: `=IF(TRIM(AF64)="","blank = "&<default>,"")`. (Excel cannot show hint text inside an
  empty cell with a number format, so use the neighbour cell.)
- Replace developer shorthand in visible text with shop words: `fork_h_min`, `fork_gap_min`, `P_skid_max`,
  `S_vert_max`, `H_rail_max`, `S_lid_max`, `S_lid_short_max`, `g_min`, `g_max`, `W_A/W_B/W_C`, `t_B/t_C`, "pack 5",
  "pack 7", "Rev V:" (J8, E10, AD14/15/23/34/62, T10 messages). Put the code name into the cell's validation input
  message (prompt) instead. AD75 has a stray "bo": make it "Frame depth and face: board size, member counts, seam members
  (on edge = doubled)". Also reword the T10/status messages built in VBA (HouseStyle / CrateOptions / UIHelpers) - they
  say e.g. "fork_gap_min (AH37) is blank".
- X6 (sheet efficiency, 14 pt) shows ##### at normal width: fix the width or font.
- D7 (`='Purchase Summary'!A6`, the price TBD note) needs its own visible spot (merged, wrapped, not clipped).
- Wrap AD24, AD34, AD60 (merge across AD:AH, WrapText, row height to fit).
- Purchase Summary: G4 says "Total cost" but H4 is empty; the full total is C22 (`=N(G5)+N(G26)`). Show C22 next to
  G4, or relabel G4 so it is not read as the full total.
- Numbered flow hint near the top (replace J8 "Rev V: Generate, then Export to SolidWorks"):
  `1 Size  >  2 Options  >  3 Generate  >  4 Export to SolidWorks  >  5 Cut List / Purchase`.
- Plywood naming: use one name everywhere (deck option list vs the N4:N5 sheathing lists), e.g. "Plywood 1/2",
  "Plywood 3/4". The SolidWorks macro's `CanonicalPanel` already accepts old names; keep that. In dropdowns mark sheets
  with no price as "(no price)" or list them last.
- View buttons (ShowViewLumber / ShowViewPanels / ShowViewBoth): whatever they hide, J:N, row 8 (buttons), the status
  line and rows 1-11 must stay visible in every view.
- Options and job header near the top: add a clear "More options (skids, stringers, deck, fork entry) >" hyperlink at
  or near J1 that jumps to the construction options (AD62), and move the job header access and Save/Load buttons near A1
  (buttons can move; if you move the job header cells, cut/paste so names follow). Moving the option inputs themselves
  up near J2:N11 is optional; only do it if all names, VBA and tests stay intact.
- OUT OF SCOPE: moving the shop settings to their own sheet. Do not do it.

## 4. PORTABILITY (must work on other PCs; assume macros are allowed)

- **Remove the hard-coded `C:\swmacro`** (`SWExport.bas` `SW_MACRO_FALLBACK`, `UIHelpers.SwFallbackSteps`). Use
  `%LOCALAPPDATA%\CrateDesigner\` (per user) for the fallback copy of `ExportCrateWeldment.bas` and the per-user pointer
  file `crate_root.txt`, and keep writing `<workbook folder>\Exports\crate_root.txt`. If a write fails, say so loudly
  (status line + MsgBox when interactive) with the path. In `sw_macros\ExportCrateWeldment.bas` `DesignerRoot`, also
  look for `%LOCALAPPDATA%\CrateDesigner\crate_root.txt` (after the existing places). Regenerate
  `vba\SWDirectBuild.bas` with `python tests\build\make_sw_excel_module.py` after editing the .bas (never edit the
  generated file by hand). The fallback click steps in the message must name the new folder.
- **Opened outside its folder:** at `Workbook_Open` and before Export, detect (a) `ThisWorkbook.Path` starting with
  `http` (OneDrive/SharePoint URL), (b) empty path (never saved), or (c) a folder without the designer files next to it
  (no `sw_macros` folder), typically an email attachment / `Content.Outlook` / `INetCache` / Downloads temp. Show a
  clear message ("Save or extract the whole crate designer folder to a normal local folder, then open the workbook from
  there") in the status line, and a MsgBox only when interactive (rule 7). Export must refuse to run from a URL path
  with that message. Do not treat a normal `%TEMP%` folder that has `sw_macros` as bad (tests use such copies).
- **SolidWorks lookup:** registry first (`HKCR\SldWorks.Application\CLSID` -> `HKCR\CLSID\{..}\LocalServer32`), then
  scan `C:\Program Files\SOLIDWORKS Corp\*\SLDWORKS.exe` with `Dir` (any version, no fixed 2020-2024 list). If a
  "SOLIDWORKS Design" 3DEXPERIENCE shortcut exists (public/user desktop or Start Menu "Dassault Systemes SOLIDWORKS*"),
  launch that instead, because 3DEXPERIENCE SolidWorks refuses to start from SLDWORKS.exe (keep
  `FindSolidWorksLauncher`, just make the fallback exe lookup registry-first).
- **Slow SolidWorks start:** today Export can wait 240 s + 180 s with Excel frozen. Change to: wait up to 90 s with
  `DoEvents` and a status-bar countdown; then (interactive) ask Retry/Cancel ("SolidWorks is still starting. Retry =
  wait 90 s more, Cancel = stop; the CSV is saved, press Export again when SolidWorks is open"); non-interactive: give
  up after 180 s total with a clear status. Same for waiting on `StartupProcessCompleted`.
- **Excel version:** the sheets use `LET` (e.g. X6); check whether any formula uses `LAMBDA`/`MAP` too. At
  `Workbook_Open`, test `Application.Evaluate("=LET(x,1,x)")` (and LAMBDA/MAP if used); if it errors, warn clearly
  (status line + MsgBox when interactive): "This Excel is too old for this workbook (needs Microsoft 365 or Excel 2021+).
  Results will show #NAME?."
- **Docs:** in `sw_macros\SW_REBUILD_STEPS.md` drop the line saying "This PC runs 3DEXPERIENCE SOLIDWORKS"; keep a
  generic sentence ("If SolidWorks is licensed through 3DEXPERIENCE, Excel opens it with its 'SOLIDWORKS Design'
  shortcut"). Replace `C:\swmacro` there. Add a short `FIRST_RUN_NEW_PC.md` in the repo root: copy the whole folder to a
  local drive (not from email, not an online-only OneDrive file), unblock/enable macros the normal way for their PC
  (describe, do not script it), Excel 365/2021+, SolidWorks any recent version, open RevW, press Generate, Export to
  SolidWorks, what the fallback message means. Update README (current file = RevW, where old revs went).

## 5. False cut-list MISMATCH (SolidWorks summary)

In `sw_macros\ExportCrateWeldment.bas` `FinishCutList` (and so `SWDirectBuild.bas`) the expected groups key on
profile + length only. When some members of one profile and length are notched (4-way skids) and others are not,
SolidWorks puts the notched bodies in their own cut-list item, the expected dictionary merges them, and the summary says
MISMATCH although the model is right. Notch rows themselves get an empty cut key (fine, they are not bodies).
Fix: include the notch state in the member's cut key and cut text for members that received notch cuts (e.g. key
`2x6|35|notched 2@9x1.5`, text `2x6 x 35 notched`), set after `ApplyNotchCuts` succeeds (use the real result), so
expected groups match SolidWorks items. The Excel Cut List must list notched and plain members of the same size as
separate lines too (check the Designer/Cut List code; skid descriptions already say "(notched 2 @ 9 x 1.5)").
Add a case to `tests\sw_macro_port.py` / the harness where only some members of one size are notched and show the
expected group count matches. Keep the `CVar(...)` array arguments in `CreateBodyFromBox3`/`CreateTransform` - removing
them crashes SolidWorks.

## 6. Folder cleanup (move, never delete)

- `_archive\old_revs\`: RevR, RevS, RevT, RevU `.xlsm` (git mv where tracked; check hashes after). RevV stays in the
  root for now (Peter has it open); note in README that it moves to `_archive\old_revs` once closed.
- `_archive\fix_packs\`: all `CURSOR_FIX_PACK_*.md` except this one (`CURSOR_FIX_PACK_8_LAYOUT.md` stays until done).
- `_archive\cursor_logs\`: `_cursor_run_*.log` in the root. This run's own log is already in `_archive\cursor_logs\`;
  do not touch it.
- `tests\build\vba\` is a stale Rev T copy of the modules (gitignored): move it to `_archive\stale_vba_revT\`.
  `vba\` is the only VBA source. Leave `sw_macros\ExportCrateWeldment.swp` and `Exports\` as they are.
- Update every path in scripts/tests/docs that pointed at moved files.

## 7. Tests and report

- `python tests\build\make_sw_excel_module.py check`, `tests\build\sw_macro_syntax_check.py` on both macro files,
  `tests\build\vba_compile_check.py Lumber_Efficiency_Designer_Calculator_RevW.xlsm`, `python tests\test_revv_checks.py`
  (extend or add `test_revw_checks.py`), and `tests\run_tests.bat Lumber_Efficiency_Designer_Calculator_RevW.xlsm` with
  `NOPAUSE=1`: all must pass.
- Add harness checks for: opens on Designer with A1 selected; rows 48-55 visible; no row-8 button overlaps and all
  buttons free-floating; P8 blank in the saved file; a failed Generate (e.g. product length 0 or negative) clears BOM
  rows / totals or shows STALE, and the status line shows the error first; status line visible after each view
  button; no `C:\swmacro` in any module; no "pack 5"/"pack 7"/"Rev V:" in visible Designer text; retired cells use the
  Retired style.
- Final message: commits, what changed per section, test results, hashes of RevR-RevV (unchanged), anything skipped
  and why.
