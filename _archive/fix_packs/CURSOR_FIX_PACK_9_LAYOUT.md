# Cursor fix pack 9 — Rev X text-fit / overflow fixes (approved by Peter 10:29 AM CT, Sat 9/26/2026)

Build a NEW workbook `Lumber_Efficiency_Designer_Calculator_RevX.xlsm` (repo root) from Rev W.
Branch: local `revv-fixes`. Git: `D:\Git\cmd\git.exe`. Commit locally after each section. NO push, NO merge.

## 0. Hard rules (read first)
- **Peter has `Lumber_Efficiency_Designer_Calculator_RevW.xlsm` OPEN in his own Excel right now, and SolidWorks is running.**
  Never kill / stop / close ANY process (no Stop-Process, taskkill, .Kill, WM_CLOSE). Never attach to his Excel
  (no GetObject / GetActiveObject / ROT lookups). Only use Excel instances you create via `tests\xl_safe.py` (DispatchEx) and Quit them via COM.
- Do NOT open, save, move or overwrite the root RevW or any older rev (`_archive\old_revs\*`, root RevV). Their bytes must not change.
  Source for the build: copy the root RevW bytes (plain file copy, it is readable) to `%TEMP%\revx\RevW_src.xlsm` and build from that copy.
- Add RevW to `PROTECTED` in `tests\xl_safe.py` (sha256 `AFE2FAA3865177585F97E85675798EEC0D633836BCA538C570DE0FBE7F4E7780`).
- Never save an .xlsm with openpyxl (read-only openpyxl inspection is fine). Do not touch SolidWorks. Do not change macro security / registry.
- Do not stage `Exports/`, `reference/`, `sw_macros/ExportCrateWeldment.swp`, the root RevV.xlsm, or the deleted RevV_next.
- Keep every defined name and the cells they point to (K2, M2, K3, M3, N4, N5, AH*, AF62:AH81, StatusLine, AppRev …). Do not move input cells.
  Formulas that reference cells must keep working. Out of scope: moving shop settings to their own sheet; SolidWorks export code.

## 1. Status line (J9:M9, name `StatusLine`) — must not overflow
Now: red text "NOT CHECKED: fork gap (set Least gap between skids, AH37) | fork-entry height (AH36) | weight (AE7) - Geometry OK - NOTE: …"
wraps to ~7 lines and spills down over the LUMBER BILL OF MATERIALS header (row 11/12) and the retired cells.
Make it ONE short line that fits inside J9:M9 at 100 % zoom without changing row heights:
- e.g. `3 checks not done - hover for details  |  Geometry OK`, or `GENERATE FAILED - Product length (K2) out of range - hover for details`,
  or `Geometry OK` / `Ready - enter size and press Generate`. Keep the leading keywords the tests look for:
  a failed Generate must still start with `GENERATE FAILED`; stale export must still say `STALE`.
- Put the FULL detail (what is unchecked + the full T10 text) in a cell Note (comment) on the status cell, refreshed every time
  `UpdateStatusLine` runs (delete + re-add the note; keep it small, autosize off, wrap). Optionally also write the full text to a
  detail cell that cannot overlap anything (e.g. a "Messages" cell far below the BOM, column A rows 100+, or on the retired-free area), wrapped, rows sized.
- No wrap that grows the row: set WrapText = False and ShrinkToFit = False, or wrap with a fixed row height that fits 1 line; the text itself must be short enough.
  Rows 8–12 heights must not change (buttons sit on row 8; BOM header row 12). Keep status visible in all three views (Lumber / Panels / Both).
- Colour meaning stays (red = error/failed, amber = checks not done, green = OK).

## 2. T10 message (T10:AA11, "Geometry OK - NOTE: Fork gaps 21.75 in not checked …") — runs off the right side
- **The VALUE of T10 must stay the full message** (VBA and ~60 tests read `Range("T10").Value`). Only change how it DISPLAYS.
- Make what shows fit inside its own area (T10:AA11 or smaller) at 100 % zoom: e.g. show a short summary
  (`Geometry OK - 2 notes (hover)` / `WARNING - 1 warning (hover)` / `INPUT ERROR - Product length (K2) …`) and put the full text in a cell Note.
  Allowed approaches: (a) unmerge, keep full text in T10 with number format `;;;` (text hidden, value intact) and show the short
  summary in a neighbouring merged display cell written by the same VBA that writes T10 (or a formula); or (b) wrapped with fixed row
  heights and a smaller font if it truly fits — it will not for long messages, so prefer (a).
- Same rule for the P10 "STALE - inputs changed …" / panel note cells if they spill (P10:S10 area, Q10 etc.).
- Anything that is cut off must have its full text reachable (Note or detail cell).

## 3. Crowded header labels (J2:M11, P2:AA7, E10:G10, row 12 table headers)
Cut off / unreadable now: "Clear inside", "Skid height", "Weight tier", "Top gap (in) blank = air gap", "Bottom cushion (in)",
"A (not checked)", "Product width (in) *", "Product height (0=pallet) *", "Allow lay-down / any orient.", "Bottom cushion gap (in) 0=off",
J8 flow hint "1 Size > 2 Options > 3 Generate > 4 Export … > 5 Cut List / Purchase" (wraps to 4 lines in one cell), "Panel lines",
"Sheet efficiency", "Sheets", M7/G10 "56.13 x 31.13 x 33.00", E10 "Enter product L x W x H …" (946 px in a 45 px cell), P7 "Nest OK — auto-updates…",
panel table headers O12 Description, Q12 Cut W (in), R12 Cut H (in), T12 Notes, U12 Pref. sheet, X12 Remnant (in²), Z12 Validation.
- Every label must read in full at 100 % zoom. Prefer SHORTER labels (e.g. "Width (in) *", "Height (in) *  0 = pallet", "Lay-down OK?",
  "Bottom cushion (in)", "Top gap (in)", "Weight tier", "Clear inside"), putting the long explanation in the cell's Data-Validation input
  message or a Note. Widen a column only a little and only if it does not push the panel section off screen; if you widen, check the
  view buttons' column hiding still works.
- Values like "A (not checked)" / "56.13 x 31.13 x 33.00" must fit their cells (shorter text, smaller font 9 pt min, or a wider merge that doesn't cover another cell).
- Do not break formulas: if a label cell is referenced by a formula or VBA (grep vba\ and tests\ for the address/text), update both.

## 4. Quick sweep — Designer and Purchase Summary
Anything else whose text spills over a non-empty neighbour, a header or off the right edge, or is cut off, fix the same way (shorter + Note,
wrap inside own cells with adequate fixed row height, or small widening). Known from the audit:
- Designer: H3:I3 unit note, AD24/AD40:AD43/AD60 house-style notes (wrap in their merge; widen row height is fine there — rows 24+ are below the BOM header on the right side),
  AD63 "Fork opening: …", AH35 "Retired - not used", B16 long BOM description (BOM descriptions are data — leave unless trivially fixable),
  A83:A97 reference notes (they spill into empty B..; wrap them into A:H merged rows or leave, your choice, report it).
- Purchase Summary: A3 PRICE WARNING (686 px), I9:I60 "Est. US retail avg — replace w/ quote" (cut off by next column), A22 "COMBINED MATERIAL COST".
Report anything you deliberately leave alone and why.

## 5. Revision and build
- Add `tests\build\revx_build.py` (model it on `revw_build.py`): copy `%TEMP%\revx\RevW_src.xlsm` -> `Lumber_Efficiency_Designer_Calculator_RevX.xlsm`,
  import all `vba\` modules, set `AppRev` to `="Rev X"`, run the Rev W fixes (must be idempotent) plus a new idempotent `ApplyRevXTextFit` (CrateOptions.bas or a new module),
  Generate the reference case (56.125 x 31.125 x 33, gap 0) and assert 44 pieces (C6 lumber 39 + P6 panels 5), OD 60 x 35 x 40.9375, Geometry OK,
  then select Designer A1, blank P8, and save through Excel (xl_safe).
- Code that checks `AppRev = "Rev W"` (CrateOptions.bas ~line 283) must also treat Rev X (and later) as Rev W+ — write a helper like `LayoutRevAtLeastW()`.
- The test "One revision constant, no stale Rev text" forbids any other `Rev <letter>` text in cells, shapes, headers or VBA when AppRev is Rev X:
  reword VBA comments/strings that say "Rev W" (procedure names like `RevWReapplyRetiredCells` are fine — no space).
- Tests: `tests\run_crate_tests.py` DEFAULT_WB -> RevX, `REV = "X"`; the Rev W-only cases (`REV == "W"`) must also run for X (use `REV in ("W", "X")`).
  Update tests for any label / wording change (status line text, T10 display, header labels). Add checks:
  status line value is <= ~70 characters and has a Note with the full text; T10 value still holds the full message; J9:M9 and rows 8–12 heights unchanged vs Rev W;
  no header label in J2:M11 / P2:AA7 is wider than its cell (use a simple char-count or the audit below).
- Update `tests\test_revw_checks.py` or add `tests\test_revx_checks.py` for the static checks (build script present, AppRev X, PROTECTED contains RevW).
- README: short "Rev X" section (what changed). Archive this pack into `_archive\fix_packs\` at the end.

## 6. Verify (you run these; I will re-run them)
1. `python tests\build\vba_compile_check.py Lumber_Efficiency_Designer_Calculator_RevX.xlsm` -> COMPILE OK
2. `python tests\build\make_sw_excel_module.py check`
3. `set NOPAUSE=1` then `python -X faulthandler tests\run_crate_tests.py Lumber_Efficiency_Designer_Calculator_RevX.xlsm` -> all PASS.
   If a COM call hangs >5 min, stop only YOUR python process, never Excel.
4. Overflow audit + screenshots (visible own Excel, temp copy, 100 % zoom):
   `python %TEMP%\revw\playtest_x.py "<repo>\Lumber_Efficiency_Designer_Calculator_RevX.xlsm" %TEMP%\revx\after RevX_after`
   Then read `%TEMP%\revx\after\RevX_after.json`: `overflow_designer` / `overflow_purchase` must have no "CUT OFF", "WRAPPED TOO TALL" or "#### / ERROR"
   entries in the areas above (J1:AA12, T10, status line, Purchase Summary A1:R60), and the views must show status_on_screen true.
   The Rev W baseline is in `%TEMP%\revx\before\RevX_before.json` for comparison.
5. Final report: what changed (plain words), tests, audit before/after counts, anything left alone.
