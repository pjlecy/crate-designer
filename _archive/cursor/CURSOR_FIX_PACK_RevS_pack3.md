# Cursor fix pack 3: leftovers, shop features, and the test loop (2026-09-25)

Run this after packs 1 and 2. It uses the same RevS workbook and the same hard rules: never touch RevR, no openpyxl saves, save only when every edit succeeds, restore the macro security settings afterward, and back up before starting (`..._RevS_pre-pack3.xlsm`).

## A. Leftovers from Will's review
1. `Designer!AI2` = "SILENT" is a leftover test flag. Clear it so Generate confirms before replacing the BOM and shows a result message. Keep a silent mode ONLY for the test script, passed as a parameter rather than stored in a cell.
2. The Cut List clear stops at row 500, and rows 501 to 2254 still hold an old 197-sheet OSB job. Clear to the real used range, and remove those stale rows.
3. Clear All and Import SW BOM must rebuild SW Export, Layout, and `Exports\sw_placement.csv` (or clearly mark them "stale, regenerate"). Fix the Clear All nest refresh no-op (the `gNestRefreshing` flag).
4. Import SW BOM: confirm before it wipes the BOM, and warn with a count when lines past the table limit are dropped (or grow the table). Treating any value of 400 or more as mm is wrong. Use an explicit units cell or the BOM's own units, and default to inches.
5. Sync the dropdowns with the stock tables. 4x6 is offered but not stocked, and plywood 1/4, 3/8, 5/8 and OSB 1/2 are offered for walls and lids but are missing from Stock Sheets. Either add those items to the stock tables (marked "price TBD") or remove them from the dropdowns. Add 1x6 to ProfThick, ProfFace, LayProf, the macro's ProfileWH, and `profile_map.csv`. Then add a check that fails when any dropdown item has no stock row.
6. `Cut List!M3` points at N6 but should point at P6 (lid material). The view buttons should hide the real AJ:AN nest block, not the dead AD:AH block.
7. Anything over 144": warn clearly that the member exceeds stock length and needs a splice. A splice feature isn't needed yet.
8. The Layout preview says "matches SolidWorks". Change it to "preview, verify in SolidWorks".

## B. Shop features
1. Input validation on length, width, height, gap, and weight: positive numbers with sane maximums, and clear messages.
2. A job header on Designer: job #, customer, product description, date, designed by, and product weight. Carry it onto every printout.
3. A printable traveler: set print areas and page setup for Cut List and Purchase (fit to width, headers repeat), plus a "Print traveler" button.
4. Save and load jobs: save the inputs and job header to a small CSV or JSON per job in `Jobs\`, and load them back.
5. Add Grade and "ISPM-15 heat treated" columns to the lumber stock table, carried to Purchase. Leave the values blank for Peter to fill.
6. A price date cell on the stock tables, with a warning when prices are more than 90 days old.
7. Write `README.md`: what it is, the Excel versions it needs (Windows M365 or Excel 2024), how to trust the macros (Trusted Location), a one-page walkthrough, and known limits.

## C. Folder cleanup (move, never delete)
Move RevA through RevQ, the corrupt backups, the old `_inject_*`/`_fix_*`/`_patch_*`/`_debug_*` scripts, and `__pycache__` into `_archive\`. Keep in the root only the current RevS, `README.md`, `sw_macros\`, `sw_profiles\`, `docs\`, `Exports\`, `Jobs\`, `tests\`, and the fix packs.

## D. Repeatable test loop (so Peter can test over and over)
Create `tests\run_crate_tests.py` (Excel COM, pywin32). It opens a COPY of RevS, never the real file, runs Generate in silent test mode for each case below, reads the outputs, and writes `tests\results\<timestamp>.md` with PASS/FAIL per check. Also make `tests\run_tests.bat` so Peter can double-click it.

Cases: 48x40x36 gap 0; 48x40x36 gap 2; 24x24x60 lay-down off; 24x24x60 lay-down on; 96x48x48; 150x40x40 (splice warning); kerf 0 and 0.125; each wall/lid material.

Checks per case:
- The clear opening is at least the product plus 2 x gap.
- No top deck member sits over empty space (every board crosses at least 2 headers).
- Cut List board count and stock lengths match Designer E6 and Purchase.
- Waste% is between 0 and 100.
- No panel piece goes past the sheet edge.
- No dropdown item is missing from stock.
- Orientation is unchanged when lay-down is off.
- Every row in `sw_placement.csv` has members with nonzero size.
- No #REF, #NAME, or #VALUE anywhere.

Test cases live in `tests\cases.csv`, so Peter can add rows without touching code.

## E. Local version history
If there's no `.git` here, run `git init` (local only, no remote). Add a `.gitignore` for `__pycache__`, `~$*`, and `tests\results\`, then commit after each pack with a clear message. That way every test round can be compared or rolled back.

## F. SolidWorks (HOLD until Peter has SolidWorks open this afternoon)
Don't do this now. Just write `sw_macros\SW_REBUILD_STEPS.md` covering:
- Import `ExportCrateWeldment.bas` (rename the current text .swp to .bas), then save it from SolidWorks as a real .swp.
- Fix panels to use real sheet thickness (bring over the PanelThickness fix from `_review_vba`), build diagonals as angled members, and set the floor z above the skids.
- Make the macro read `profile_map.csv`, or document how to make the .sldlfp profiles.
- Stop depending on `crate_root.txt` holding Peter's own path (use the workbook's folder).
- Then do one end-to-end test: Generate, Export, and check the part in SolidWorks.
Code changes in the .bas that don't need SolidWorks running can be made now.

## Report back
Items done and not done, the first `run_tests.bat` result table, the git commit list, and confirmation that RevR is unchanged.
