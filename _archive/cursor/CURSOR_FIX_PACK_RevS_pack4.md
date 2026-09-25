# Cursor fix pack 4: wall lap, splices, and Will's RevS leftovers (2026-09-25)

Work in `Lumber_Efficiency_Designer_Calculator_RevS.xlsm`. Same hard rules as before: never touch RevR, no openpyxl saves, save only when every edit succeeds, move files and never delete them. Commit before and after. Where a rule depends on the shop's standard, add an INPUT cell with a clear label. Leave it blank and show a warning until Peter fills it in. Never hard-code a guess.

## A. Wall sheathing over the base (from Mech)
- Side and end sheathing extends down past the floor deck and covers the face of the perimeter base member on that side (side skid or end header). The bottom edge sits flush with the bottom of that member.
- Never extend the sheathing to the bottom of the skids. Add INPUT "Ground clearance below sheathing (in)".
- Keep fork-entry openings clear: trim or skip the sheathing there and flag it.
- Wall panel height = base overlap + clear H + top structure. Update the panel nest, BOM, Layout, and SW export.
- Add a nail line into the base member, with INPUT "Base nail spacing (in)", and put the fastener count in the BOM.

## B. Splices (from Mech)
- First try to avoid a splice: longer stock, or for skids a laminated built-up skid with staggered layer joints. Splice only when neither works.
- The joint is a square butt with scabs on BOTH faces. Skids and headers get solid-lumber scabs the same depth as the member, and scab length = INPUT "Scab length (x member depth)", centered on the joint. Lighter members may use plywood gussets on both faces instead (INPUT gusset thickness, same length rule).
- Fasteners: INPUT count per side of the joint (a text note for clinched versus bolted is fine).
- Placement: at most 1 splice per member. Keep it at least INPUT distance from fork-entry zones, load points, lift and tie-down points, and member ends. Stagger splices in adjacent parallel members by at least INPUT so they don't line up across the crate. If there's no legal spot, fail with "needs longer stock".
- BOM: add scab or gusset pieces (profile, length, qty 2 per splice) plus fasteners. The split member stays as 2 cut pieces tagged with a splice ID.

## C. Will's RevS leftovers
1. Remove the stale revision text: J8 "Rev R", the Cut List title "Rev O" (hard-coded in the VBA, so fix it there), the Stock sheet titles "Rev M", and A58 pointing to a missing Instructions sheet. Use one revision constant or a named cell everywhere.
2. Remove the old dropdowns at AE9 and AE10.
3. Hand edits to the lumber BOM or kerf must mark Layout and the SW export stale.
4. Save job also stores a hand-edited or imported BOM, and load restores it.
5. The traveler's Designer page includes the job-header block and the nest map, and add Layout as a traveler page.
6. Move the Cursor run logs and CURSOR_*.md files into `_archive\cursor\`. Make `tests\build\vba` a generated output (gitignored) so there's one master copy of the VBA, and document which copy that is in the README.

## D. Tests
Add cases to `tests\cases.csv` and checks to the harness for: wall panel bottom flush with the base member bottom and above ground clearance; no sheathing across fork openings; each splice has 2 scabs, is at least 1 per member, is clear of the keep-out zones, and is staggered; "needs longer stock" when there's no legal spot; stale flag after a BOM edit; job round-trip with an edited BOM; and no "Rev O/M" text anywhere. When INPUT cells are blank, the tests should use a test-only value from `cases.csv`, never write it into the workbook.

## Report back
Done and not done, the new INPUT cells (sheet and address), the latest `run_tests.bat` result table, commits, and RevR unchanged.

## E. Test hardening and Cut List edge cases (from Auditor's check of RevS)
1. The Cut List fallback: when Designer column G is "Mixed" or blank for a profile, the old MIN(stock >= cut) fallback still runs. Make it use the same per-profile stock length Designer packed with, and add a test case where G is Mixed.
2. The new Cut List mask silently drops lines longer than the longest active stock. Show them instead, flagged "exceeds stock, splice or longer stock", and count them.
3. Every test group needs at least one HARD-CODED, independently computed expected value, not just "sheet A equals sheet B". Current RevS baselines verified by Auditor: 48x40x36 gap 0 gives 15 boards (1x4 3@120, 2x3 1@96, 2x4 5@120, 2x6 4@120, 4x4 2@144), K13 = 14.28% (41.125/288), clear 48x40x36, outside 52.5x44.5x47.5; gap 2 gives clear 52x44x38; 24x24x60 gives 10 boards. Recompute them by hand if pack 4 legitimately changes the parts list (wall lap will), and write the new expected values into cases.csv with a comment explaining the math.
4. Test the kerf validation for real (set values WITH events and validation on, so -0.1 and 0.51 are rejected and 0, 0.125, and 0.5 are accepted), and test K13.
5. Lay-down tests must compute the expected reoriented size themselves, not read it from T10. "Orientation unchanged" must compare actual dimensions. Kerf cases must assert that the kerf is actually applied.
6. Test reports must read headline numbers from the FINAL workbook, never from interim pack reports.
