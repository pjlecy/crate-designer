# Crate Designer Calculator (Rev S)

An Excel workbook that designs a shipping crate or pallet around a product and produces
everything the shop needs to build it:

- a lumber and panel bill of materials sized from the product envelope;
- a **Cut List** (which cuts go on which stick of stock, and how each sheet is nested);
- a **Purchase Summary** (boards and sheets to buy, with cost);
- a **Layout** preview (top, front and side views);
- `Exports\sw_placement.csv`, which a SolidWorks macro turns into a 3D part.

Main file: `Lumber_Efficiency_Designer_Calculator_RevS.xlsm`.
`Lumber_Efficiency_Designer_Calculator_RevR.xlsm` is the previous release, kept unchanged
for reference. Older revisions and scripts are in `_archive\`.

## Requirements

- **Excel for Windows, Microsoft 365 or Excel 2024.** The workbook uses dynamic arrays and
  `LET` / `LAMBDA` / `MAP` / `REDUCE`, which Excel 2019 and 2021 do not fully have.
  Excel for Mac and Excel on the web cannot run the macros.
- Macros enabled. The easiest way is a **Trusted Location**:
  1. Excel → **File → Options → Trust Center → Trust Center Settings… → Trusted Locations**.
  2. **Add new location…**, pick this folder, tick *Subfolders of this location are also trusted*.
  3. Reopen the workbook. No yellow macro bar should appear.
  (If the file came from email or the internet, also right-click it → Properties → **Unblock**.)
- SolidWorks is optional and only needed for the 3D part (see `sw_macros\SW_REBUILD_STEPS.md`).

## One-page walkthrough

1. **Open** `Lumber_Efficiency_Designer_Calculator_RevS.xlsm` and go to **Designer Calculator**.
   Cream-filled cells are inputs; everything else is calculated.
2. **Job header** (top right, columns AD–AH): job #, customer, product description, date,
   designed by, product weight. These print on every page of the traveler.
3. **Product and crate inputs** (columns J–N, rows 2–11):
   - Length / Width / Height of the **product** in inches (Height 0 = pallet only) and the air gap per side.
   - Skid (stringer) profile and quantity; top and bottom deck boards (blank qty = automatic).
   - Floor sheet, wall and lid material (`(none)` leaves that panel off; open walls get diagonals).
   - **Max top header spacing** (K10): the shop standard spacing for floor and lid headers.
     It is intentionally blank; while blank the floor gets end headers only and a warning shows.
   - Allow lay-down (M10): lets a tall part be laid on its side. Off by default.
   - Top gap and bottom cushion (K11, M11) if they differ from the side gap.
   Bad values (negative size, gap over 24 in, and so on) are rejected with a message and
   nothing is changed. Kerf (D3) must be 0 to 0.5 in; a bad entry is put back to the last good value.
4. **Shop standards** (Designer AD13:AH23, *SHOP STANDARDS - INPUT*). These are shop rules the
   workbook must not guess, so they ship blank. While a cell is blank, Generate shows a warning
   in T10 and that rule is not applied:

   | Cell | Name | Used for |
   |---|---|---|
   | AH14 | `GroundClear` | Ground clearance below sheathing (in): the sheathing bottom never goes lower |
   | AH15 | `BaseNailSpacing` | Nail spacing (in) along the sheathing-to-base nail line (hardware BOM count) |
   | AH16 | `ScabLenFactor` | Splice scab / gusset length as a multiple of the member depth |
   | AH17 | `GussetThick` | Plywood gusset thickness (in) for lighter members (blank = solid scabs) |
   | AH18 | `SpliceFastPerSide` | Fasteners per side of each splice joint (hardware BOM count) |
   | AH19 | `SpliceFastType` | Text note: clinched nails or bolts |
   | AH20 | `SpliceKeepOut` | Minimum distance of a joint from member ends, fork openings, load and lift points |
   | AH21 | `SpliceStagger` | Minimum stagger between joints of adjacent parallel members (and laminated layers) |
   | AH22 | `LiftPoints` | Lift / tie-down points, inches in from each end along the long side |
   | AH23 | `LamLayerProf` | Layer profile for a laminated built-up skid (blank = splice the skid instead) |

5. Press **Generate**. Check the summary dialog and the warnings box (T10): splices and
   laminated skids for members longer than stock, lid/floor sheet joints that miss a header,
   reorientation, header spacing, blank shop standards.
   - **Wall sheathing** runs down past the floor and covers the outer face of the perimeter base
     member: walls along the skids lap the outer skids, the other walls lap the end headers
     (so the fork openings under the end headers stay clear). The bottom edge is flush with the
     bottom of that member but never below the ground clearance (AH14). With AH14 blank, sheathing
     is never run onto a skid that sits on the ground. The base sits inside the sheathing, so the
     outside size does not change. The panel BOM notes say what each wall laps.
   - **Members longer than stock:** longer stock is used when it is active on Stock Lumber. A skid
     can instead be a laminated built-up skid (AH23) with staggered layer joints. Otherwise each
     member gets at most one square butt splice with scabs (skids / headers: solid lumber of the
     same profile) or plywood gussets (lighter members, AH17) on both faces, centred on the joint.
     Joints stay clear of the keep-outs and are staggered between adjacent members. When no legal
     spot exists the line says **needs longer stock**. Perimeter skids, end headers and outer top
     deck boards cannot be scabbed because the sheathing covers their outer face. The split
     member stays as two cut pieces tagged with the splice ID (`SP1`, …); scab / gusset lines and
     fastener counts are added to the BOMs (fasteners in the **Hardware BOM**, AD25:AH32).
6. Review the results:
   - **Cut List** – stick-by-stick lumber cuts and the sheet nesting (with a diagram on Designer).
     Lines longer than any active stock are listed as **EXCEEDS** rows at the end ("exceeds
     stock, splice or longer stock", or "no active stock for this profile") and counted in G3:H3
     instead of being left out. When the Designer packs a profile on mixed stock lengths
     (G = *Mixed*), the Cut List uses the same board-by-board stock plan (hidden Designer
     column AC, e.g. `144|96`), so Cut List, Designer and Purchase always agree.
   - **Purchase Summary** – what to buy. Prices come from **Stock Lumber** and **Stock Sheets**;
     set the *Prices as of* date there (a warning shows when it is missing or over 90 days old,
     and for stock marked *price TBD*).
   - **Layout** – a preview only; verify the model in SolidWorks.
7. **Print traveler** (button under the job header) sets up Designer (inputs, BOMs, job header
   block and panel nest map / diagrams), Cut List, Purchase Summary and Layout to fit one page
   wide with repeating headers and opens the print preview.
8. **Save job** writes `Jobs\<job #>.json` with the job header, every input and the BOM as shown
   (generated, hand-edited or imported); **Load job** restores all of it. Pressing Generate after
   a load rebuilds the BOM from the inputs and replaces any hand edits.
9. Optional: **Export to SolidWorks** writes `Exports\sw_placement.csv` and runs the SolidWorks
   macro if it has been built. A hand edit to the lumber / panel BOM or the kerf after Generate
   marks the Layout and the export **STALE** (Layout B3, Designer P8); export is refused until
   Generate is pressed again.

Instead of Generate you can **Import SW BOM** (a SolidWorks cut list / BOM as .xlsx or .csv).
It asks before replacing the current BOM, reports dropped or skipped lines, and uses the
*SW import units* cell (G3, default `in`) when the file has no unit column. Examples are in
`tests\fixtures\`. **Clear All** empties the BOM, Cut List, Purchase and the layout.

## Folder layout

| Path | What |
|---|---|
| `Lumber_Efficiency_Designer_Calculator_RevS.xlsm` | Current workbook |
| `Lumber_Efficiency_Designer_Calculator_RevR.xlsm` | Previous release (read-only reference) |
| `Exports\` | `sw_placement.csv` and SolidWorks output (rewritten on every Generate) |
| `Jobs\` | Saved jobs (`.json`) |
| `sw_macros\` | SolidWorks macro source and rebuild steps |
| `sw_profiles\` | Weldment profile list (`profile_map.csv`) and profile files |
| `docs\` | Geometry and SolidWorks notes |
| `vba\` | **Master copy of the workbook's VBA** (one file per module; edit here) |
| `tests\` | Regression tests (`run_tests.bat`), test cases, fixtures, build scripts |
| `_archive\` | Older revisions, corrupt backups, legacy scripts |
| `_archive\cursor\` | Fix-pack instructions (`CURSOR_*.md`) and Cursor run logs this revision was built from |

### VBA source

`vba\` is the single master copy of the VBA. To put it into the workbook run
`python tests\build\sync_vba.py push Lumber_Efficiency_Designer_Calculator_RevS.xlsm`
(backup first, saves only if every module round-trips). `tests\build\vba\` is **generated**
(gitignored): `sync_vba.py check <xlsm>` exports the workbook's modules there and reports any
module that differs from `vba\`. The test run does the same check. Build scripts from earlier
packs (`pack1`–`pack3b`) are kept for history.

The revision shown in every title comes from one workbook name, `AppRev` (`="Rev S"`).

## Tests

`tests\run_tests.bat` (needs Python 3 with `pywin32`) opens a temporary copy of the Rev S
workbook, runs every case in `tests\cases.csv` plus import, clear, job save/load (with a
hand-edited BOM), stale-export, kerf validation, Cut List, revision and print checks, and writes a
PASS/FAIL report to `tests\results\<timestamp>.md`. The report starts with the headline numbers
of the saved workbook (with its SHA-256). The workbook itself is never saved by the tests.

- `cases.csv` rows starting with `#` are the hand calculations behind the `exp_*` columns.
- The `overrides` column gives test-only shop standards (e.g. `SpliceKeepOut=6`); they are
  passed to the VBA in memory (`SetTestInputOverrides`) and never written to AH14:AH23, which
  the tests check stay blank.
- `python tests\run_crate_tests.py --only "<regex>"` runs a subset (report in `tests\results\partial\`).

## Known limits

- The design is geometric, not structural: no load or stress check. Product weight is recorded
  and printed but does not size anything. Skid and header sizes are the designer's choice.
- Up to 30 lumber lines and 30 panel lines on Designer; an import with more reports what it dropped.
- Splices are placed by geometric rules only (keep-outs, stagger, one per member); there is no
  structural check of the scab or fasteners. Scabs and gussets are in the BOM but are not modelled
  in the SolidWorks export (the split member is). Scab clearance to the sheathing is checked for
  base members only; frame rails / stiles / posts are not clash-checked. While the splice INPUT
  cells are blank, over-length members fall back to equal pieces flagged "needs a splice".
- Imported BOM lines longer than stock are split into equal pieces (no geometry to place a splice).
- Laminated skid layer joints respect the end keep-out and stagger, not the load / lift keep-outs.
- Sheet nesting is a fast shelf heuristic, not an optimal nest.
- Stock prices are ballpark; new sizes (4x6, Plywood 1/4, 3/8, 5/8, OSB 1/2) are *price TBD*.
  Grade and ISPM-15 columns on Stock Lumber are blank until filled in.
- The Layout sheet is a 2D preview. The SolidWorks macro source was updated for Rev S but has
  **not been run in SolidWorks yet**; follow `sw_macros\SW_REBUILD_STEPS.md` once.
- Windows desktop Excel only (see Requirements).
