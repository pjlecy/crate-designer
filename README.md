# Crate Designer Calculator (Rev T)

An Excel workbook that designs a shipping crate or pallet around a product and produces
everything the shop needs to build it:

- a lumber and panel bill of materials for the **house-style crate** (below), sized from the
  clear inside dimensions;
- a **Cut List** (which cuts go on which stick of stock, and how each sheet is nested);
- a **Purchase Summary** (boards and sheets to buy, with cost);
- a **Layout** preview (top, front and side views);
- `Exports\sw_placement.csv`, which a SolidWorks macro turns into a 3D part.

Main file: `Lumber_Efficiency_Designer_Calculator_RevT.xlsm`.
`Lumber_Efficiency_Designer_Calculator_RevS.xlsm` (Rev S, the pre-house-style frame) and
`Lumber_Efficiency_Designer_Calculator_RevR.xlsm` are earlier releases, kept unchanged for
reference. Older revisions and scripts are in `_archive\`.

## House style (Rev T)

Every generated crate uses the construction of Peter's reference crate
(`reference\crate_style_spec.md`, `reference\crate_pack5_house_style_rules.md`,
`reference\weldment_bom.csv`, `reference\crate example.STEP`):

- **Skids**: two 2x6 laid flat and stacked (3.0 in high) running across the width, one flush with
  each end and the rest evenly spaced (at most `P_skid_max` apart, at least 3).
- **Stringers**: 2x6 flat along the length on top of the skids, the outer two flush with the inside
  face of the side sheathing (at most `S_str_max` apart, at least 3).
- **Deck**: 2x6 flat across the width on the stringers, cut to the clear width, evenly gapped
  (at least `g_min`). With `g_max` set and exceeded, the middle gap takes one ripped filler board.
- **Side walls** run the full outside length from the skid tops and wrap the end walls. **End walls**
  sit on the stringers between the side sheathing. Sheathing is OSB 7/16 by default.
- **Wall frames**: flat 2x4 **outside** the sheathing, rails running through and verticals between
  them (clear runs at most `S_vert_max` / `H_rail_max`). Open walls (N4 `(none)`) get diagonals in
  every bay; sheathed walls get them when *Diagonal bracing* is `Yes`.
- **Lid**: one sheet capping the walls, flat 2x4 long cleats (full length) and cross cleats between
  them on top. *Stackable lid* adds 2x4 joists on edge under the sheet.
- Outside = clear + 2 × (1.5 + sheathing) in plan; height = skid + 3 + clear height + lid sheet + 1.5.
  The reference size (inside 56.125 × 31.125 × 33) gives 60 × 35 × 40.9375 and exactly the
  44 bodies of the reference weldment BOM.
- The long side always runs along the crate length (X); a width entered larger than the length is
  swapped and noted.

Rev T no longer builds 4x4 stringers, floor headers, top deck boards, floor sheets, 1x4 cleats,
corner posts or 2x3 lid headers.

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

1. **Open** `Lumber_Efficiency_Designer_Calculator_RevT.xlsm` and go to **Designer Calculator**.
   Cream-filled cells are inputs; grey cells are outputs or retired inputs.
2. **Job header** (top right, columns AD–AH): job #, customer, product description, date,
   designed by, product weight (AE7, also used for the weight tier). These print on every page
   of the traveler.
3. **Product and crate inputs** (columns J–N, rows 2–11):
   - Length / Width / Height of the **product** in inches (Height 0 = pallet only) and the air gap per side.
   - Wall and lid material (N4, N5; `OSB 7/16` by default, `(none)` leaves that panel off).
   - Allow lay-down (M10): lets a tall part be laid on its side. Off by default.
   - Top gap and bottom cushion (K11, M11) if they differ from the side gap.
   - K4:K7 and M4:M6 now **show** the house-style result: skids, fork gap, stringers, deck boards,
     deck gap, skid height and weight tier.
   Bad values (negative size, gap over 24 in, and so on) are rejected with a message and
   nothing is changed. Kerf (D3) must be 0 to 0.5 in; a bad entry is put back to the last good value.
4. **HOUSE STYLE INPUTS** (Designer AD34:AH58). Reference values are filled in where the reference
   crate fixes them; shop / engineering limits ship blank. A blank limit is never guessed: Generate
   shows a note or warning in T10 and that check is skipped.

   | Cell | Name | Meaning | Default |
   |---|---|---|---|
   | AH35 | `SkidBuild` | Skid build: 2-ply 2x6 (3.0 in), 3-ply 2x6 (4.5), 4x6 flat (3.5) | 2-ply 2x6 |
   | AH36 | `ForkHMin` | fork_h_min: lowest fork-entry height (in); a lower skid gives a warning | blank |
   | AH37 | `ForkGapMin` | fork_gap_min: least clear gap between skids (in); "skids crowd fork entry" | blank |
   | AH38 | `PSkidMax` | P_skid_max: max skid centre spacing (in) | 27.25 |
   | AH39 | `SStrMax` | S_str_max: max stringer centre spacing (in) | 12.8125 |
   | AH40 | `SVertMax` | S_vert_max: max clear run between wall verticals (in) | 53 |
   | AH41 | `HRailMax` | H_rail_max: max clear height between wall rails (in) | 29 |
   | AH42 | `SLidMax` | S_lid_max: max clear run between lid cross cleats (in) | 56.125 |
   | AH43 | `SLidShortMax` | S_lid_short_max: max clear run between lid long cleats (in) | 28 |
   | AH44 | `DeckGapMin` | Deck g_min (in) | 0.1 |
   | AH45 | `DeckGapMax` | Deck g_max (in); above it one ripped filler board | blank |
   | AH46 | `DeckFit` | Deck fit clearance: deck length = clear width − this (in) | 0 |
   | AH47 | `DiagBracing` | Diagonals in every wall bay of sheathed walls | No |
   | AH48 | `StackLid` | Stackable lid (2x4 joists on edge under the lid sheet) | No |
   | AH49 | `LidJoistMaxSp` | Stackable-lid joist max centre spacing (in); blank = end joists only | blank |
   | AH50 | `TierWA` | Tier A max gross weight W_A (lb); blank = weight not checked | blank |
   | AH51 | `TierWB` | Tier B max gross weight W_B (lb) | blank |
   | AH52 | `TierWC` | Tier C max gross weight W_C (lb); heavier = "engineer it" | blank |
   | AH53 | `TierTB` | Tier B sheathing thickness t_B (in) | blank |
   | AH54 | `TierTC` | Tier C sheathing thickness t_C (in) | blank |
   | AH55 | `FastType` | Sheathing-to-frame fastener type (blank = no fastener line) | blank |
   | AH56 | `FastSpacing` | Fastener spacing along each frame member (in) | blank |
   | AH57 | `SpeciesGrade` | Lumber species / grade (text in the notes) | blank |

   Skid build, diagonals and stackable lid are saved with a job; the other house-style limits are
   shop-wide and are only recorded in the job file.
5. **Shop standards** (Designer AD13:AH23) for splices, blank until the shop sets them:
   `ScabLenFactor` (AH16), `GussetThick` (AH17), `SpliceFastPerSide` (AH18), `SpliceFastType` (AH19),
   `SpliceKeepOut` (AH20), `SpliceStagger` (AH21), `LiftPoints` (AH22).
6. Press **Generate**. Check the summary dialog and the warnings box (T10): fork height and fork
   gap, weight tier, blank limits, splices, panel seams, reorientation.
   - **Members longer than stock:** longer stock is used when it is active on Stock Lumber.
     Otherwise each member gets one square butt joint: skid plies are staggered so the other plies
     bridge each joint; stringer and deck joints sit over a skid / stringer; wall rails and lid
     cleats get one solid scab on the outside (two on open frames). Joints stay clear of the
     keep-outs and are staggered between neighbours. When no legal joint exists the line says
     **needs longer stock**. The split member stays as two cut pieces tagged `SP1`, …; scab lines
     and fastener counts are added to the BOMs (fasteners in the **Hardware BOM**, AD25:AH32).
   - **Panels larger than the stock sheet** are split on frame members, which become 2x6
     (BOM lines "… at panel seam").
   - A design that breaks a hard rule (for example a span limit left blank) shows **DESIGN FAIL**
     in T10 and P10 and leaves the BOM as it was.
7. Review the results:
   - **Cut List** – stick-by-stick lumber cuts and the sheet nesting (with a diagram on Designer).
     Lines longer than any active stock are listed as **EXCEEDS** rows at the end and counted in
     G3:H3. When the Designer packs a profile on mixed stock lengths (G = *Mixed*), the Cut List
     uses the same board-by-board stock plan, so Cut List, Designer and Purchase always agree.
   - **Purchase Summary** – what to buy. Prices come from **Stock Lumber** and **Stock Sheets**;
     set the *Prices as of* date there.
   - **Layout** – a preview only; verify the model in SolidWorks.
8. **Print traveler** (button under the job header) sets up Designer, Cut List, Purchase Summary
   and Layout to fit one page wide with repeating headers and opens the print preview.
9. **Save job** writes `Jobs\<job #>.json` with the job header, every input and the BOM as shown
   (generated, hand-edited or imported); **Load job** restores all of it. Pressing Generate after
   a load rebuilds the BOM from the inputs and replaces any hand edits.
10. Optional: **Export to SolidWorks** writes `Exports\sw_placement.csv` and runs the SolidWorks
    macro if it has been built. A hand edit to the lumber / panel BOM or the kerf after Generate
    marks the Layout and the export **STALE** (Layout B3, Designer P8); export is refused until
    Generate is pressed again.

Instead of Generate you can **Import SW BOM** (a SolidWorks cut list / BOM as .xlsx or .csv).
It asks before replacing the current BOM, reports dropped or skipped lines, and uses the
*SW import units* cell (G3, default `in`) when the file has no unit column. Examples are in
`tests\fixtures\`. **Clear All** empties the BOM, Cut List, Purchase and the layout.

## Retired inputs (Rev T)

These cells are greyed, locked and labelled RETIRED; their workbook names are kept so old job
files and formulas do not break, but Generate ignores them.

| Cell | Was | Why |
|---|---|---|
| K4 / M4 | Skid profile / qty | Skids are the house-style skid build (AH35); K4 / M4 now show skids and fork gap |
| K5 / M5 | Top deck profile / qty | Stringers and deck are always 2x6; K5 / M5 now show their counts |
| K6 / M6 | Bottom deck profile / qty | No bottom deck; K6 / M6 now show deck gap and skid height |
| K7 | Floor sheet | No floor sheet; K7 now shows the weight tier |
| K10 | Max top header spacing | No floor / lid headers; spans come from the HOUSE STYLE INPUTS |
| AH14 | `GroundClear` | Side sheathing starts on the skids, end sheathing on the stringers |
| AH15 | `BaseNailSpacing` | Replaced by `FastType` / `FastSpacing` (AH55, AH56) |
| AH23 | `LamLayerProf` | Skids are 2x6 plies; long plies are spliced with staggered joints |

## Folder layout

| Path | What |
|---|---|
| `Lumber_Efficiency_Designer_Calculator_RevT.xlsm` | Current workbook (house style) |
| `Lumber_Efficiency_Designer_Calculator_RevS.xlsm` | Previous release (read-only reference) |
| `Lumber_Efficiency_Designer_Calculator_RevR.xlsm` | Older release (read-only reference) |
| `reference\` | Peter's reference crate: spec, rules, weldment BOM, STEP model, renders |
| `Exports\` | `sw_placement.csv` and SolidWorks output (rewritten on every Generate) |
| `Jobs\` | Saved jobs (`.json`) |
| `sw_macros\` | SolidWorks macro source and rebuild steps |
| `sw_profiles\` | Weldment profile list (`profile_map.csv`) and profile files |
| `docs\` | Geometry contract (`SW_EXPORT_GEOMETRY.md`) and SolidWorks notes |
| `vba\` | **Master copy of the workbook's VBA** (one file per module; edit here) |
| `tests\` | Regression tests (`run_tests.bat`), test cases, fixtures, build scripts |
| `_archive\` | Older revisions, workbook backups (gitignored), legacy scripts, scratch files |
| `_archive\cursor\` | Fix-pack instructions (`CURSOR_*.md`) and Cursor run logs |

### VBA source

`vba\` is the single master copy of the VBA. To put it into the workbook run
`python tests\build\sync_vba.py push Lumber_Efficiency_Designer_Calculator_RevT.xlsm`
(backup first, saves only if every module round-trips), or rebuild the whole Rev T sheet setup
with `python tests\build\pack5_build.py Lumber_Efficiency_Designer_Calculator_RevT.xlsm`
(pushes `vba\`, lays out the HOUSE STYLE INPUTS block and retired cells, generates reference crate
(a) and saves only if it comes out 60 × 35 × 40.9375). `tests\build\vba\` is **generated**
(gitignored): `sync_vba.py check <xlsm>` exports the workbook's modules there and reports any
module that differs from `vba\`. The test run does the same check.
`tests\build\vba_compile_check.py <xlsm>` compiles `vba\` in a temporary copy, and
`tests\build\scenario_probe.py <xlsm> "K2=..;M2=.." ["overrides"]` generates one case in a
temporary copy and prints the BOM and SW rows. None of these tools delete files; temporary copies
stay in `%TEMP%`.

The revision shown in every title comes from one workbook name, `AppRev` (`="Rev T"`).

## Tests

`tests\run_tests.bat` (needs Python 3 with `pywin32`) opens a temporary copy of the Rev T
workbook, runs every case in `tests\cases.csv` plus import, clear, job save/load (with a
hand-edited BOM), stale-export, kerf validation, Cut List, revision and print checks, and writes a
PASS/FAIL report to `tests\results\<timestamp>.md`. The report starts with the headline numbers
of the saved workbook (with its SHA-256). The workbook itself is never saved by the tests.

- `cases.csv` rows starting with `#` are the hand calculations behind the `exp_*` columns.
  Crate (a) is checked body by body against the reference spec positions.
- The `overrides` column gives test-only values (e.g. `SpliceKeepOut=6`, `ForkGapMin=24`); they are
  passed to the VBA in memory (`SetTestInputOverrides`) and never written to the workbook. The run
  checks at the start and end that the shop standards are blank and the HOUSE STYLE INPUTS hold
  their defaults.
- Checks and rows made obsolete by Rev T are kept under `# RETIRED (pack 5)` in `cases.csv` and in
  the report's RETIRED section.
- `python tests\run_crate_tests.py --only "<regex>"` runs a subset (report in `tests\results\partial\`).

## Known limits

- The design follows the house-style rules; it is not a structural analysis. The weight tiers only
  check the construction against the limits you enter (W_A, W_B, W_C, t_B, t_C); blank limits mean
  the weight is not checked. There is no load-point or centre-of-gravity handling.
- Tier C asks for 2x6 stringers on edge; Rev T warns but does not generate them.
- Tier B / C skid build and sheathing are warned about, not changed automatically.
- Diagonals are modelled on the frame centreline plane, so in the SolidWorks export their bodies
  overlap the rails and verticals they are cut to fit between (the BOM length is the bay diagonal).
- Stackable-lid joists have no blocking.
- Panel seams are placed for the largest active stock sheet of the material (48 × 120 for OSB 7/16
  in the stock table; 96 × 48 when the material is not stocked), not always the 48 × 96 sheet.
- Up to 30 lumber lines and 30 panel lines on Designer. A very large or heavily spliced crate
  can need more; the extra lines are dropped with a warning.
- Splices are placed by geometric rules only (keep-outs, stagger, one per member); there is no
  structural check of the scab or fasteners. Scabs are in the BOM but not modelled in the
  SolidWorks export (the split member is). While the splice INPUT cells are blank, over-length
  members fall back to equal pieces flagged "needs a splice".
- Imported BOM lines longer than stock are split into equal pieces (no geometry to place a splice).
- Sheet nesting is a fast shelf heuristic, not an optimal nest.
- Stock prices are ballpark; some sizes are *price TBD*. Grade and ISPM-15 columns on Stock
  Lumber are blank until filled in.
- The Layout sheet is a 2D preview. The SolidWorks macro source was updated for Rev T and T.1
  (named bodies, folders, weldment cut list) but has **not been run in SolidWorks yet**; follow
  `sw_macros\SW_REBUILD_STEPS.md` once.
- Windows desktop Excel only (see Requirements).
