# Crate Designer (Rev AF)

An Excel VBA workbook that designs a shipping crate or pallet around a product and produces
everything the shop needs to build it:

- a lumber and panel bill of materials for the **house-style crate** (below), sized from the
  clear inside dimensions;
- a **Cut List** (which cuts go on which stick of stock, and how each sheet is nested);
- a **Purchase Summary** (boards and sheets to buy, with cost);
- a **Layout** preview (top, front and side views);
- **Export to SolidWorks**, which builds a 3D weldment part (and writes `Exports\sw_placement.csv`).

**Current release:** `Lumber_Efficiency_Designer_Calculator_RevAF.xlsm`

To run it, copy this whole folder to a normal local path (all paths are folder-relative, so it
works on another PC) and follow `READ ME FIRST.txt`. In short: unblock the `.xlsm` if Windows
blocked it, enable macros, enter the inside dimensions, press Generate, then start SolidWorks
and press Export to SolidWorks. Do not open or save the `.xlsm` with openpyxl. See also
`FIRST_RUN_NEW_PC.md`.

Earlier workbooks (Rev W through Rev AE) stay in the repo root for history. Rev R–Rev U and
older revisions are under `_archive\`. The test harness defaults to Rev AF when present.

## Crate Designer Studio (Standalone Desktop & Web App)

Alongside the Excel workbook, `crate_engine` and `crate_app` provide a standalone pure-Python
crate engineering engine and Windows desktop/browser studio (`pywebview` + FastAPI):

- **Interactive Studio UI**: `3D & Overview` (hardware-accelerated WebGL viewer, part inspector,
  layers & explode slider), `BOM & Hardware` (3D cross-highlighting), `Cut Plan & Diagrams`
  (SVG stock/sheet nesting), `Purchase & Stock` (editable shop catalog), and printable
  `Shop Traveler` (with custom company branding & ISPM-15 stamp).
- **Engineering & Framing**: Rev AF parity engine plus smart wall framing (`studs_through` on
  3+ rail walls, `36"` tall-wall stud cap, `Auto` wall-frame profile sizing, on-edge `2x4`
  stackable lid ledgers, and optional `(none)` stringers / deck-on-skids).
- **Multi-CAD & Exports**: Native COM/CLI builders for SolidWorks (`.SLDPRT`/`.SLDDRW`),
  FreeCAD (`.FCStd`), Inventor, Solid Edge, AutoCAD, and Rhino (`.3dm`), plus AP214 `.step`,
  3D/2D `.dxf`, `.stl`, `.obj`, `.xlsx`, and `.csv`.

### Run from source

```powershell
pip install -e ".[app,desktop]"
python -m crate_app            # Native desktop window (or Launch_Crate_Designer.bat)
python -m crate_app --browser  # Open in default web browser
```

### Build Windows `.exe` & install shortcuts

```powershell
powershell -ExecutionPolicy Bypass -File packaging\build_exe.ps1
powershell -ExecutionPolicy Bypass -File packaging\install_shortcut.ps1
```

### Run tests

```powershell
pip install -e ".[dev]"
python tests\test_static_checks.py
python -m pytest -v
```

## Construction options (Rev U)

Rev U generalises the pack 5 house style. Every option has a data-validation list on **Designer
Calculator**; **blank = default** (the first list entry, which reproduces Rev T). Unknown text falls
back to the default with a warning in T10. Job save/load stores every option; loading an old Rev T
job maps the retired `SkidBuild` cell to `opt_Skid` (`2-ply` → `2x6 stacked flat x2`, and so on).

| Name | Cell | Option | Default (first list entry) |
|---|---|---|---|
| `opt_Skid` | AF64 | Skid build / size | `2x6 stacked flat x2` |
| `opt_StrProf` | AF66 | Stringer lumber | `2x6` |
| `opt_StrOrient` | AF68 | Stringer orientation | `flat` |
| `opt_Deck` | AF70 | Deck | `2x6 boards` |
| `opt_WallSheath` | N4 | Wall sheathing | `OSB 7/16` |
| `opt_WallFrame` | AF74 | Wall frame | `2x4 flat` |
| `opt_LidSheath` | N5 | Lid sheathing | `OSB 7/16` |
| `opt_LidCleat` | AF78 | Lid cleats | `2x4` |
| `opt_ForkEntry` | AF80 | Fork entry | `2-way` |
| `ForkOpening` | AD63 | (output) fork opening summary | — |

Wall and lid sheathing stay on **N4 / N5** (job keys `wall_material` / `lid_material` unchanged).
The names `opt_WallSheath` and `opt_LidSheath` point at those cells; the CONSTRUCTION OPTIONS block
shows mirror formulas so the block is self-contained. The retired **Skid build** cell (`SkidBuild`,
AH35) is greyed; use `opt_Skid` instead.

**4-way fork entry** (`opt_ForkEntry` = `4-way`) follows a partial 4-way pattern: two end-entry
openings per skid, `NotchWidth` wide (default 9 in, AH58), centred at OD_W/4 and 3·OD_W/4.
- **Stacked 2x6 skids:** the bottom ply is split into three pieces (opening depth = one ply = 1.5 in).
- **Solid skids** (4x4, 4x6, 6x6, 2x6 on edge): one skid piece with two underside notches
  (`NotchDepth` default 1.5 in, AH59). The Cut List note says e.g. "notched 2 @ 9 x 1.5"; the SW
  CSV adds `Notch` rows (see below) that the macro subtracts from that skid body.
Forks still enter from the long faces. Designer shows the opening in `ForkOpening` (AD63).

**Stock and purchase:** Stock Lumber adds `2x8`, `4x4`, `4x6`, `6x6`. Those sizes stay **TBD** until a unit cost is entered; no price is invented. Sheet goods use one SKU per physical board: `PLY 1/2` and `PLY 3/4` are aliases of the priced `Plywood 1/2` and `Plywood 3/4` rows, not extra stock lines. A job that actually buys a TBD SKU (quantity above zero) shows `this job's total excludes N TBD item(s): …` on Purchase Summary A6 and beside the Designer total (D7).

**SW export notch rows:** `Group` = `Notch`, column P = target skid `MemberID`. Notch rows are not
counted as bodies or cut-list items. The SolidWorks macro (Rev T.4) builds every notch target as a solid box and subtracts the notch before the feature is created. The tool is 0.01 in oversized on the open faces (both width faces, and below the bottom); the cut along the skid and the Excel notch quantities stay the same. A cut counts only when the boolean returns one body and the volume actually drops. A CSV without notch rows is unchanged from Rev T.

## House style (default = Rev T)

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

1. **Open** `Lumber_Efficiency_Designer_Calculator_RevU.xlsm` and go to **Designer Calculator**.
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
4. **CONSTRUCTION OPTIONS** (Designer AD62:AH81). Leave every option blank for the Rev T default, or
   pick skid size, stringers, deck, frame, cleats and fork entry. N4 / N5 remain the wall and lid
   material inputs (also named `opt_WallSheath` / `opt_LidSheath`).
5. **HOUSE STYLE INPUTS** (Designer AD34:AH59). Reference values are filled in where the reference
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
   | AH58 | `NotchWidth` | 4-way notch width (in), solid skids only | 9 |
   | AH59 | `NotchDepth` | 4-way notch depth (in), solid skids only | 1.5 |

   Skid build (superseded by `opt_Skid`), diagonals and stackable lid are saved with a job; the other
   house-style limits are shop-wide and are only recorded in the job file.
6. **Shop standards** (Designer AD13:AH23) for splices, blank until the shop sets them:
   `ScabLenFactor` (AH16), `GussetThick` (AH17), `SpliceFastPerSide` (AH18), `SpliceFastType` (AH19),
   `SpliceKeepOut` (AH20), `SpliceStagger` (AH21), `LiftPoints` (AH22).
7. Press **Generate**. Check the summary dialog and the warnings box (T10): fork height and fork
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
8. Review the results:
   - **Cut List** – stick-by-stick lumber cuts and the sheet nesting (with a diagram on Designer).
     Lines longer than any active stock are listed as **EXCEEDS** rows at the end and counted in
     G3:H3. When the Designer packs a profile on mixed stock lengths (G = *Mixed*), the Cut List
     uses the same board-by-board stock plan, so Cut List, Designer and Purchase always agree.
   - **Purchase Summary** – what to buy. Prices come from **Stock Lumber** and **Stock Sheets**;
     set the *Prices as of* date there.
   - **Layout** – a preview only; verify the model in SolidWorks.
9. **Print traveler** (button under the job header) sets up Designer, Cut List, Purchase Summary
   and Layout to fit one page wide with repeating headers and opens the print preview.
10. **Save job** writes `Jobs\<job #>.json` with the job header, every input and the BOM as shown
   (generated, hand-edited or imported); **Load job** restores all of it. Pressing Generate after
   a load rebuilds the BOM from the inputs and replaces any hand edits.
11. Optional: **Export to SolidWorks** writes `Exports\sw_placement.csv` and **builds the crate
    directly in SolidWorks** over COM. **Start SolidWorks first** and wait until it is fully open
    (Rev AF no longer launches SolidWorks). Excel calls the generated `SWDirectBuild` module
    (`tests\build\make_sw_excel_module.py` copies `sw_macros\ExportCrateWeldment.bas`). P8 shows
    green / amber (built with problems) / red. See `READ ME FIRST.txt` and `FIRST_RUN_NEW_PC.md`.
    If direct export fails, the message shows manual fallback using `sw_macros\ExportCrateWeldment.bas`.
    A hand edit to the lumber / panel BOM or the
    kerf after Generate marks the Layout and the export **STALE** (Layout B3, Designer P8); export
    is refused until Generate is pressed again.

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
| `Lumber_Efficiency_Designer_Calculator_RevU.xlsm` | Current workbook (construction options) |
| `Lumber_Efficiency_Designer_Calculator_RevT.xlsm` | Pack 5 house style (read-only reference) |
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
`python tests\build\sync_vba.py push Lumber_Efficiency_Designer_Calculator_RevU.xlsm`
(backup first, saves only if every module round-trips), or rebuild the whole Rev U sheet setup
with `python tests\build\pack7_build.py Lumber_Efficiency_Designer_Calculator_RevU.xlsm`
(pack 5 Rev T: `pack5_build.py` on `RevT.xlsm`)
(pushes `vba\`, lays out the HOUSE STYLE INPUTS block and retired cells, generates reference crate
(a) and saves only if it comes out 60 × 35 × 40.9375). `tests\build\vba\` is **generated**
(gitignored): `sync_vba.py check <xlsm>` exports the workbook's modules there and reports any
module that differs from `vba\`. The test run does the same check.
`tests\build\vba_compile_check.py <xlsm>` compiles `vba\` in a temporary copy, and
`tests\build\scenario_probe.py <xlsm> "K2=..;M2=.." ["overrides"]` generates one case in a
temporary copy and prints the BOM and SW rows. None of these tools delete files; temporary copies
stay in `%TEMP%`.

The revision shown in every title comes from one workbook name, `AppRev` (`="Rev U"`).

## Rebuild Rev V

Regenerate the Excel copy of the macro after any change to `sw_macros\ExportCrateWeldment.bas`:

`python tests\build\make_sw_excel_module.py`

`python tests\build\revv_build.py` copies `Lumber_Efficiency_Designer_Calculator_RevU.xlsm` to a **new** file (for example `Lumber_Efficiency_Designer_Calculator_RevV_next.xlsm`) and edits only that copy through `tests\xl_safe.py` (`edit_workbook`):

- a timestamped backup is written first (under `_archive\backups`)
- the workbook is saved only when every step succeeds; a failure closes it without saving
- the script never writes the registry and never changes AccessVBOM (it only checks that AccessVBOM is already 1)
- RevR, RevS and RevT filenames are refused as edit targets

The build pushes `vba\`, runs `ApplyRevVWorkbookFixes` (absolute `$N$4` / `$N$5` sheathing names, one plywood spelling, PLY alias stock rows cleared, AH35 mirroring `opt_Skid`, job-specific TBD note), sets `AppRev` to `="Rev V"`, and generates the reference crate. `ApplyRevVWorkbookFixes` itself does not change `AppRev`, so a test run can upgrade a temporary copy of Rev U without renaming that revision.

Then run `tests\run_tests.bat` on a PC with Excel. Checks that do not need Excel or SolidWorks:

`python tests\test_revv_checks.py`

SolidWorks: **Export to SolidWorks** builds the part directly over COM (start SolidWorks first in Rev AF+).
Manual fallback uses `sw_macros\ExportCrateWeldment.bas` only if direct export fails.
`tests\sw_macro_port.py` is the pure-Python stand-in for the T.4 cut-list, notch-skip, volume and oversize rules.

## Rebuild Rev X

Copy root Rev W to `%TEMP%\revx\RevW_src.xlsm` (plain file copy; do not open the root Rev W in a build script), then:

`python tests\build\revx_build.py`

The build copies that source to `Lumber_Efficiency_Designer_Calculator_RevX.xlsm`, pushes `vba\`, runs `ApplyRevWWorkbookFixes` and `ApplyRevXTextFit`, sets `AppRev` to `="Rev X"`, and saves through `tests\xl_safe.py`. Rev X keeps every defined name and input cell address; it shortens on-screen labels and status text and puts the full wording in cell notes. Static checks: `python tests\test_revx_checks.py`.

## Rebuild Rev Y

Copy root Rev X to `%TEMP%\revy\RevX_src.xlsm` (plain file copy; do not open the root Rev X in a build script), then:

`python tests\build\revy_build.py`

The build copies that source to `Lumber_Efficiency_Designer_Calculator_RevY.xlsm`, pushes `vba\` (including generated `SWDirectBuild.bas` with the CSV→SolidWorks Y-up mapping), runs the Rev W and Rev X layout fixes, sets `AppRev` to `="Rev Y"`, and saves through `tests\xl_safe.py`. After editing `sw_macros\ExportCrateWeldment.bas`, regenerate the Excel module with `python tests\build\make_sw_excel_module.py` first. Static checks: `python tests\test_revy_checks.py`.

## Rev Z design rules

Rev Z adds a **DESIGN RULES** block on Designer Calculator (AD83:AI97) below the construction options.
Every threshold is editable and labelled **shop default - confirm** (not from a published source). Blank
`PanelSpanMax` turns rule 1 off and restores the Rev Y member layout exactly.

| Name | Default | What it does |
|---|---|---|
| `PanelSpanMax` | 24 in | Caps wall / lid cleat spacing; adds intermediate verticals, rails and lid cleats when bays would exceed this |
| `ForkHMin` (AH36) | 3 in | Minimum fork opening height (existing house-style cell) |
| `ForkTineW` | 6 in | Typical fork tine width for tine-fit check |
| `ForkTineClear` | 1 in | Side clearance each tine needs in an opening |
| `ForkSpreadMax` | 42 in | Maximum outside fork spread |
| `FourWayOver` | 72 in | Suggests 4-way entry when OD length or width exceeds this |
| `TipRatioMax` | 1.5 | Warn when outside height / narrow base exceeds this |
| `LidFb` | 875 psi | Allowable bending stress for stack-on-lid check |
| `LumberPcf` / `SheathPsf` | 35 / 1.4 | Tare weight for stack check |
| `DoNotStack` | blank | Job flag: skips stack math, marks the traveler |

**Product weight (AE7)** accepts a number (lb) or a class (`under 500 lb`, `500-1,500 lb`, `over 1,500 lb`).
Blank weight runs every check that does not need weight and shows **weight unknown – house style assumed** on
the status line. The three rule results appear in J9:M9 after Generate (full detail in the hover note and A100).

## Rev AA polish and declutter

Rev AA keeps every Rev Z input and named cell at the same address. Layout changes are labels, styles, validation,
links and hidden clutter only — geometry, BOM, prices and `Exports\sw_placement.csv` stay the same as Rev Z.

**First page (rows 1–11):** core size inputs, materials, buttons, key results and the status line (J9). Flow hint,
colour key and status detail moved into the **NOTES & REFERENCE** block (A82:I103). Stale hints (E10, H3, E7) are
hover notes on C7 / G3 or hidden.

**Links:** J10 **Settings & design rules >** (AD83), J1 **More options >** (AD62), A2 **Job header >** (AD1). Side
section band AD12 **SHOP SETTINGS & RULES** with **< Back to top** links on AD34 / AD62 / AD83.

**Purchase Summary:** G4 **Grand total (lumber + sheets)** and G5 `=C22` (same combined cost as Designer C7).

**Weight:** label on AD7; AE6 stays the **Designed by** input. AE7 validation is information-style; K7 shows **–**
with a hover when weight is blank.

Rebuild: copy Rev Z to `%TEMP%\revaa\RevZ_src.xlsm`, then `python tests\build\revaa_build.py`. Static checks:
`python tests\test_revaa_checks.py`.

## Rebuild Rev Z

Copy root Rev Y to `%TEMP%\revz\RevY_src.xlsm` (plain file copy; do not open the root Rev Y in a build script), then:

`python tests\build\revz_build.py`

The build works only in `%TEMP%\revz\build\` (so `Exports\` is not written into the repo), runs
`ApplyRevZDesignRules`, sets `AppRev` to `="Rev Z"`, and copies the closed workbook to the repo root.
Static checks: `python tests\test_revz_checks.py`.

## Tests

`tests\run_tests.bat` (needs Python 3 with `pywin32`) opens a temporary copy of **Rev Z** by
default (`tests\run_crate_tests.py` with no argument), runs every case in `tests\cases.csv` plus
import, clear, job save/load (with a hand-edited BOM), stale-export, kerf validation, Cut List,
revision and print checks, and writes a PASS/FAIL report to `tests\results\<timestamp>.md`. Pass
a workbook path to run against Rev T instead: `tests\run_tests.bat
Lumber_Efficiency_Designer_Calculator_RevT.xlsm`. The report starts with the headline numbers of
the saved workbook (with its SHA-256). The workbook itself is never saved by the tests.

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
- Tier C asks for 4x6 / 6x6 skids and stringers on edge; Rev U can build them but warns when they
  are not chosen. Tier B wants skid height ≥ 3.5 in or a solid skid ≥ 3.5 in wide.
- Tier B / C skid build and sheathing are warned about, not changed automatically.
- **Interaction warnings** (warn, do not fail): `2x6 on edge` skid (narrow bearing width);
  on-edge stringers with a solid plywood deck when stringer height > 5.5 in; end walls on on-edge
  stringers leave an open gap below the sheathing between stringers; 4-way crate too narrow
  (`OD_W < 2·NotchWidth + 3·3.5`) fails Generate; 4-way stacked skids with shallow notch depth vs
  `fork_h_min`; plywood deck seams that cannot land on a stringer.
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
- The Layout sheet is a 2D preview. The SolidWorks macro source was updated for Rev T, T.1, T.2 and
  T.3 (4-way notch subtracts) but has **not been run in SolidWorks yet**; follow
  `sw_macros\SW_REBUILD_STEPS.md` once.
- Windows desktop Excel only (see Requirements).

## Rev AC: reference wall joinery, rule 1 only where needed, realistic colours

- Wall frames follow Peter's reference crate (crate example.STEP / weldment BOM): top, bottom and mid rails run the full
  frame length; every vertical is cut between the rails. Rule 1 off + CutRound blank reproduces the reference BOM
  (2x4 60 x4 side rails, 29 x4 side verticals, 31.125 x4 end rails, 27.5 x4 end verticals, lid 60 x2 + 28 x2).
- Rule 1 (PanelSpanMax, 24 in, shop default - confirm): a sheathing bay supported on four edges spans its short side.
  A wall gets extra verticals OR extra rails only when a bay's short side is over the limit, whichever needs fewer
  pieces (then fewer lineal feet) and whose sheet direction fits the stock sheet with seams on members. The Rule 1 note
  says which way to lay the OSB strong axis (long sheet direction). The lid keeps the both-direction cap.
- SolidWorks colours: OSB walls and lid tan 196,158,104; pine / SPF lumber light blond tones per group (Designer AD106:AH113;
  the macro uses the same defaults when a CSV has no Color column).
- Build: python tests/build/revac_build.py (from a temp copy of Rev AB). Tests: python tests/run_crate_tests.py.

## Rev AD: efficiency on every level without the cost of mechanical strength

All new limits are editable and labelled on Designer AD115:AH125 ("shop default - confirm"); the efficiency summary is at
AD127:AI137 (house-style baseline vs this design: pieces, boards bought, board feet, lumber waste, sheets, sheet waste, cost,
strength margin, what changed).

- Skid option (Designer AF64): 2x6 stacked flat x2 (house default, 3 in fork opening) or 4x4 solid (3.5 in). 4-way notches,
  fork opening and OD height follow the choice.
- Cut-from-stock nest: the actual cuts are packed into the stock lengths listed in NestStockLens (default 96,120,144,192 in;
  only lengths marked Active on Stock Lumber are used) with the Designer D3 kerf. Several single-length and mixed-length
  plans (including the Rev AC next-fit plan) are compared and the cheapest one is kept (then least stock bought, then fewer
  boards). An unpriced (TBD) length only wins when it clearly pays. The plan is on the hidden "Stock Plan" sheet and feeds
  Designer G/I/J/AB/AC, Purchase Summary and the Cut List; if it is stale the Rev AC formulas are used.
- Sheet nest: pieces are packed on the stock sheet (4x8) with a MaxRects packer that reuses offcuts and may rotate a piece,
  except that wall pieces keep the Rule 1 strong-axis direction (note "sheet long side along H/W"). The Rev AC shelf nest is
  kept when it needs fewer sheets. Seams stay on framing members as in Rev AC.
- Load sizing (LoadSizing = Yes and a job weight): picks the lightest skid / stringer option from AutoSkidList x
  AutoStrList (only when those dropdowns are blank), the fewest stringers and skids, and the fewest deck boards with gaps up
  to DeckGapLoadMax, that keep the strength margin >= 1 at SafetyFactor with MemberFb. Simple beam checks: deck boards
  between stringers, stringers between skids, and 4-way skids at the notches. A middle skid is only added when the clear
  span is over SkidSpanMax or the load needs it. NearLimit warns. No weight = house style. If nothing passes, house style is
  kept and flagged "engineer it".
- Deck snap (SnapTol, 0.25 in): deck boards are cut up to SnapTol shorter when that buys less stock; the inside size and
  OD do not change.
- Limitations: the beam model is simplified (uniform load, simple spans, no fork cantilever, no fastener check); the
  defaults need confirming; 16 ft prices are ballpark.
- Build: python tests/build/revad_build.py (from a temp copy of Rev AC). Tests: python tests/test_revad_checks.py and
  python tests/run_crate_tests.py.

## Rev AE: SolidWorks export diagnosability

`Lumber_Efficiency_Designer_Calculator_RevAE.xlsm` adds logging and stricter success checks for the SolidWorks export
path (same crate design as Rev AD).

- **Log file:** `Exports\crate_designer_log.txt` next to the workbook (append mode, timestamped lines). Each export run
  starts with `=== Export run start ===`. The log records workbook/Excel/OS info, every path used, CSV row counts,
  how SolidWorks was found, `RevisionNumber`, build step counts, `SaveAs4` result, output file size, and trapped errors.
- **P8 (status under Export):** cleared to `Building crate in SolidWorks...` during the build. Green `Built in SolidWorks: ...`
  only when the build reports success, at least one body was created, `SaveAs4` succeeded, and a new non-empty
  `Crate_Weldment_*.SLDPRT` exists. Otherwise P8 is red with a short cause and `see Exports\crate_designer_log.txt`.
- **Preflight:** checks run before SolidWorks starts (folder, CSV, macro `.bas`, writable `Exports\`). Use the
  `RunCrateChecks` macro to test preflight without SolidWorks. `OpenCrateLog` opens the log in Notepad.
- Build: `python tests/build/revae_build.py` (from a temp copy of Rev AD). Tests: `python tests/test_revae_checks.py`.
