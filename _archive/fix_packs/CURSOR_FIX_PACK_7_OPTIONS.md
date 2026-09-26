# Cursor fix pack 7 (options): flexible member choices, house style as the default (2026-09-25)

**Goal (Peter):** "offer all sizes, depending on need." The crate generator gets construction options. With every
option at its default, the result is EXACTLY the RevT house style (pack 5). Build it in a NEW workbook, RevU.

Read first: `CURSOR_FIX_PACK_5_HOUSE_STYLE.md` (the governing formulas; this pack generalises them),
`reference\crate_style_spec.md`, `reference\crate_pack5_house_style_rules.md`, `vba\HouseStyle.bas`,
`sw_macros\ExportCrateWeldment.bas`, `sw_macros\SW_REBUILD_STEPS.md`, `tests\cases.csv` and the harness.

## Hard rules
1. Create `Lumber_Efficiency_Designer_Calculator_RevU.xlsm` as a COPY of RevT. Make every change in RevU.
2. **Never modify, move or delete RevT, RevS or RevR.** Check the SHA-256 before and after and report both:
   RevT `1B1D597D7966DE01FB24B6F2C78828C7075573F207768A36F5E83444D856467B`,
   RevS `BE0216C221F8F94405B9522979528C37D549648138170D6D821137FF73C471CE`,
   RevR `354CA0A1DCE08A04814572016758BD46A9F7352C40B92FF9E3F67738182F6511`.
3. **Never save an .xlsm with openpyxl.** Use Excel COM (pywin32) only. Save only when every edit succeeds; on failure
   `Close(False)`. Tests run on throwaway copies.
4. `vba\` stays the master copy of the VBA; push it into RevU with the existing sync tooling.
5. Don't change Excel macro-security registry values. **Don't run anything SolidWorks-related** (SolidWorks is open
   on this PC; the SolidWorks checks are done separately afterwards). No git remote, no push. Move files, never delete.
6. Commit in logical steps (RevU copy; option inputs + stock; generator; export + macro; tests; docs).
7. The live run log `_cursor_run_*.log` is locked; don't move it.
8. Shop/engineering values you are unsure of = labelled INPUT cells ("reference value, confirm"). Never a silent guess.

## Construction options block (Designer Calculator)
Add a clearly labelled **"CONSTRUCTION OPTIONS"** block on the Designer sheet: one row per option, with a data
validation list, the default shown in the list's first entry, and a short "what it changes" note. Give every option
cell a **workbook-level name** (below) so tests and the export can find it. Blank = default. Unknown text = default
plus a warning. Job save/load stores every option; loading an old job without them gives the defaults.

| Name | Option | List (first = default) |
|---|---|---|
| `opt_Skid` | Skid | `2x6 stacked flat x2`, `2x6 on edge`, `4x4`, `4x6 flat`, `4x6 on edge`, `6x6`, `2x6 stacked flat x3` |
| `opt_StrProf` | Stringer size | `2x6`, `2x4`, `2x8` |
| `opt_StrOrient` | Stringer orientation | `flat`, `on edge` |
| `opt_Deck` | Deck | `2x6 boards`, `2x4 boards`, `2x8 boards`, `PLY 3/4 solid`, `PLY 1/2 solid` |
| `opt_WallSheath` | Wall sheathing | `OSB 7/16`, `PLY 1/2`, `PLY 3/4`, `(none)` |
| `opt_WallFrame` | Wall frame | `2x4 flat`, `2x4 on edge`, `2x6 flat` |
| `opt_LidSheath` | Lid sheathing | `OSB 7/16`, `PLY 1/2`, `PLY 3/4`, `(none)` |
| `opt_LidCleat` | Lid cleats | `2x4`, `2x6` |
| `opt_ForkEntry` | Fork entry | `2-way`, `4-way` |

- The wall and lid material inputs already exist (`Designer!N4` / `N5`, job keys `wall_material` / `lid_material`).
  Don't duplicate them: either move them into the block (keeping the job keys) or make `opt_WallSheath` /
  `opt_LidSheath` names on N4/N5 and show them in the block. Pick one and say which. `(none)` keeps its RevT meaning.
- The old HOUSE STYLE INPUTS "Skid build" cell (`SkidBuild`) is superseded by `opt_Skid`. Grey it out with a note,
  and map old values when loading (`2-ply` -> `2x6 stacked flat x2`, `3-ply` -> `2x6 stacked flat x3`, `4x6 flat` -> `4x6 flat`).
- 4-way INPUTs in HOUSE STYLE INPUTS: `NotchWidth` = 9.0 and `NotchDepth` = 1.5 (solid skids only), both marked
  "reference value, confirm".

## Actual dimensions (inches, thickness x width)
2x4 = 1.5 x 3.5, 2x6 = 1.5 x 5.5, 2x8 = 1.5 x 7.25, 4x4 = 3.5 x 3.5, 4x6 = 3.5 x 5.5, 6x6 = 5.5 x 5.5.
Panels: OSB 7/16 = 0.4375, PLY 1/2 = 0.5, PLY 3/4 = 0.75. Put these in one table (a sheet range or a VBA table); don't
spread literals around the code.

## Generalised generator rules (replace the pack 5 constants with these variables)
In each option, *face* = the width seen in plan (or in the wall plane) and *height* = the thickness normal to it.

| Symbol | Meaning | Default | Options |
|---|---|---|---|
| `sF`, `h_skid`, plies | skid face along X, skid height, plies | 5.5, 3.0, 2 | 2x6 on edge: 1.5 / 5.5 / 1; 4x4: 3.5 / 3.5 / 1; 4x6 flat: 5.5 / 3.5 / 1; 4x6 on edge: 3.5 / 5.5 / 1; 6x6: 5.5 / 5.5 / 1; x3: 5.5 / 4.5 / 3 |
| `stF`, `t_str` | stringer face (Y), stringer height | 5.5, 1.5 | flat: face = width, height 1.5; on edge: face 1.5, height = width |
| `dF`, `t_deck` | deck board face (X), deck thickness | 5.5, 1.5 | 2x4 3.5; 2x8 7.25; plywood: solid sheet, `t_deck` = 0.75 / 0.5 |
| `t_frame`, `m` | wall frame depth (normal to the wall), frame face | 1.5, 3.5 | 2x4 on edge: 3.5 / 1.5; 2x6 flat: 1.5 / 5.5 |
| `t_s`, `t_l` | wall / lid sheathing thickness | 0.4375 | as above |
| `mL` | lid cleat face (thickness stays 1.5) | 3.5 | 2x6: 5.5 |

```
bo     = t_frame + t_s ;  OD_L = l + 2·bo ;  OD_W = w + 2·bo
OD_H   = h_skid + t_str + t_deck + h (+ joists) + t_l + 1.5
H_side = t_str + t_deck + h (+ joists) ;  H_end = t_deck + h (+ joists)   (end walls sit on the stringers)
n_skid = max(3, ceil((OD_L − sF)/P_skid_max) + 1) ; fork_gap = (OD_L − n_skid·sF)/(n_skid − 1)
n_str  = max(3, ceil((w − stF)/S_str_max) + 1) ; strY(i) = bo + (i−1)(w − stF)/(n_str − 1)
boards : n_deck = floor((l + g_min)/(dF + g_min)) ; g = (l − n_deck·dF)/(n_deck − 1) ; the filler rule uses dF
walls  : NEven(span, S, m) = max(2, ceil((span + S)/(S + m))) ; verticals = H − 2m ; frame positions use m
lid    : NEven(.., mL) ; cross piece = (OD_W − n_ll·mL)/(n_ll − 1)
```

- Seam members: RevT upgrades a frame member that carries a panel seam to 2x6 (face 5.5). Keep that for 2x4-flat
  frames. A 2x6-flat frame already has face 5.5. For a 2x4-on-edge frame, double the member (two on-edge 2x4 side by
  side, seam on the joint) and describe it in the notes. The same rule applies to lid cleats.
- **Plywood deck:** sheets over l × deck length at deck level, cut from the stock sheet with the fewest pieces. A seam
  running along X must land on a stringer centre line. A seam running across the stringers (constant X) gets
  **blocking** under it: stringer-profile pieces between each pair of adjacent stringers, at stringer level. Every seam
  is supported; any seam that cannot be supported gets a clear warning.
- **Fork entry 2-way:** as RevT. The opening is `fork_gap × h_skid`, from the long faces.
- **Fork entry 4-way:** notched skids, following the GMA partial 4-way idea. Two openings per skid, centred at
  `OD_W/4` and `3·OD_W/4`, `NotchWidth` wide:
  - Stacked 2x6 skids: the **bottom ply is cut into 3 pieces** leaving the two openings (depth = one ply = 1.5).
    No machining, and every piece is a real cut-list piece.
  - Solid skids (4x4, 4x6, 6x6, 2x6 on edge): the skid stays one piece with two `NotchWidth × NotchDepth` notches cut
    from its underside. The Cut List note says "notched 2 @ 9 x 1.5". In the placement CSV, add **notch rows** that
    the SolidWorks macro subtracts from that skid (see the export section).
  - Checks: an end block or the middle block under 3.5 in, or solid-skid material left above a notch under 2.0 in
    -> warning. If `OD_W < 2·NotchWidth + 3·3.5`, fail with "crate too narrow for 4-way notches".
  - Document this in README and in the option note ("partial 4-way: end-entry openings W × D; forks from the long
    faces as before").
- Fork checks: `fork_h_min` compares with `h_skid` (2-way) and with the notch depth for the end openings (4-way).
  `fork_gap_min` behaves as before. Show the opening(s) on the Designer ("Fork opening: 21.75 W × 3.0 H, long faces"
  plus "end openings 2 @ 9 × 1.5" for 4-way).
- Tier logic: update the skid and stringer wording (tier B wants `h_skid ≥ 3.5` or a solid skid ≥ 3.5 wide; tier C wants
  a 4x6 or 6x6 skid and stringers on edge, which are now buildable, so warn only when they aren't chosen).
- Interaction warnings (warn, don't fail): `2x6 on edge` skid (1.5 in bearing width, tipping risk);
  `on edge` stringers with a solid plywood deck and `t_str` > 5.5 (tall, unbraced); an end wall sitting on on-edge
  stringers leaves an open gap below it between the stringers (note); a panel over stock size, as RevT.

## Stock and purchase
- Stock Lumber: add `2x8`, `4x4`, `4x6`, `6x6` at 8 / 10 / 12 / 16 ft (plus any existing lengths for 2x4 / 2x6, which
  stay as they are). Stock Sheets: `PLY 1/2` and `PLY 3/4` at 48 × 96 (`OSB 7/16` already exists). Use material names
  exactly as shown.
- Unknown prices: leave them blank. The Purchase Summary shows `TBD` for them, never a silent 0, and the total says
  "excludes N TBD items". Carry the existing ISPM-15 flag column through to the new rows.
- Dropdowns elsewhere that list profiles or sheets must include the new stock.

## Everything must follow the options
Designer BOM, Cut List, Purchase Summary, Traveler, Layout preview, fork opening, warnings, OD height math and
`Exports\sw_placement.csv` (profile key, face and thickness per row, e.g. a 4x4 row carries ProfileKey `4x4`).
Board counts must agree across Designer, Cut List and Purchase, as before.

## SW export / macro
- The SolidWorks cut-list **Description stays material only**: lumber = the CSV ProfileKey (`4x4`, `2x8`),
  panels = `OSB 7/16`, `PLY 1/2`, `PLY 3/4`. Check `PanelLabel` / `FracTxt` produce exactly these for the new names.
- Notch rows: define a CSV row type for the 4-way notch boxes that says which skid body they cut (for example
  Role `Notch` plus the skid's row id, or a documented column). The macro subtracts them from that body. The body
  count and cut list stay one item per skid, and the notch rows never become bodies or cut-list items. A CSV without
  notch rows must behave exactly as before.
- Change the `.bas` only where needed. The syntax check must print COMPILE OK. Update `SW_REBUILD_STEPS.md` (a T.3 row
  plus the CSV format note).

## Tests (tests\cases.csv + harness; hand calculations in `#` rows)
1. **Defaults = RevT:** case (a) 56.125 × 31.125 × 33 on RevU with every option blank AND with every option set
   explicitly to its default. Expect 44 pieces, the same BOM, and a **byte-identical** `sw_placement.csv` to RevT's
   (apart from a revision/timestamp line, if the export has one; say which). Cases (b) and (c) are unchanged too.
2. Hard-coded option cases (confirm the arithmetic in `#` rows; derive the remaining piece counts yourself):
   - **U1 4x4 skids, 48 × 40 × 36:** OD 51.875 × 43.875 × 44.4375. n_skid 3 @ 43.875 (4x4), fork gap 20.6875,
     fork height 3.5. 47 pieces (case (b) minus 6 plies plus 3 skids).
   - **U2 4-way + PLY 3/4 deck, 60 × 40 × 30:** OD 63.875 × 43.875 × 37.1875. n_skid 4, fork gap 13.9583, n_str 4.
     Deck = one PLY 3/4 60 × 40 piece, no deck boards. Each skid's bottom ply = 6.46875 + 12.9375 + 6.46875
     (openings 9 wide centred at 10.96875 and 32.90625). End openings 2 @ 9 × 1.5.
   - **U3 6x6 skids + 2x8 stringers (flat) + PLY 1/2 walls, 96 × 48 × 48:** bo 2.0, OD 100 × 52 × 58.4375.
     n_skid 5 (6x6 @ 52), fork gap 18.125, fork height 5.5. n_str 5 (2x8 flat @ 100). n_deck 17, g 0.15625.
     Side panel 51 × 100 is over 96 × 48: seams on frame members.
   - **U4 2x4-on-edge frame + 2x6 lid cleats, reference size:** bo 3.9375, OD 64 × 39 × 40.9375, n_skid 4, fork gap 14,
     n_str 3. Side verticals from NEven with m = 1.5. Lid n_ll 2, n_lx 2, cross pieces 2x6 @ 28.
   - Warnings: 2x6-on-edge skid warns; `fork_h_min` 3.5 with 4-way stacked (1.5 opening) warns; a 4-way crate too
     narrow fails; a TBD price shows TBD on Purchase; an unknown option text falls back to the default with a warning;
     loading an old RevT job gives the defaults.
   - The SW CSV for U2 contains notch rows only for solid skids (U2 has none: plies are split), so also add a solid-skid
     4-way case (e.g. U1 + 4-way) whose CSV has 2 notch rows per skid.
   - No #REF / #NAME / #VALUE anywhere, for every case.
3. All existing tests still pass (retired ones stay retired). `tests\run_tests.bat` runs against RevU (keep a way
   to run it against RevT too) and reads headline numbers from the FINAL saved RevU.

## Finish
- README: the options, defaults, the 4-way method, stock/TBD prices, and known limits/interactions.
- Final report: done/not done, the option cells (sheet!address + name), new INPUTs, stock rows added, test table,
  commits, RevU size + SHA-256, RevT/RevS/RevR SHA-256 before/after, files edited/new/moved, the CSV notch-row format,
  whether the `.bas` changed, known limits, and the decisions you made.
