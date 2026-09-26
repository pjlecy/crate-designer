# Cursor fix pack 5: house crate style (2026-09-25)

**Goal (Peter):** "my hope from the crate designer is that crate generator will generate this type based on the dimensions the user gives."
From now on, EVERY generated crate uses the construction of Peter's reference crate, sized from the user's inside (clear) dimensions.

Reference material is in `reference\`. Read ALL of it before starting:
- `reference\crate_style_spec.md`: what the reference crate is, body by body, plus the BOM confirmation.
- `reference\crate_pack5_house_style_rules.md`: Mech's scaling rules, the OD formulas, and the carry/replace/drop table against packs 1–2. **This is the governing rule document.** Where this pack is more specific, this pack wins.
- `reference\weldment_bom.csv` (and the original `example crate weldment bom.xls`): Peter's SolidWorks weldment cut list for the reference crate.
- `reference\crate example.STEP`: the model (multibody, inches). Don't try to open it in SolidWorks.
- `reference\annotated_construction.png`, `reference\render_*.png`: pictures of the construction.

## Hard rules (same as before, plus RevT)
1. Create `Lumber_Efficiency_Designer_Calculator_RevT.xlsm` as a COPY of RevS. Make every change in RevT.
2. **Never modify, move or delete RevS or RevR.** Record the SHA-256 of both before you start and again at the end, and report them.
   - Before values: RevS `BE0216C221F8F94405B9522979528C37D549648138170D6D821137FF73C471CE`, RevR `354CA0A1DCE08A04814572016758BD46A9F7352C40B92FF9E3F67738182F6511`.
3. **Never save a .xlsm with openpyxl** (it corrupted RevK/RevQ). Use Excel COM (pywin32) only. Save only when every edit succeeds; on failure call `Close(False)`.
4. `vba\` stays the single master copy of the VBA. Edit there, push into RevT with the existing sync tooling.
5. Don't change Excel macro-security registry values (AccessVBOM, VBAWarnings). Don't run anything SolidWorks-related. No git remote, no push. Move files, never delete.
6. Commit in logical steps in the local git repo (at least: baseline + reference files; RevT copy; generator; sheets/export/macro; tests; README).
7. The live run log `_cursor_run_*.log` for this run is locked; don't move it.
8. Where a rule depends on a shop or engineering value, add a labelled INPUT cell. Blank = warning, never a guessed number (except the defaults listed below).

## Decisions (Peter didn't answer; these are the defaults to build)
- **D1 skid:** default skid = two 2x6 laid flat and stacked, `h_skid = 3.0` (matches the reference). Expose `h_skid` (via a skid-build choice: 2-ply 2x6 = 3.0, 3-ply 2x6 = 4.5, 4x6 flat = 3.5) and `fork_h_min` as INPUTs. `fork_h_min` is BLANK by default. When `fork_h_min` is set and `h_skid < fork_h_min`, show a clear WARNING (do not hard-fail, do not change the skid). When blank, show a note that fork height is 3.0 and not checked.
- **D2:** tier weight limits `W_A`, `W_B`, `W_C` and sheathing thicknesses `t_B`, `t_C` are blank INPUT cells. Default construction is tier A, 7/16 OSB. Warn when the product weight is filled in and the tier limits are blank, or weight > W_A.
- **D3:** fastener schedule and species/grade are blank INPUTs. The BOM gets **no fastener lines** until they're filled in (so the reference case produces exactly the 44 lumber/panel pieces). Remove/park the pack 4 sheathing-nail hardware line accordingly (keep it only when the new fastener schedule is filled in).
- **D4:** 2-way fork entry only, from the long faces. `fork_gap_min` is an INPUT (blank = no check, note shown). When set and any gap between skids < fork_gap_min: fail with "skids crowd fork entry" (never silently drop a skid).
- **D5:** span limits are INPUTs, pre-filled with Mech's reference defaults: `P_skid_max = 27.25`, `S_str_max = 12.8125` (EXACTLY 12.8125, not 12.81), `S_vert_max = 53.0`, `H_rail_max = 29.0`, `S_lid_max = 56.125`, `S_lid_short_max = 28.0`, deck `g_min = 0.10`, `g_max` blank, `deck_fit = 0`. Label them as "reference value, confirm".
- **D6:** diagonals: an option, OFF by default. (Off = no diagonal members anywhere.)
- **D7:** stackable lid joists (under the sheet): an option, OFF by default.
- **D8:** reuse the existing ISPM-15 column/flag from pack 3 (Stock Lumber / Purchase). No new mechanism.

## Exact generator rules (use these formulas so the tests can hard-code results)
Symbols: clear inside `l` (long plan), `w` (short plan), `h`; product + 2×gap = clear, as before (pack 1). Plan orientation: stringers run along the LONG plan dimension, skids across the SHORT one; keep H up and the existing lay-down option behaviour.
Actual sizes: 2x4 = 1.5 × 3.5, 2x6 = 1.5 × 5.5. `t_frame = 1.5`, `t_s = 0.4375` (7/16 OSB), `t_str = 1.5`, `t_deck = 1.5`, `t_cleat = 1.5`, member face `m = 3.5` (2x4 flat). Use a tolerance of 1e-9 before every `ceil`/`floor`.

```
bo     = t_frame + t_s                          = 1.9375
OD_L   = l + 2·bo ;  OD_W = w + 2·bo
OD_H   = h_skid + t_str + t_deck + h + t_s + t_cleat     (= h + 7.9375 at h_skid 3.0)
H_side = t_str + t_deck + h        (side sheathing height, laps down to skid top)
H_end  = t_deck + h                (end sheathing height, sits on stringers)

n_skid = max(3, ceil((OD_L − 5.5) / P_skid_max) + 1), evenly spaced, end skids flush with the ends
fork_gap = (OD_L − n_skid·5.5) / (n_skid − 1)
n_str  = max(3, ceil((w − 5.5) / S_str_max) + 1), outer two flush with the inside face of the side sheathing, rest evenly spaced
n_deck = floor((l + g_min) / (5.5 + g_min)); g = (l − n_deck·5.5)/(n_deck − 1); if g_max set and g > g_max: one ripped filler board at mid-length
deck length = w − deck_fit

Walls/lid "evenly spaced members of face m so that the clear run between members ≤ S":
  n = max(2, ceil((span + S) / (S + m)))            (span = the full length the members are spread over)
  clear run = (span − n·m)/(n − 1)
Side-wall verticals per wall:   n_vs = n(span = OD_L, S = S_vert_max); length = H_side − 7.0
End-wall verticals per wall:    n_ve = n(span = w,    S = S_vert_max); length = H_end − 7.0
Horizontal rails per wall:      n_r  = n(span = wall sheathing height, S = H_rail_max)  (2 = top+bottom only)
   intermediate rails (n_r − 2 per wall) are cut BETWEEN the verticals: (n_v − 1) pieces per rail, each = clear run between verticals; verticals stay continuous
Lid long cleats:                n_ll = n(span = OD_W, S = S_lid_short_max); length OD_L each (full length)
Lid cross cleats:               n_lx = n(span = OD_L, S = S_lid_max); cut BETWEEN long cleats: (n_ll − 1) pieces each, length = (OD_W − n_ll·3.5)/(n_ll − 1)
Panels: side 2 @ H_side × OD_L; end 2 @ w × H_end; lid 1 @ OD_W × OD_L. A panel over stock size (48 × 96) gets seams on frame members per Mech §3.3 (flag it clearly if not fully implemented).
Merge identical cuts across assemblies (e.g. side rails and long lid cleats both = OD_L, BOM item 5).
```
Splices (pack 4) carry over for skids, stringers, rails and lid cleats per Mech §6. Tiers B/C and 4x6/3-ply skids: implement per Mech §4 as far as the inputs allow; blank limits = warning.

## What must generate the house style
- **Designer Calculator**: Generate from L/W/H builds the house-style lumber BOM and panel BOM (no 4x4 stringers, 1x4 cleats, corner posts, 2x3 lid headers, top deck boards or floor headers any more). Show OD L×W×H, clear, fork gap, n_skid/n_str/n_deck, and the warnings. Retire inputs that no longer apply (e.g. K10 max top header spacing, stringer profile/qty, top/bottom deck profile, floor sheet, the pack 4 ground-clearance/wall-lap inputs where superseded); hide or grey them with a note rather than leaving them active and misleading. New INPUT cells go in a clearly labelled "HOUSE STYLE INPUTS" block.
- **Cut List** and **Purchase Summary**: must follow the new BOM; board counts agree across Designer, Cut List and Purchase as before.
- **Traveler**: prints the new construction (job header, BOM, cut list, nest, Layout).
- **Layout** preview and **SW export** (`Exports\sw_placement.csv`): the house-style member positions (skids across W at the ends + evenly spaced, stringers on skids, deck on stringers, side walls wrapping the ends with frame OUTSIDE the sheathing, end walls between the side sheathing, lid sheet capping the walls with cleats on top). For the reference size, the positions must match `reference\crate_style_spec.md` (e.g. skids at Z 0–5.5, 27.25–32.75, 54.5–60; stringers at X 1.9375, 14.75, 27.5625).
- **sw_macros\ExportCrateWeldment.bas**: must build the house style from the CSV (source edit only; don't run SolidWorks). Update `sw_macros\SW_REBUILD_STEPS.md` with a check against the reference STEP/BOM.

## Tests (tests\cases.csv + harness), hard-coded expected values
Keep hand calculations in the `#` comment rows of `cases.csv`. Never write test-only values into the workbook.
**(a) Reference crate**: inside 56.125 × 31.125 × 33, gap 0 (L = 56.125, W = 31.125, H = 33). Expect OD 60.000 × 35.000 × 40.9375, 44 pieces, and exactly the weldment BOM:
| Item | Qty | Profile | Length / size |
|---|---|---|---|
| 1 | 6 | 2x6 | 35 (skid plies: 3 skids × 2) |
| 2 | 3 | 2x6 | 60 (stringers) |
| 3 | 10 | 2x6 | 31.125 (deck = inside width; BOM's 31.1225 is a modelling artifact) |
| 4 | 2 | 7/16 OSB | 36 × 60 (side) |
| 5 | 6 | 2x4 | 60 (4 side rails + 2 long lid cleats) |
| 6 | 4 | 2x4 | 29 (side verticals) |
| 7 | 2 | 7/16 OSB | 31.125 × 34.5 (end) |
| 8 | 4 | 2x4 | 31.125 (end rails) |
| 9 | 4 | 2x4 | 27.5 (end verticals) |
| 10 | 1 | 7/16 OSB | 60 × 35 (lid) |
| 11 | 2 | 2x4 | 28 (lid cross cleats) |
Totals 19 × 2x6, 20 × 2x4, 5 OSB. n_skid 3, n_str 3, n_deck 10, deck gap 0.125, fork gap 21.75.
Arithmetic: OD_L = 56.125 + 3.875 = 60; OD_W = 31.125 + 3.875 = 35; OD_H = 3 + 1.5 + 1.5 + 33 + 0.4375 + 1.5 = 40.9375; n_skid = ceil(54.5/27.25)+1 = 3; n_str = ceil(25.625/12.8125)+1 = 3; n_deck = floor(56.225/5.6) = 10, g = (56.125−55)/9 = 0.125; n_vs = ceil(113/56.5) = 2; n_ve = ceil(84.125/56.5) = 2; n_r side = ceil(65/32.5) = 2, end = ceil(63.5/32.5) = 2; n_ll = ceil(63/31.5) = 2; n_lx = ceil(116.125/59.625) = 2 → 2 × 1 piece @ 28.
**(b) Old default**: inside 48 × 40 × 36, gap 0. Expect OD **51.875 × 43.875 × 43.9375**.
Arithmetic: OD_L = 48 + 3.875 = 51.875; OD_W = 40 + 3.875 = 43.875; OD_H = 3.0 + 1.5 + 1.5 + 36 + 0.4375 + 1.5 = 43.9375 (Mech's formula agrees with the requested value).
Expected cut list (50 pieces): 2x6: 6 @ 43.875, 4 @ 51.875, 8 @ 40 (18). 2x4: 7 @ 51.875 (4 side rails + 3 long lid cleats), 4 @ 32 (side verticals), 2 @ 44.875 (side mid rails), 4 @ 40 (end rails), 4 @ 30.5 (end verticals), 2 @ 33 (end mid rails), 4 @ 16.6875 (lid cross pieces) (27). OSB 7/16: 2 @ 39 × 51.875, 2 @ 40 × 37.5, 1 @ 43.875 × 51.875 (5).
Arithmetic: n_skid = ceil(46.375/27.25)+1 = 3, fork gap = (51.875−16.5)/2 = 17.6875; n_str = ceil(34.5/12.8125)+1 = 4; n_deck = floor(48.1/5.6) = 8, g = 4/7 = 0.5714; H_side 39, H_end 37.5; n_vs = ceil(104.875/56.5) = 2 → 4 @ 32; n_ve = ceil(93/56.5) = 2 → 4 @ 30.5; side n_r = ceil(68/32.5) = 3 → 1 mid rail per wall × 1 piece @ (51.875 − 7) = 44.875; end n_r = ceil(66.5/32.5) = 3 → 1 mid rail per wall × 1 piece @ (40 − 7) = 33; n_ll = ceil(71.875/31.5) = 3 (center long cleat); n_lx = ceil(108/59.625) = 2 → 2 × 2 pieces @ (43.875 − 10.5)/2 = 16.6875.
**(c) Large crate**: inside 90 × 44 × 30, gap 0. Triggers extra skids, extra uprights and extra lid cleats while every panel still fits a 48 × 96 sheet. Expect OD 93.875 × 47.875 × 37.9375, 63 pieces:
2x6: 10 @ 47.875 (5 skids × 2 plies), 5 @ 93.875 (stringers), 16 @ 44 (deck) (31). 2x4: 7 @ 93.875 (4 side rails + 3 long lid cleats), 6 @ 26 (side verticals, 3 per wall), 4 @ 44 (end rails), 4 @ 24.5 (end verticals), 6 @ 18.6875 (lid cross pieces: 3 cross cleats × 2) (27). OSB: 2 @ 33 × 93.875, 2 @ 44 × 31.5, 1 @ 47.875 × 93.875 (5).
Arithmetic: n_skid = ceil(88.375/27.25)+1 = 5, fork gap = (93.875−27.5)/4 = 16.59375; n_str = ceil(38.5/12.8125)+1 = 5; n_deck = floor(90.1/5.6) = 16, g = 2/15 = 0.1333; H_side 33, H_end 31.5; n_vs = ceil(146.875/56.5) = 3; n_ve = ceil(97/56.5) = 2; side n_r = ceil(62/32.5) = 2, end n_r = ceil(60.5/32.5) = 2 (no mid rails); n_ll = ceil(75.875/31.5) = 3; n_lx = ceil(150/59.625) = 3 → 3 × 2 pieces @ (47.875 − 10.5)/2 = 18.6875.
Also add cases for: fork_gap_min set above the fork gap → "skids crowd fork entry"; fork_h_min 3.5 with h_skid 3.0 → warning (not failure); g_max set below the deck gap → filler board; diagonals option on → diagonals appear, off → none; stackable-lid option on → lid joists appear; the SW placement for (a) matches the spec positions; Cut List / Purchase board counts agree with Designer for (a), (b), (c); no #REF/#NAME/#VALUE.
**Old tests:** keep the ones that still apply (kerf validation, dropdowns vs stock, job save/load, stale flags, print setup, import/Clear All, rev text, input validation, lay-down orientation, splices where they still apply). Retire the ones pack 5 obsoletes (old 4x4-stringer/1x4-cleat/2x3-lid geometry, top-header spacing, wall-lap-over-base from pack 4, old 15-board baselines) by moving them to a `# RETIRED (pack 5): <reason>` section in cases.csv / the harness, with a one-line note on each. Don't silently delete them.

## Finish
- Update `README.md` (house style, new inputs, retired inputs, known limits).
- Run `tests\run_tests.bat` against RevT and fix FAILs. The test report must read headline numbers from the FINAL saved RevT.
- Final report: done/not done, new INPUT cells (sheet!address), retired inputs, test table, commits, RevT size + SHA-256, RevS/RevR SHA-256 before/after, files edited vs moved vs new, known limits, and decisions you made.
