# Crate designer: Pack 5, house-style construction rules

**For:** Cursor, crate designer (RevS, "Lumber Efficiency Designer")
**Source:** Peter's reference crate, `crate example.STEP`, and the weldment BOM `/workspace/step/weldment_bom.csv`. The spec is `/workspace/step/crate_style_spec.md`.
**Author:** Mech, 2026-09-25. Do not edit the workbook by hand. This pack describes generator logic only.

**Rule for numbers.** Every number below is one of three things:
- **[REF]** is measured from Peter's reference crate.
- **[GEOM]** comes from actual lumber sizes or simple geometry.
- **[INPUT]** is a shop or engineering value that Peter must set.

Where an [INPUT] has a proposed default, the default is the reference value. That means "never exceed the spans Peter's own crate already uses" until he gives a better number. Nothing here is taken from a load table. No fastener values are given, because none exist in the source.

---

## 0. Coordinate frame and terms

- **W** is the short plan dimension and **L** is the long plan dimension (outside). Lowercase **w, l, h** are the clear inside dimensions.
- Carried over from Pack 1: the entered L/W/H is the product envelope. Clear = product + 2 × gap_product [INPUT].
- Actual lumber sizes [GEOM]:
  - 2x4 = 1.5 × 3.5
  - 2x6 = 1.5 × 5.5
  - 4x6 = 3.5 × 5.5
- Default sheathing is 7/16 OSB, t_s = 0.4375 [REF].
- Every cut is square. There are no miters [REF, from the BOM].

## 1. Base construction (the house style)

The load path works like this:
- The deck carries the product.
- The stringers, running lengthwise, carry the deck.
- The skids, running across the width, carry the stringers and bear on the floor.
- When the crate is on forks, the tines bear directly on the underside of the stringers inside the fork openings.

| Member | Rule |
|---|---|
| Skids | Run across **W**. Length = OD_W. Built from flat 2x6 plies stacked face to face; the reference uses 2 plies, 3.0 tall × 5.5 wide [REF]. The two end skids sit flush with the crate ends. The rest are evenly spaced (see §3.1). |
| Stringers | Flat 2x6, running along **L**. Length = OD_L. They sit on top of the skids. The two outer stringers sit flush with the inside face of the side sheathing. Intermediates are evenly spaced (see §3.2). |
| Deck | Flat 2x6, running across **W**. Length = w, fit between the side sheathing. Boards butt against the end sheathing at both ends. Every deck board rests on all the stringers, and on at least 2 of them (Pack 1 rule, now applied to the floor). |
| Fork entry | 2-way, from the **long faces**, into the gaps between skids. The end faces are closed off by the end skids. |

**Deck board count.** ⚠ The formula in the spec, `ceil(l / (5.5 + gap))`, is wrong. At the reference size it returns 11 boards, and only 10 fit. Use this instead:
```
n_deck = floor((l + g_min) / (5.5 + g_min))
g      = (l − n_deck × 5.5) / (n_deck − 1)      # spread the gap evenly
if g > g_max: add one ripped filler board at mid-length, width = the leftover gap minus 2×g_min
```
- g_min [INPUT] has a proposed default of 0.10 [REF]. g_max [INPUT] is for Peter to set.
- Check: at l = 56.125, n = 10 and g = 0.125 [GEOM], which matches the 10 boards in the reference.
- Deck board length = w. The BOM value of 31.1225 is a 0.0025 modeling artifact. An optional fit clearance, deck_fit [INPUT], defaults to 0.

## 2. Walls and lid

**Side walls (long faces).** These wrap around the end walls.
- The sheathing is OD_L long and H_side = t_str + t_deck + h tall.
- The sheathing laps down over the stringer and deck edges and bears on the skid tops. It never goes below the skid top, so the fork openings stay clear.
- The frame is flat 2x4 on the **outside** of the sheathing:
  - Bottom and top rails are OD_L long.
  - Verticals butt between the rails and are H_side − 2 × 3.5 long.
  - The end verticals sit flush with the crate ends.

**End walls (short faces).** These fit between the side sheathing.
- The sheathing is w wide and H_end = t_deck + h tall. It sits on the stringers, and the deck butts into it.
- The frame is flat 2x4 on the outside:
  - Rails are w long.
  - Verticals are H_end − 7.0 long, placed flush with the inside face of the side sheathing.

**Lid.**
- The sheet is OD_W × OD_L and caps all four walls.
- A perimeter frame of flat 2x4 cleats sits on **top** of the sheet:
  - The long cleats are OD_L long.
  - The cross cleats butt between them and are OD_W − 7.0 long.
- There are no joists under the sheet [REF].

**Diagonals.** The reference has none [REF]. Sheathed walls get no diagonals by default. Diagonals are generated only when:
- the wall is open or unsheathed (an option), or
- Peter turns on a "diagonal bracing" option. See Decision D6.

## 3. Scaling rules

These rules apply as the crate gets bigger or heavier. Each check below gives the reference value, which is the proposed default until Peter sets a limit.

### 3.1 Intermediate skids
```
n_skid = max(3, ceil((OD_L − b_skid) / P_skid_max) + 1)      # b_skid = skid width, 5.5
evenly spaced; end skids flush with the crate ends
fork gap = (OD_L − n_skid × b_skid) / (n_skid − 1)
```
- P_skid_max [INPUT] is the maximum skid center-to-center spacing. The proposed default is 27.25 [REF]. It is really limited by stringer bending, because the stringers span from skid to skid (see §4).
- Every fork gap must be at least fork_gap_min [INPUT]. If adding skids pushes any gap below that, **fail** with "skids crowd fork entry". Do not quietly drop a skid.
- If there are product load points [INPUT, optional], put a skid under each concentrated load point, or within [INPUT] of it. Rebalance the remaining skids.
- If there are more than 3 skids, the forks may use any two gaps. The generator should report which gaps give a balanced lift about the center of gravity. The CG is an [INPUT] that defaults to the geometric center.

### 3.2 Intermediate stringers
```
n_str = max(3, ceil((w − b_str) / S_str_max) + 1)      # b_str = 5.5
outer stringers flush with the inside of the side sheathing, the rest evenly spaced
```
- S_str_max [INPUT] is the maximum stringer center-to-center spacing, which is the deck span. The proposed default is 12.8125 [REF]. That is exactly (31.125 − 5.5) / 2; do not round it to 12.81, or the reference size would get a 4th stringer.
- The reference uses 3 stringers at w = 31.125. With this rule, a 4th stringer is added once w goes above 31.125.

### 3.3 Wall uprights and intermediate rails
- **Side walls.** Add intermediate verticals, evenly spaced, so the clear run between verticals is ≤ S_vert_max [INPUT]. The proposed default is 53.0 [REF]. That is a large span, so Peter should lower it (D5).
- **End walls.** Use the same rule. The reference clear run is 20.25 [REF].
- **Tall walls.** Add a horizontal intermediate rail when the clear height between rails is greater than H_rail_max [INPUT]. The proposed default is 29.0 [REF].
- **Panel seams.** A panel larger than stock size needs a seam. Stock size is panel_W × panel_L [INPUT], normally 48 × 96.
  - Every seam must land on a frame member: a vertical at a horizontal seam position, or a rail for a stacked seam.
  - Where the seam lands, use a doubled 2x4 or a 2x6 flat. Either one keeps the frame depth at 1.5, so the outside dimensions do not change.
  - Seams in the side walls and the end walls must not line up at the corners.
- **Frame splices.** A rail or long lid cleat longer than the stock length follows the Pack 2 splice rules (see §6).

### 3.4 Lid cross cleats
- Add intermediate cross cleats across W, evenly spaced, so the clear run between cross cleats is ≤ S_lid_max [INPUT]. The proposed default is 56.125 [REF], meaning the reference has none. That is almost certainly too large for anything bigger (D5).
- If OD_W grows so the short span of the lid sheet (the clear distance between the long cleats) is greater than S_lid_short_max [INPUT], add a center long cleat. The proposed default is 28.0 [REF].
- **Stackable / top-load option** [INPUT, off by default]: add lid joists **under** the sheet. They span the short direction, have one at each end, and follow the Pack 1 header rules. This is the only place the Pack 1 top headers survive (D7).

### 3.5 Weight
Weight never removes members. It only raises member size or count, using the tiers in §4.

## 4. Lumber and sheathing size by load

There are no load tables in the source. Peter or Master Panda fill in the tier limits. **Candidate sources** to pull them from are:
- ASTM D6251, *Wood-Cleated Panelboard Shipping Boxes*. This is the same construction family as this style.
- ASTM D6039, *Open and Covered Wood Crates*.

I have not pulled or verified values from either one. Until the limits exist, the generator should **warn** whenever gross weight > Tier A max.

| Tier | Gross weight | Skids | Stringers | Deck | Sheathing | Wall/lid frame |
|---|---|---|---|---|---|---|
| A (reference) | ≤ W_A [INPUT] | 2-ply 2x6 flat | 2x6 flat | 2x6 flat | 7/16 OSB | 2x4 flat |
| B | ≤ W_B [INPUT] | 3-ply 2x6 flat, or 4x6 flat | 2x6 flat at tighter S_str_max [INPUT] | 2x6 flat | t_B [INPUT] | 2x4 flat |
| C | ≤ W_C [INPUT] | 4x6 flat, or laminated plies at tighter P_skid_max [INPUT] | **2x6 on edge** | 2x6 flat | t_C [INPUT] | 2x4 or 2x6 flat |
| Over C | — | Fail: "exceeds house style, engineer it" | | | | |

These are geometry facts to guide the tier choice [GEOM], per 2x6:
- Flat: I = 1.55 in⁴, S = 2.06 in³.
- On edge: I = 20.8 in⁴, S = 7.56 in³.

A stringer **on edge is about 13× stiffer and 3.7× stronger in bending** than the flat stringers in the reference. It is the single biggest gain for heavy loads, but it adds 4.0 to the height (t_str changes from 1.5 to 5.5). Laying the wall framing flat keeps the frame depth at 1.5 whatever the member width. So a heavier tier changes the outside dimensions only through t_s (sheathing thickness) and the base stack.

## 5. Outside dimensions and height stack

```
bo      = t_frame + t_s                     # build-out per side; ref 1.5 + 0.4375 = 1.9375
OD_W    = w + 2·bo
OD_L    = l + 2·bo
h_skid  = n_ply × t_ply   (or 3.5 for 4x6 flat)   # ref 2 × 1.5 = 3.0 = fork-entry height
OD_H    = h_skid + t_str + t_deck + h + t_s(lid) + t_cleat
        = 3.0 + 1.5 + 1.5 + h + 0.4375 + 1.5      # ref: h = 33.0 gives 40.9375
H_side  = t_str + t_deck + h          # ref 36.0
H_end   = t_deck + h                  # ref 34.5
```
- Height with a 3.5 skid is h + 8.4375. With a 3-ply skid (4.5) it is h + 9.4375.
- **Regression tests** (the generator must reproduce these):
  1. Clear 31.125 × 56.125 × 33.0 gives OD 35.0 × 60.0 × 40.9375. The cut list must match `weldment_bom.csv` line for line: 19 × 2x6, 20 × 2x4, and 5 OSB panels, 44 pieces in total.
  2. The old default, clear 48 × 40 × 36, gives OD 51.875 × 43.875 × 43.9375 with the 3.0 skid.

**Cut list** (merge identical cuts across assemblies, like BOM item 5):
- 2x6:
  - n_ply × n_skid @ OD_W
  - n_str @ OD_L
  - n_deck @ w
- 2x4:
  - 4 @ OD_L (side rails) and 2 @ OD_L (long lid cleats)
  - 2 × n_vert_side @ (H_side − 7.0)
  - 4 @ w (end rails)
  - 2 × n_vert_end @ (H_end − 7.0)
  - (2 + n_lid_x) @ (OD_W − 7.0) (lid cross cleats)
- OSB:
  - 2 @ H_side × OD_L
  - 2 @ w × H_end
  - 1 @ OD_W × OD_L
  - Split any panel over stock size per §3.3.

## 6. How Pack 5 replaces Packs 1 and 2

| Earlier rule | Status | Pack 5 behavior |
|---|---|---|
| P1: entered size = product envelope; clear = product + 2×gap | **Carries over** | Unchanged |
| P1: outside = clear + 2×(member depth + sheathing) | **Replaced** | bo = t_frame + t_s = 1.9375. The frame sits outside the sheathing, and the base sits inside the side walls. |
| P1: height = skid + floor deck + clear + top header + top sheathing | **Replaced** | §5 stack: skid + stringer + deck + h + lid sheet + lid cleat. There are no top headers. |
| P1: top headers span the short direction, with deck boards across them | **Dropped from default** | The lid is sheet plus top cleats. Headers survive only as the optional stackable lid joists (§3.4, D7). |
| P1: ≥2 supports per board; header at each end; max-spacing input | **Carries over, moved to the floor** | Deck boards over stringers; outer stringers are required; S_str_max is the spacing input |
| P1: keep user orientation; lay-down only by option, with a warning | **Carries over** | Unchanged. Skids always run across the short plan dimension. |
| P2: wall sheathing laps the base perimeter member, flush with its bottom, never reaching the skid bottoms | **Modified** | Side sheathing laps the stringer and deck edges down to the skid top and bears on the skids. End sheathing sits on the stringers. Nothing goes below the skid top, so fork entry stays clear. |
| P2 / morning: wall corner lap | **Replaced** | The side walls wrap the end walls. Side sheathing and rails run the full OD_L, and the end panels fit between them. |
| P2: splices (longer stock first, then laminate, then a scabbed butt splice; max 1 per member; staggered; kept away from forks, loads and ends; scabs on the BOM; fail "needs longer stock") | **Carries over** | Applies to skids, stringers, rails and lid cleats. **Skids:** stagger the butt joints between plies so no two plies are jointed within [INPUT] of each other. **Stringers:** a butt joint centered over a skid is preferred over a mid-span scab. "Fork zones" now means the gaps between skids. Panel seams go on frame members (§3.3). |
| Old example construction: 4x4 skids along L, 4x4 end cross skids, 1x6 floor, 1x4 cleats and corner posts, 2x3 lid braces | **Dropped** | Replaced by the house style above |

## 7. Decisions for Peter

- **D1. Fork-entry height.** The reference gives 3.0, which is tight for many pallet jacks and forks. Options:
  - (a) Keep 3.0 (2-ply 2x6).
  - (b) **4x6 laid flat, 3.5 × 5.5.** This is the same footprint, so the plan geometry is unchanged, and it gives one piece per skid. This is **Mech's recommended default**, pending a check against the shop's lowest-fork-height equipment, fork_h_min [INPUT].
  - (c) 3-ply 2x6, 4.5. This uses the same stock as the rest of the base, with more pieces.
  - The generator should expose h_skid as an input either way, and fail whenever h_skid < fork_h_min.
- **D2. Tier weight limits and sheathing thicknesses** (§4): W_A, W_B, W_C, t_B and t_C. The source to use is ASTM D6251/D6039 or shop history.
- **D3. Fastener schedule and lumber species/grade.** The model and BOM contain none. The generator cannot put nails or screws on the BOM until Peter supplies a schedule.
- **D4. Fork gap minimum** (fork_gap_min) and whether a **4-way entry** option is wanted. The house style is 2-way only.
- **D5. Span limits** S_vert_max, H_rail_max, S_lid_max and S_lid_short_max. The reference values (53, 29, 56, 28) are simply what one small crate happened to use. They are not proven limits.
- **D6. Diagonals** on sheathed walls: never, or as an option?
- **D7. Stackable lid option** with joists under the sheet: wanted or not?
- **D8. Export / ISPM 15** heat-treated stamp requirement: add it as a flag on the BOM?
