# SW Export geometry contract (Rev T, house style)

Rev T (pack 5) replaces the Rev S frame (4x4 skids along the long axis, floor headers, top deck, 1x4 cleats, 2x3 lid
headers) with Peter's reference house-style crate: `reference\crate_style_spec.md` and
`reference\crate_pack5_house_style_rules.md`.
Code: `HouseStyle.ComputeHouseGeom` / `BuildHouseMembers`, `SWExport.WriteSWExportPlacement`, called from
`UIHelpers.GenerateCrateFromSize`. The Designer BOM, the Layout tab and `Exports\sw_placement.csv` all come from the
same member list.

## Inputs (Designer Calculator)

| Cell | Meaning |
|---|---|
| K2 / M2 / K3 | Product length / width / height (in). H = 0 means pallet only |
| M3 | Air gap per side (in) |
| M10 | Allow lay-down (`No` default / `Yes`) |
| K11 / M11 | Top gap (blank = M3) / bottom cushion gap |
| N4 / N5 | Wall / lid sheathing (`OSB 7/16` default). N4 `(none)` = open 2x4 frames with diagonals; N5 `(none)` = no lid |
| AH35:AH57 | HOUSE STYLE INPUTS (skid build, fork limits, span limits, deck gaps, diagonals, stackable lid, weight tiers, fasteners, species) |
| AE7 | Product weight (lb), used for the weight tier |

K4:K7 and M4:M6 are outputs now (skids, fork gap, stringers, deck boards, deck gap, skid height, weight tier).
K10, AH14, AH15 and AH23 are retired (greyed, labelled RETIRED).

## Orientation and frame

- The clear inside is `l x w x h`: l = the longer plan side + 2·gap, w = the shorter + 2·gap, h = product H + top gap
  + bottom cushion. The long side always runs along X (a W > L entry is noted in T10). M10 = Yes still lays a tall
  part on its side first.
- Origin: outside corner at floor level; +X = length, +Y = width, +Z up; inches.
- The reference STEP uses X = width, Y = up, Z = length. The SolidWorks macro can build in those axes
  (`MATCH_REFERENCE_AXES = True` in `sw_macros\ExportCrateWeldment.bas`).

## Sizes

`t_s` = wall sheathing thickness (0.4375 for OSB 7/16), `t_lid` = lid sheathing thickness, `h_skid` = 3.0 / 4.5 / 3.5
for 2-ply 2x6 / 3-ply 2x6 / 4x6 flat.

- Wall build-out `bo` = 1.5 + t_s (1.9375 for OSB 7/16); 1.5 for open frames; 0 for a pallet.
- OD_L = l + 2·bo, OD_W = w + 2·bo.
- OD_H = h_skid + 1.5 (stringer) + 1.5 (deck) + h + t_lid + 1.5 (lid cleat); +3.5 with the stackable lid (joists on
  edge); without a lid the walls stop at h and the lid terms drop out. Pallet: h_skid + 3.
- Reference (a), inside 56.125 × 31.125 × 33: OD 60 × 35 × 40.9375, 44 bodies.

## Members (bottom up)

| Group (CSV col B) | Member | Rule |
|---|---|---|
| Skid | 2x6 plies (or 4x6) across Y, full OD_W | n_skid = max(3, ceil((OD_L − 5.5)/P_skid_max) + 1), end skids flush with the ends, the rest evenly spaced |
| Stringer | 2x6 flat along X on the skids, full OD_L | n_str = max(3, ceil((w − 5.5)/S_str_max) + 1); outer two flush with the inside face of the side sheathing |
| Deck / DeckFiller | 2x6 flat across Y on the stringers, cut w | n_deck = floor((l + g_min)/(5.5 + g_min)); gap = (l − 5.5·n)/(n − 1); above g_max one ripped filler board at mid-length |
| SideRail, SideVert | flat 2x4 outside the side sheathing | rails run the full OD_L; verticals butt between the rails; spans by S_vert_max / H_rail_max |
| EndRail, EndVert | flat 2x4 outside the end sheathing | end walls sit on the stringers between the side sheathing |
| Diag | 2x4 across each bay | forced on open frames, optional (DiagBracing) on sheathed ones |
| LidCleat, LidCross | flat 2x4 on top of the lid sheet | long cleats full OD_L (n by S_lid_short_max), cross cleats between them (n by S_lid_max) |
| LidJoist | 2x4 on edge under the lid sheet | stackable lid only |
| PanelSide / PanelEnd / PanelLid | OSB sheets | side = H_side × OD_L from the skid top, end = w × H_end from the stringer top, lid = OD_W × OD_L |

A panel larger than the largest active stock sheet of its material (48 × 120 for OSB 7/16 in the stock table; 96 × 48
when the material is not stocked) is split on frame member centres. Those members are upgraded to 2x6 and tagged
"at panel seam" in the BOM.

## Over-length members

A member longer than the longest active stock of its profile is spliced once (pack 4 standards, AH16:AH22):

- skid plies: joints at ±stagger/2 about the centre, the other plies bridge each joint (no scab);
- stringers and deck boards: the joint sits over a support centre (skid / stringer) on the 1/8 in grid (a centre
  exactly half-way goes to the lower grid point), adjacent members alternate between two supports at least
  SpliceStagger apart (no scab);
- wall rails, lid cleats: joint on the 1/8 in grid nearest the centre, outside the keep-outs, with 1 scab on sheathed
  frames (frame is outside the sheathing) or 2 on open frames; 4x6 skids get 2 scabs;
- over 2 × stock or no legal joint: flagged `[needs longer stock]`.

A spliced member is written to the CSV as its two cut pieces with the same `SPn` in column P.

## SW Export sheet / sw_placement.csv columns

`A` MemberID · `B` Group · `C` ProfileKey · `D` QtyInstance (= 1) · `E–G` X1 Y1 Z1 · `H–J` X2 Y2 Z2 · `K` Length ·
`L` Description · `M` FaceIn · `N` ThickIn · `O` ThickAxis · `P` SpliceID. Coordinates have 6 decimals.

Lumber: X1..Z2 is the member centreline, `FaceIn` the width across it, `ThickIn` the thickness along `ThickAxis`.
Panels (Group starting with `Panel`): X1..Z2 are opposite corners of the sheet, `ThickAxis` is the sheet normal.

## Actual lumber section

| ProfileKey | Thickness | Face |
|---|---|---|
| 2x4 | 1.5 | 3.5 |
| 2x6 | 1.5 | 5.5 |
| 4x6 | 3.5 | 5.5 |

## Verification

`tests\run_crate_tests.py` measures every case from `sw_placement.csv`: the clear box, nothing inside it, deck on
≥ 2 stringers, stringers on ≥ 2 skids, fork openings clear, sheathing bottoms / tops, frames outside the sheathing,
the lid capping the footprint, splice joints, and for (a) every one of the 44 bodies against the reference spec
positions (`tests\pack5_checks.py`).
