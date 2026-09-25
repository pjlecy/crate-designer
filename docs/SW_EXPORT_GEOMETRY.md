# SW Export geometry contract (Rev S)

Rev S replaces the Rev R rules (inset L−3/W−3 frame, L/W treated as the clear opening, headers only at the ends).
Code: `SWExport.ComputeCrateGeom` / `WriteSWExportPlacement`, called from `UIHelpers.GenerateCrateFromSize`.
Generate, the Designer BOM, the Layout tab and `Exports\sw_placement.csv` all use the same `CrateGeom`.

## Inputs (Designer Calculator)

| Cell | Meaning |
|---|---|
| K2 / M2 / K3 | **Product** length / width / height envelope (in). H = 0 ⇒ pallet only |
| M3 | Air gap per side (in) |
| K10 | **Max top header spacing (in)** — shop standard, intentionally blank until set. Blank ⇒ floor gets end headers only, lid gets 2 intermediates, and a warning is shown |
| M10 | Allow lay-down / any orientation (`No` default / `Yes`) |
| K11 | Top gap (in); blank = same as M3 |
| M11 | Bottom cushion gap (in); 0 = off (no gap under the product) |
| N4 / N5 / K7 | Wall / lid / floor sheet material (`(none)` = omit) |
| K4 / M4, K5 / M5, K6 / M6 | Skid profile / qty, top deck profile / qty, bottom deck profile / qty |

Outputs: P10 / Q10:S10 outside L×W×H, P11 / Q11:S11 clear inside L×W×H, T10 geometry warnings.

## Orientation

L/W/H are kept as entered with H up. Only when M10 = Yes and the product is taller than its smallest plan dimension,
the smallest dimension is swapped into H (e.g. `24x24x60 reoriented to 60x24x24 - part lies on side`, shown in T10).

## Coordinate frame

- Origin: outside corner of the crate at floor level `(0, 0, 0)`; +X = L as entered, +Y = W, +Z up; inches.
- "Long axis" = the longer of outside L/W. Skids run along it; floor and lid headers span the short axis.

## Sizes

With `d` = 1.5 (2x4 thickness), `f` = 3.5 (2x4 face), `s` = wall sheet thickness (0 without walls):

- Clear L = product L + 2·gap, clear W = product W + 2·gap
- Clear H = product H + top gap + bottom cushion gap
- Outside L/W = clear + 2·(d + s)
- Outside H = bottom deck + skid + floor header + top deck + floor sheet + clear H + lid header (2.5, 2x3 on edge) + lid sheet
- Pallet: footprint = product + 2·gap, height = bottom deck + skid + top deck (+ floor sheet)

Frame inside faces sit exactly on the clear boundary; nothing enters the clear box.

## Stack (Z)

1. Optional bottom deck (spans the short axis, spaced along the long axis)
2. Skids along the long axis (K4 × M4)
3. **Floor headers** (skid profile) spanning the short axis: one flush at each end + intermediates
   `ceil((long − face) / K10) − 1`, evenly spaced
4. Optional top deck along the long axis (perpendicular to the headers) — every board bears on every header
5. Optional floor sheet (K7). With no top deck, a warning is raised if a sheet joint does not land on a header
6. Wall frame (flat 2x4 in a band just inside the sheathing): bottom/top rails (cut = clear L), stiles
   (cut = clear W + 2d − 2f), 4 corner posts (cut = frame height)
7. Sheathed walls ⇒ 1x4 cleats on the sheathing's inside face; open walls ⇒ 2x4 diagonals (never both)
8. **Lid headers** 2x3 on edge spanning the short axis between the top rails; the top stiles act as end headers,
   intermediates by the same K10 spacing (2 when blank). Warns if a lid sheet joint misses a header
9. Panels: side walls outside L × frame H, end walls (outside W − 2s) × frame H, lid / floor outside L × W

## Actual lumber section

| ProfileKey | Thickness | Face |
|---|---|---|
| 1x4 | 0.75 | 3.5 |
| 1x6 | 0.75 | 5.5 |
| 2x3 | 1.5 | 2.5 |
| 2x4 | 1.5 | 3.5 |
| 2x6 | 1.5 | 5.5 |
| 4x4 | 3.5 | 3.5 |
| 4x6 | 3.5 | 5.5 |

## SW Export sheet / sw_placement.csv columns

`A` MemberID · `B` Group · `C` ProfileKey · `D` QtyInstance(=1) · `E–G` X1 Y1 Z1 · `H–J` X2 Y2 Z2 (centerline) ·
`K` Length · `L` Description · `M` FaceIn · `N` ThickIn · `O` ThickAxis (X/Y/Z: the axis the thickness runs along).

Columns M–O are new in Rev S; the SolidWorks macro reads only A–L, so old macros still load the file.
Group names are unchanged from Rev R (`BottomEnd` = floor header, `LidBrace` = lid header) so Layout colors still apply.

## Verification

`tests\build\pack2_verify.py` measures the clear opening, clear-box intrusions and top-deck support directly from
`sw_placement.csv` (see `tests\build\pack2_report.md`).
