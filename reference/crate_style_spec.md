# Reference crate construction spec — "crate example.STEP" (Peter's reference style)

Source: Inkbox grokrabbit@inkboxmail.com, from Peter Lecy <pjlecy@gmail.com>, subject "Re: Rabbit: morning brief — Friday, September 25, 2026" (body: "give this to master panda"), received 12:23 PM CT, Fri Sep 25, 2026.
File: `/workspace/step/crate example.STEP` (481,166 bytes). SolidWorks 2024 / SwSTEP 2.0, AP203 (CONFIG_CONTROL_DESIGN), units **INCH**, created 2026-09-25 12:22 CT. Author and organization fields are blank.
Structure: **one PRODUCT ("crate example"), a multibody part with 44 solid bodies**. It is not an assembly, so there are no instances. Body names come from SolidWorks weldment/feature names ("Dimensional lumber 2 X 6", "2 X 4", Mirror/LPattern, Boss-Extrude = sheathing).
All bodies are simple 6-face boxes. There are **no holes, no cylindrical faces, and no fastener, bolt, or nail bodies**. Every joint is a plain butt or lap contact.

## Coordinate frame used below (native file axes)
- **X = width** (0 to 35.000), **Y = up** (0 to 40.937), **Z = length** (0 to 60.000). Origin is at a bottom corner.
- Lumber is at actual sizes: 2x4 = 1.5 x 3.5, 2x6 = 1.5 x 5.5. Sheathing is 0.4375. **The BOM confirms it is 7/16 OSB.**

## Overall sizes
| | W (X) | L (Z) | H (Y) |
|---|---|---|---|
| Outside | 35.000 in (889.0 mm) | 60.000 in (1524.0 mm) | 40.937 in (1039.8 mm) |
| Clear inside | 31.125 (between side sheathing) | 56.125 (between end sheathing) | 33.000 (deck top 6.0 to lid underside 39.0) |
| Outside minus inside | 3.875 | 3.875 | 7.937 |

Clearance rules implied by the model: **inside + 2 x (1.5 framing + 0.4375 sheathing) = outside**, the same on width and length (1.9375 per side).
For height: 6.0 (base stack) + 33.0 clear + 0.4375 lid sheet + 1.5 lid cleat = 40.937.
**Ground clearance under the side sheathing is 3.0 in.** The side sheathing and the side-frame bottom rail start at Y = 3.0, on top of the skids.
The end sheathing starts at Y = 4.5, on top of the stringers.

## 1. Base (Y 0 to 6.0)
**Skids: 3, running ACROSS the width (along X), full 35.0 length.**
- Each skid is **two 2x6 laid flat and stacked** (bodies 1-6). The layers are Y 0-1.5 and 1.5-3.0, so each skid is 3.0 tall x 5.5 wide.
- Positions in Z: **0-5.5 (flush with one end), 27.25-32.75 (centered), 54.5-60 (flush with the other end)**. That is one at each end plus one at the center. The clear gaps between skids are 21.75.
- The skid length equals the crate outside width (35.0). The skids run under the side walls, and the side walls bear on them.

**Stringers (floor joists): 3 x 2x6 laid flat, running LENGTHWISE (along Z), full 60.0 length**, on top of the skids at Y 3.0-4.5 (bodies 7-9).
- X positions: 1.937-7.437, 14.75-20.25, 27.56-33.06.
- The outer stringers sit flush with the inner face of the side sheathing (X = 1.9375 and 33.0625). The middle one is centered (center at 17.5).
- Center spacing is about 12.81 (4.69 / 17.5 / 30.31).
- Rule: an outer stringer at each side inside the walls, plus one on the center line.

**Floor deck: 10 x 2x6 laid flat, running ACROSS the width (along X)**, at Y 4.5-6.0, each 31.125 long (bodies 10-19).
- They fit exactly between the side sheathing (X 1.9375-33.0625).
- Z positions: the first board is at 1.94-7.44. The rest start at 7.76 and repeat every **5.6 pitch (0.10 gap)** up to the last board at 52.56-58.06.
- Boards butt against the end sheathing at both ends (Z 1.94 and 58.06).
- Oddity: the pattern was built from the far end. That leaves a **0.32 gap between boards 1 and 2** where every other gap is 0.10. For the designer, use deck count = ceil(clear length / (5.5 + gap)) with an evenly spread gap.
- No floor sheet. No separate floor headers: the end skids act as headers.

**Fork entry: 2-way, from the LONG sides (the X faces).**
- Openings are between skids: Z 5.5-27.25 and 32.75-54.5, each **21.75 wide x 3.0 high**. There are no notches.
- The skids block the end faces.
- At the end faces, there is also a 1.5-high slot between stringers (Y 3.0-4.5) below the end sheathing. This is not usable for forks.
- ⚠ 3.0 in of fork height is tight for standard forks or pallet jacks, which typically need 3.5-4 in. This may be intentional because the 2x6-flat skids are low-profile, or it may be an oversight. Confirm with Peter.

## 2. Side walls (the long faces at X = 0 and X = 35), Y 3.0-39.0
- **Sheathing:** 0.4375 panel, **36.0 H x 60.0 L (the full crate length)**. It sits at X 1.5-1.9375 (and mirrored at 33.0625-33.5), spanning Y 3.0-39.0.
  - It laps down over the stringer and deck edges (Y 3.0-6.0, a 3.0 lap below the deck top) and bears on the skids.
- **Framing is on the OUTSIDE of the sheathing** (X 0-1.5). All members are 2x4 laid flat against the panel (1.5 deep, 3.5 wide face):
  - Bottom rail: full 60.0 long, Y 3.0-6.5
  - Top rail: full 60.0 long, Y 35.5-39.0
  - End verticals: 2 per wall, 29.0 long between the rails (Y 6.5-35.5), at Z 0-3.5 and 56.5-60 (flush with the crate ends)
  - **There are no intermediate verticals and no diagonals.** The panel spans about 53 in clear between verticals. That is fine for this size, but the designer probably needs a spacing rule for longer crates. **The reference does not show one (ambiguous).**
- Joinery: the rails run through and the verticals butt between them. The side-wall ends are flush with the crate ends (Z 0 and 60). **The side walls overlap (enclose) the end walls.**

## 3. End walls (the short faces at Z = 0 and Z = 60), Y 4.5-39.0
- **Sheathing:** 0.4375 panel, **31.125 W x 34.5 H**. It sits at Z 1.5-1.9375 (mirrored at 58.0625-58.5), X 1.9375-33.0625, and fits *between* the side sheathing.
  - The bottom sits on the stringers (Y 4.5). It laps the deck edge by 1.5 (the deck butts into it). The top is at 39.0, level with the side walls.
- **Framing is on the OUTSIDE** (Z 0-1.5). All members are 2x4 flat:
  - Bottom rail: 31.125 long, Y 4.5-8.0
  - Top rail: 31.125 long, Y 35.5-39.0
  - 2 verticals, 27.5 long (Y 8.0-35.5), at X 1.937-5.437 and 29.562-33.062. The verticals butt between the rails.
  - No intermediate verticals and no diagonals.
- The end-wall framing sits *inside* the side walls' footprint. It butts against the inner face of the side sheathing, next to the side-wall end verticals.

## 4. Top / lid (Y 39.0-40.937)
- **Lid sheet:** 0.4375, **35.0 x 60.0, the full outside footprint**. It sits on top of all four wall top edges and overhangs to the outer face of the wall framing, so it caps the walls.
- **Cleats on TOP of the sheet (outside):** a perimeter frame of 2x4 laid flat (1.5 tall):
  - 2 long cleats, 60.0 long, at X 0-3.5 and 31.5-35
  - 2 cross cleats, 28.0 long, at Z 0-3.5 and 56.5-60, butting between the long cleats
- No intermediate lid headers or cross cleats. There are no joists under the sheet: the lid sheet spans 31.125 x 56.125 unsupported. **This may be ambiguous or intentional for this size.**

## 5. Joinery / fasteners
- Everything is a plain butt or lap joint. Stacked skid plies touch face to face.
- **No fastener, bolt, nail, lag, or hole geometry exists in the file.** The zero cylindrical faces confirm this, and the BOM has no hardware lines. Fastening method is not specified.

## 6. Parametric rules to implement (derived; confirm with Peter)
| Item | Rule from the reference |
|---|---|
| Skids | 3 across width (2 at the ends + 1 at center); 2 x 2x6 flat laminated (3.0 H x 5.5 W); length = outside W |
| Stringers | 2x6 flat along length, full outside L; outer two flush with the inner sheathing faces, plus the center line (3 total at 31 in clear; spacing rule for wider crates unknown) |
| Deck | 2x6 flat across width, length = clear W; about 0.1 gap; butts the end sheathing |
| Side wall | Sheathing H = 36.0 = clear H (33) + 3.0 lap (from skid top to deck top); length = outside L; 2x4-flat perimeter frame outside; verticals only at the ends |
| End wall | Sheathing = clear W x (clear H + 1.5); fits between the side walls; 2x4-flat perimeter frame outside |
| Lid | Sheet = outside W x L; 2x4-flat perimeter cleats on top |
| Wall build-out per side | 1.5 frame + 0.4375 sheet = 1.9375 |
| Height stack | 3.0 skid + 1.5 stringer + 1.5 deck + clear H + 0.4375 + 1.5 |

## 7. Comparison with the crate designer defaults (48x40x36 product; clear 48x40x36; outside 52.5x44.5x47.5)
- The reference is **35 x 60 x 40.94 outside / 31.125 x 56.125 x 33.0 clear**. It is a different size, so compare construction only.
- Applying the reference rules to a 48 x 40 x 36 clear size gives outside **51.875 x 43.875 x 43.937**. The designer's outside is 52.5 x 44.5 x 47.5.
  - The designer adds 2.25 per side on W/L (versus 1.9375 here) and 11.5 on height (versus 7.94 here).
- Construction differences versus the designer's example BOM (`crate_review/examples/Example_Crate_Lumber_SW_BOM.csv`):

| Designer example | Reference |
|---|---|
| 4x4 skids on edge along the length, plus 4x4 end cross skids | 3 laminated 2x6-flat skids across the width only (fork entry from the long sides) |
| 1x6 floor boards | 2x6-flat deck over 2x6-flat stringers |
| 1x4 wall nailing cleats and corner posts (40 in) | 2x4-flat perimeter frames on each panel, no separate corner posts |
| 2x3 lid braces | No lid braces; perimeter 2x4 cleats only |
| Diagonals (only for open walls) | Diagonals: none, which is consistent because the walls are sheathed |

## Totals
44 bodies: **19 x 2x6 pieces, 20 x 2x4 pieces, 5 x 7/16 OSB panels** (corrected after the BOM check; the first draft wrongly said 23 x 2x6 / 16 x 2x4) (2 side 36x60, 2 end 31.125x34.5, 1 lid 35x60).
Solid volume 13,558 in³ (lumber 9,809 in³ ≈ 68.1 actual bd-ft).

## Renders
- `/workspace/step/annotated_construction.png`: base plan, long-side elevation, and mid-length cross-section, with dimensions
- `/workspace/step/render_iso.png`, `render_front.png` (end face), `render_top.png`, `render_right.png` (long side / fork face), `render_iso_nolid.png` (lid, one side, and one end hidden to show the base)
- Data: `/workspace/step/parts.json` (per-body bounding boxes, volumes, areas); scripts: `analyze.py`, `render.py`, `annot.py` (venv at `/workspace/step/.venv`, OCP + matplotlib)

## BOM confirmation (SolidWorks weldment cut list, received 12:27 PM CT)
Source: Inkbox grokrabbit@inkboxmail.com, from Peter Lecy <pjlecy@gmail.com>, a second reply in the same thread ("Re: Rabbit: morning brief — Friday, September 25, 2026", no body text).
Attachment: `/workspace/step/example crate weldment bom.xls` (25,088 bytes, Excel 97 .xls, author Peter Lecy). Extracted to `/workspace/step/weldment_bom.csv`.
The BOM has only four columns (ITEM NO., QTY., DESCRIPTION, LENGTH). There are no angle, miter, material-grade, or fastener columns.

| Item | Qty | Description | Length / size (in) | Matches model bodies |
|---|---|---|---|---|
| 1 | 6 | 2" x 6" | 35.0 | Skid plies (3 skids x 2 plies, laid flat) ✔ |
| 2 | 3 | 2" x 6" | 60.0 | Lengthwise stringers ✔ |
| 3 | 10 | 2" x 6" | 31.1225 | Floor deck boards ✔ (model 31.123) |
| 4 | 2 | 7/16 OSB | 36.000 x 60.000 | Side sheathing ✔ |
| 5 | 6 | 2" x 4" | 60.0 | 4 side-wall rails (top and bottom, both sides) + 2 long lid cleats ✔ |
| 6 | 4 | 2" x 4" | 29.0 | Side-wall end verticals ✔ |
| 7 | 2 | 7/16 OSB | 31.125 x 34.500 | End sheathing ✔ |
| 8 | 4 | 2" x 4" | 31.125 | End-wall top and bottom rails ✔ |
| 9 | 4 | 2" x 4" | 27.5 | End-wall verticals ✔ |
| 10 | 1 | 7/16 OSB | 60.000 x 35.000 | Lid sheet ✔ |
| 11 | 2 | 2" x 4" | 28.0 | Lid cross cleats ✔ |

**Result: every BOM line matches the STEP geometry in quantity, profile, and length.**
Totals are 19 x 2x6 + 20 x 2x4 + 5 OSB panels = 44 bodies. That matches the 44 solid bodies in the STEP.

What the BOM confirmed or changed:
- **CORRECTED: member counts.** The earlier summary said "23 x 2x6, 16 x 2x4". The correct counts are **19 x 2x6 (6 + 3 + 10) and 20 x 2x4 (6 + 4 + 4 + 4 + 2)**. The 5 panels were correct. The per-body table in the spec was already right; only the totals line was wrong, and it has been fixed above.
- **RESOLVED: sheathing material.** It is **7/16 OSB** on all five panels (sides, ends, and lid).
- **CONFIRMED: no angle or miter cuts.** The cut list has no angle columns, and every body is a 6-face rectangular box, so all cuts are **square**.
- **CONFIRMED: no fasteners or hardware** in the BOM or the model. There are no description notes beyond the profile.
- **CONFIRMED: dimensional lumber** is nominal 2x4 / 2x6 at actual 1.5 x 3.5 / 1.5 x 5.5. No species or grade is given.
- **NOTE: deck board length.** The BOM gives 31.1225, which is 0.0025 shorter than the 31.125 clear width. This is almost certainly a modeling artifact. Use **deck length = clear inside width** (or subtract a nominal 1/16 fit clearance if Peter prefers).
- **CONFIRMED: the lid cleats reuse the 60-in 2x4 cut.** Item 5 combines the side rails and the long lid cleats, so the designer can merge identical cuts across assemblies in its cut list.

Cut-list rules for the designer, in terms of outside W, L and clear w, l, h:
- 2x6: 6 @ W; 3 @ L; N_deck @ w
- 2x4: 4 + 2 @ L; 4 @ (h + 3.0 − 7.0) = 29.0; 4 @ w; 4 @ (end-sheathing height − 7.0) = 27.5; 2 @ (W − 7.0) = 28.0
- OSB: 2 @ (h + 3.0) x L; 2 @ w x (h + 1.5); 1 @ L x W

Lineal footage: 2x6 = 701.2 in (58.4 ft, about 58 nominal bd-ft); 2x4 = 766.5 in (63.9 ft, about 43 nominal bd-ft). OSB: 2 x (36 x 60) + 2 x (31.125 x 34.5) + (35 x 60) = about 60.9 sq ft.

Still open (the BOM does not settle these):
1. Fork-opening height is only 3.0 in (the skids are two 2x6 laid flat). Is this intended?
2. Fastener schedule (nails, screws, or bolts) and lumber species or grade.
3. Scaling rules for larger crates: when to add intermediate wall verticals, lid cleats or joists, more stringers, or more skids.
4. Deck gap rule (the model has 0.10 gaps plus one 0.32 gap).
