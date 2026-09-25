# Rebuilding the SolidWorks macro (Rev T)

`ExportCrateWeldment.bas` in this folder is the macro **source**. A real `.swp` has to be made once, inside
SolidWorks, on a PC that has it. None of the Rev S or Rev T macro changes have been run in SolidWorks yet; the
reference check in section 4 is the acceptance test. The source compiles as VBA
(`python tests\build\sw_macro_syntax_check.py` compiles it in a scratch Excel workbook, with SolidWorks calls stubbed;
nothing SolidWorks-related runs).

## 1. Build the .swp (once, about 5 minutes)

1. In Excel, open `Lumber_Efficiency_Designer_Calculator_RevT.xlsm` and press **Generate**
   (this writes `Exports\sw_placement.csv`).
2. In SolidWorks: **Tools → Macro → New…**, save it as
   `<designer folder>\sw_macros\ExportCrateWeldment.swp`. The VBA editor opens.
3. In the VBA editor: delete the empty module SolidWorks created (`Module1` or similar),
   then **File → Import File…** → `sw_macros\ExportCrateWeldment.bas`.
   The module must be named `ExportCrateWeldment` (the Excel button calls
   `ExportCrateWeldment.main`).
4. **Debug → Compile VBAProject**. It should compile with no references beyond the
   SolidWorks defaults (everything is late-bound `Object`).
5. **File → Save**, close the VBA editor.

Once `sw_macros\ExportCrateWeldment.swp` exists, the Excel **Export to SolidWorks** button
finds it and launches it through `RunMacro2`. Until then the button only writes the CSV and
says the macro has not been built.

## 2. What changed in the macro source

| Rev | Area | Change |
|---|---|---|
| T | House style | Builds whatever the pack 5 CSV lists: 2x6 ply skids across the width, flat 2x6 stringers and deck, flat 2x4 wall frames outside the OSB sheathing, lid sheet with 2x4 cleats on top. A spliced member arrives as its two pieces (column P `SPn`) |
| T | Weldment groups | Grouped by profile + run axis + thickness axis (was profile only), so each Structural Member group needs one profile rotation. Angled diagonals are always solid boxes |
| T | Reference axes | `Const MATCH_REFERENCE_AXES` (default `False`). `True` builds in the reference STEP's axes (X = width, Y = up, Z = length) instead of the CSV's (X = length, Y = width, Z = up), so the part can be overlaid on `reference\crate example.STEP` |
| T | Finish message | Body count per CSV group and the bounding box computed from the CSV, next to the reference numbers |
| S | Panels | Solid box from the CSV `FaceIn` / `ThickIn` / `ThickAxis` columns at the real sheet thickness |
| S | Diagonals | Angled solid along the real start → end line |
| S | Box transform | SolidWorks `MathTransform` layout: 0–8 rotation, 9–11 translation, 12 scale; `CreateBodyFromBox3` orientation checked with `GetBodyBox` |
| S | Profiles / folder | `sw_profiles\profile_map.csv` first, built-in table as fallback; designer folder from `CRATE_DESIGNER_ROOT`, the folder above the macro, then `crate_root.txt` |

The macro reads `sw_placement.csv` columns A–O:
`MemberID, Group, ProfileKey, QtyInstance, X1, Y1, Z1, X2, Y2, Z2, Length, Description, FaceIn, ThickIn, ThickAxis`
(column P `SpliceID` is informational). For lumber, X1..Z2 is the member centreline. For panels (`Group` starting
with `Panel`) X1..Z2 are opposite corners of the sheet and `ThickAxis` is the sheet normal. See
`docs\SW_EXPORT_GEOMETRY.md`.

## 3. Weldment profiles (optional)

Without profiles the macro builds every member as a solid box in the right orientation, which is the safest first
check. For real Structural Members (cut list with lengths inside SolidWorks):

1. **Tools → Macro → Run** → `ExportCrateWeldment.swp`, pick **CreateLumberProfiles**.
   It creates one centre-rectangle profile per row of `sw_profiles\profile_map.csv`.
2. If Structural Member rejects a generated file, open the `.sldprt`, then
   **File → Save As → Library Feature Part (*.sldlfp)** with the file name from
   `profile_map.csv`. See `sw_profiles\README.md`.
3. SolidWorks picks the profile rotation per group. Skids, stringers and deck boards must lie flat (1.5 in tall);
   wall frame members lie flat on the sheathing (1.5 in proud of it); lid cleats lie flat on the lid. Fix a wrong
   group with **Rotation angle 90** in its Structural Member PropertyManager.

## 4. Reference check (do this once after building the .swp)

1. Excel: inside 56.125 × 31.125 × 33, gap 0, walls and lid `OSB 7/16`, HOUSE STYLE INPUTS at their defaults
   (RevT is saved with exactly these inputs). Press **Generate**.
   Designer: outside 60 × 35 × 40.9375, clear 56.125 × 31.125 × 33, 39 lumber pieces + 5 panels.
2. Set `MATCH_REFERENCE_AXES = True` in the macro (optional, for an overlay), then press **Export to SolidWorks**.
3. The finish message should say **44 bodies** (Skid 6, Stringer 3, Deck 10, SideRail 4, SideVert 4, EndRail 4,
   EndVert 4, LidCleat 2, LidCross 2, PanelSide 2, PanelEnd 2, PanelLid 1), 0 members failed, and a CSV bounding box
   of **60 × 35 × 40.9375** in (CSV axes) or **35 × 40.9375 × 60** in (reference axes).
4. Compare with `reference\crate example.STEP` (44 bodies, box 35 × 40.937 × 60 in its native axes) and with
   `reference\weldment_bom.csv`: in reference axes the skids are at Z 0–5.5, 27.25–32.75 and 54.5–60, the stringers at
   X 1.9375, 14.75 and 27.5625 (left edges), side sheathing from Y 3.0, end sheathing from Y 4.5, the lid sheet on
   top of the walls with its cleats above it. The weldment cut list should read 6 × 2x6 35, 3 × 2x6 60,
   10 × 2x6 31.125, 6 × 2x4 60, 4 × 2x4 29, 4 × 2x4 31.125, 4 × 2x4 27.5, 2 × 2x4 28 and the OSB sheets
   2 × 36 × 60, 2 × 31.125 × 34.5, 1 × 60 × 35 (the reference BOM's 31.1225 deck length is a modelling artifact).
5. If a box comes out rotated or offset, the `MathTransform` row convention in `AddMemberBox` is the first thing to
   check (rotation rows are the images of X, Y, Z).

## 5. What was done without SolidWorks

Everything in section 2 is in `ExportCrateWeldment.bas`. It compiles as VBA with the SolidWorks calls stubbed, and
the CSV it reads is checked by `tests\run_crate_tests.py` (44 bodies at the reference positions for crate (a)). It has
not been run in SolidWorks.
