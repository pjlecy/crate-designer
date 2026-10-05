# Rebuilding the SolidWorks macro (Rev AH)

`ExportCrateWeldment.bas` in this folder is the macro **source**. A real `.swp` has to be made once, inside
SolidWorks, on the PC that will run it. Import the `.bas` there. Do not copy an `.swp` that was saved under a
different SolidWorks year: the macro project keeps that year's type library, and a missing reference stops the
macro before any body is built.

Rev AH keeps the Rev AG SolidWorks 2024 solid-box fix and adds a drawing after the part is saved
(see `READ_ME_FIRST.md`). The cloud agent that wrote it has no SolidWorks installed, so the reference
check in section 4, and the new drawing, are still Peter's to run on the work PC. The source is
late-bound VBA (`python tests\build\sw_macro_syntax_check.py` compiles it in a scratch Excel workbook, with
SolidWorks calls stubbed; nothing SolidWorks-related runs). That syntax check needs Windows Excel and was not
run here. `python tests\test_rev_ah_drawing.py` checks the template rules, the view-box math, and the
Rev AH workbook without SolidWorks.

## 1. Build the .swp (once, about 5 minutes)

1. In Excel, open `Lumber_Efficiency_Designer_Calculator_RevAH.xlsm` and press **Generate**
   (this writes `Exports\sw_placement.csv`). On the work PC, build the `.swp` in SolidWorks 2024, not from a
   SolidWorks 2026 machine.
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
| AH | Drawing | After `SaveAs4` of the part, if `Create drawing` is not `No` and a template resolves, `NewDocument` opens the `.drwdot` (or the SolidWorks default drawing template plus a `.slddrt` sheet format). A front view (`*Front`, then `*Top`, then `*Right`) and `*Isometric` are placed with `CreateDrawViewFromModelView3` (then 2, then the older call) and `ScaleDecimal` is set so each view fits its half of the sheet (`GetProperties` for the sheet size; 17×11 in only if that call fails). The drawing is `Exports\Crate_Weldment_<same stamp>.SLDDRW`. No template, a missing file, or `NewDocument` failure is logged and written on the finish message; the part stays saved. Template choice: saved workbook names `DrawingTemplate` (AF84) and `DrawingExport` (AF85), then `drawing_templates\drawing_template.txt`, then the only `.drwdot`/`.slddrt` in `drawing_templates\`. `(browse)` uses the Windows file dialog, or a numbered `InputBox` if that dialog fails. The log is `Exports\crate_designer_log.txt` |
| AG | SW 2024 solid boxes | `CreateBodyFromBox3` on a late-bound `IModeler` returns Nothing and leaves `Err` at 0 on SolidWorks 2024 when the nine doubles are passed as a ByRef `Double()`. The same call succeeds on SolidWorks 2026, so a PandaBird run can show bodies while the work PC saves an empty part (`features` stays at the empty-template count, file about 26 KB) and reports `Built 0 of N`, `boxFail=N`. Rev AG tries the raw array (2026 path) first, then a Variant whose elements stay Double, then `CreateBodyFromBox2` / `CreateBodyFromBox`, and logs each API name with `Err.Number` captured before `On Error GoTo 0` plus `GetErrorMessages` when that method exists. If every modeler call returns Nothing, axis-aligned members are boss-extruded (`FeatureExtrusion3`, merge off, start offset along the first reference plane). Angled members still need the modeler. The log is `Exports\crate_designer_log.txt` (`OpenCrateLog` shows the tail). A non-zero `extrudeOk` means the fallback carried the crate |
| T.3 | 4-way notch rows | CSV rows with `Group` = `Notch` are **not** bodies or cut-list items. Column **P** (`SpliceID`) holds the target skid's `MemberID`; when that lumber member is built as a solid box, each matching notch box is subtracted from its temporary body with `Body2.Operations2` (SWBODYCUT) **before** `CreateFeatureFromBody3`, so the member keeps one feature, its name, its folder and its cut-list item. Notch rows use the same X/Y/Z box columns as a solid member; `ProfileKey` is the skid lumber (`4x4`, `6x6`, …). A CSV with no notch rows behaves exactly as before. `ProfileWH` also knows `2x8` and `6x6`. The finish message adds `4-way notch cuts applied: N` and, when any fail, `Notch cuts FAILED: N` |
| T.2 | Cut-list Description | A cut-list item's **Description** is the material only, as on the workplace BOMs: lumber the CSV ProfileKey (`2x6`, `2x4`), panels the material and sheet thickness as a fraction (`OSB 7/16`). The length stays in **LENGTH**; item names, LENGTH, PANEL SIZE, QUANTITY and the grouping check are unchanged. A MIXED item keeps its `MIXED: ...` Description |
| T.1 | Names | Every body is named from its CSV group, position and size in CSV axes (independent of `MATCH_REFERENCE_AXES`): `Skid 2 (lower) 2x6 x 35`, `Stringer 3 2x6 x 60`, `Deck 07 2x6 x 31.125`, `Side L rail 1 2x4 x 60`, `End front vert 2 2x4 x 27.5`, `Lid cleat 1 2x4 x 60`, `Lid cross 1 2x4 x 28`, `Side wall L OSB 36x60`, `End wall front OSB 31.125x34.5`, `Lid OSB 35x60` (split sheets add `(k of n)`); other groups `<Group> <n> <profile> x <len>`. A clash gets ` #2` and is counted in the finish message |
| T.1 | Folders | Feature tree folders **Base** (Skid, Stringer, Deck), **Side walls** (SideRail, SideVert, PanelSide), **End walls** (EndRail, EndVert, PanelEnd), **Lid** (LidCleat, LidCross, PanelLid, LidJoist), and **Other** only when needed (e.g. `Diag`). Bodies are built in folder order so each folder's features are consecutive. Structural Members (untested path) go in one **Structural members** folder |
| T.1 | Weldment cut list | `InsertWeldmentFeature` before the first body, automatic cut list, one item per profile + length (panels: per sheet size) renamed `2x6 x 35` / `OSB 36x60`, with **Description** (since T.2 the material only, `2x6`), **LENGTH** and, for panels, **PANEL SIZE**; SolidWorks' linked **QUANTITY** is kept. Items are checked against the CSV grouping (same as the Excel Cut List) and listed in the finish message, which is shown in pages when it is longer than a message box holds |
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
Column P `SpliceID` is informational for splice pieces (`SPn`) and, since T.3, holds the **target `MemberID`** for
`Notch` rows (the skid body to cut). For lumber, X1..Z2 is the member centreline. For panels (`Group` starting
with `Panel`) X1..Z2 are opposite corners of the sheet and `ThickAxis` is the sheet normal. For `Notch` rows X1..Z2
are opposite corners of the cut box in CSV axes. See `docs\SW_EXPORT_GEOMETRY.md`.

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
   EndVert 4, LidCleat 2, LidCross 2, PanelSide 2, PanelEnd 2, PanelLid 1), 0 members failed (the dialog must not start with `PARTIAL`), and a CSV bounding box
   of **60 × 35 × 40.9375** in (CSV axes) or **35 × 40.9375 × 60** in (reference axes). It also says
   **Weldment: OK**, **Folders: Base 19, Side walls 10, End walls 10, Lid 5** (no Other folder) and
   **Cut list items: 11 (CSV cut groups: 11) - OK** with these items:

   | Cut-list item | Qty | Members |
   |---|---|---|
   | `2x6 x 35` | 6 | Skid 1–3 (lower / upper) |
   | `2x6 x 60` | 3 | Stringer 1–3 |
   | `2x6 x 31.125` | 10 | Deck 01–10 |
   | `2x4 x 60` | 6 | Side L/R rail 1–2, Lid cleat 1–2 |
   | `2x4 x 29` | 4 | Side L/R vert 1–2 |
   | `2x4 x 31.125` | 4 | End front/back rail 1–2 |
   | `2x4 x 27.5` | 4 | End front/back vert 1–2 |
   | `2x4 x 28` | 2 | Lid cross 1–2 |
   | `OSB 36x60` | 2 | Side wall L / R (PANEL SIZE 36x60, LENGTH 60) |
   | `OSB 31.125x34.5` | 2 | End wall front / back (PANEL SIZE 31.125x34.5, LENGTH 34.5) |
   | `OSB 35x60` | 1 | Lid (PANEL SIZE 35x60, LENGTH 60) |

   In the FeatureManager tree: `Weldment`, then the four folders holding the named body features; the cut list
   folder holds the 11 items above, each listing its member bodies by name. Open an item's **Properties…**:
   Description is the material only: `2x6` for the 2x6 items, `2x4` for the 2x4 items and `OSB 7/16` for the three
   OSB items (the length is in LENGTH), and QUANTITY evaluates to the body count.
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
the CSV it reads is checked by `tests\run_crate_tests.py` (44 bodies at the reference positions for crate (a)). The
T.1 member names, folders and cut keys were checked by running the macro's own naming code in Excel on the
reference CSV (they match the table in section 4). It has not been run in SolidWorks; the T.1 weldment / folder /
cut-list calls follow the SolidWorks 2026 API behaviour Peter tested live (`CURSOR_FIX_PACK_6_SW_TREE.md`).
Rev AH's template choice and view-box math are checked by `python tests\test_rev_ah_drawing.py`
(no SolidWorks). The drawing API calls themselves still have to be run on the work PC.
