# Rebuilding the SolidWorks macro (Rev S)

`ExportCrateWeldment.bas` in this folder is the macro **source**. The file that used to be
called `ExportCrateWeldment.swp` was plain text, not a real SolidWorks macro, so SolidWorks
could not open it. It has been renamed to `.bas`. A real `.swp` has to be made once, inside
SolidWorks, on a PC that has it. None of the Rev S macro changes below have been run in
SolidWorks yet; the end-to-end test at the bottom is the acceptance check.

## 1. Build the .swp (once, about 5 minutes)

1. In Excel, open `Lumber_Efficiency_Designer_Calculator_RevS.xlsm` and press **Generate**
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

## 2. What changed in the macro source (Rev S)

| Area | Before (Rev R) | Now |
|---|---|---|
| Panels | Built with the default 2x4 profile size (3.5 × 1.5) | Solid box from the CSV `FaceIn` / `ThickIn` / `ThickAxis` columns, so a 3/4 sheet is 0.75 thick and full size (the `PanelThickness` fix from the Rev R review) |
| Diagonals | Forced onto the X, Y or Z axis | Angled solid along the real start → end line, with face and thickness from the CSV |
| Box transform | 4 × 4 matrix layout, which put the translation in SolidWorks' scale/unused slots | SolidWorks `MathTransform` layout: 0–8 rotation, 9–11 translation, 12 scale |
| Box orientation | `CreateBodyFromBox3` width/length assumed | Checked with `GetBodyBox` and retried swapped if needed |
| Profiles | Hard-coded table, no 1x6 | `sw_profiles\profile_map.csv` first, built-in table as fallback (1x6 added) |
| Designer folder | `crate_root.txt` (holds the path of whoever exported last) | Environment variable `CRATE_DESIGNER_ROOT`, then the folder above the macro when it has `Exports\sw_placement.csv`, then `crate_root.txt` |
| Floor height | — | Comes from the CSV: floor headers and the deck sit on top of the skids (Rev S geometry, see `docs\SW_EXPORT_GEOMETRY.md`) |
| Legacy CSV | — | Panel rows without `FaceIn`/`ThickIn` (pre-Rev S CSV) are skipped; re-export from Rev S |

The macro reads columns A–O of `sw_placement.csv`:
`MemberID, Group, ProfileKey, QtyInstance, X1, Y1, Z1, X2, Y2, Z2, Length, Description, FaceIn, ThickIn, ThickAxis`.
For lumber, X1..Z2 is the member centreline. For panels (`Group` starting with `Panel`) X1..Z2
are opposite corners of the sheet and `ThickAxis` is the sheet normal.

## 3. Weldment profiles (optional)

Without profiles the macro still builds every member as a solid box. For real Structural
Members (cut list with lengths inside SolidWorks):

1. **Tools → Macro → Run** → `ExportCrateWeldment.swp`, pick **CreateLumberProfiles**.
   It creates one centre-rectangle profile per row of `sw_profiles\profile_map.csv`.
2. If Structural Member rejects a generated file, open the `.sldprt`, then
   **File → Save As → Library Feature Part (*.sldlfp)** with the file name from
   `profile_map.csv`. See `sw_profiles\README.md`.

## 4. End-to-end test (do this once after building the .swp)

1. Excel: set Length 48, Width 40, Height 36, gap 0, skids 4x4 ×3, top deck 2x6,
   walls Plywood 3/4, lid Plywood 1/2 (the workbook defaults) and press **Generate**.
   Expected on Designer: outside 52.50 × 44.50 × 47.50, clear 48.00 × 40.00 × 36.00.
2. Press **Export to SolidWorks** (or run `ExportCrateWeldment.swp` → `main` by hand).
3. The finish message should report 0 members failed. With no profiles it should say
   35 solid lumber boxes and 5 panels (40 members in the CSV).
4. In the part: **Tools → Evaluate → Measure** or the bounding box should give
   52.5 × 44.5 × 47.5 in overall. Check that:
   - the side walls are 0.75 in thick and the lid 0.5 in thick;
   - the skids sit on the floor (Z = 0) and the floor headers and deck sit on top of them;
   - nothing sticks into the 48 × 40 × 36 clear space.
5. Repeat with walls and lid set to `(none)` (open crate): the diagonals should be angled
   across each wall, not boxes along an axis.
6. If a box comes out rotated or offset, the `MathTransform` row/column convention in
   `AddMemberBox` is the first thing to check (rotation rows are the images of X, Y, Z).

## 5. Safe edits already made without SolidWorks

Everything in section 2 is in `ExportCrateWeldment.bas`. It has only been written and
reviewed, not compiled or run in SolidWorks. Nothing SolidWorks-related was run for Rev S.
