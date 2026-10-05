# READ ME FIRST — SolidWorks 2024 on the work PC

Rev AH is the workbook to open: `Lumber_Efficiency_Designer_Calculator_RevAH.xlsm`.
Generate is the Rev U house-style generator. The revision name is Rev AH.
The export macro is `sw_macros\ExportCrateWeldment.bas`. Excel does not contain that
macro. SolidWorks does, after you import the `.bas` on **this** PC.

Rev AH keeps the Rev AG solid-box fix and, after the part file is saved, also writes a
drawing next to it when a template is set.

## Drawing template (do this once)

1. Copy your company drawing template into `drawing_templates\`.
   - `.drwdot` is a drawing template. Prefer this.
   - `.slddrt` is a sheet format (title block). The macro opens SolidWorks' default
     drawing template (the path in your SolidWorks settings) and applies that format.
     Nothing in this project points at `C:\Program Files\SOLIDWORKS...`.
2. One file in that folder is enough. Leave **Drawing template** at `(use folder)`.
3. To pick a file when the folder has several:
   - Type the file name (or a path) into **Drawing template** on Designer Calculator,
     under CONSTRUCTION OPTIONS (cell AF84), **and save the workbook**, or
   - Choose `(browse)`, save, and export. A file dialog opens. The choice is written to
     `drawing_templates\drawing_template.txt`. Set the cell back to `(use folder)` and
     save so the next export reuses it.
4. **Create drawing** (AF85) stays `Yes`. `No` skips the drawing only.
5. A path that points at another PC is used if that file is still there. Otherwise the
   macro looks for the same file name in `drawing_templates\`.

If no template is set, export still saves the part and says the drawing was skipped.

## What you do on the work PC

1. Copy this folder (or pull the Rev AH branch). Unblock the workbook if Windows marks it
   as downloaded. Macros need a Trusted Location, same as Rev U.
2. In **SolidWorks 2024**: Tools → Macro → New, save
   `sw_macros\ExportCrateWeldment.swp` **on this PC**. Delete the empty module, import
   `sw_macros\ExportCrateWeldment.bas`, Debug → Compile, save.
   Do not reuse an `.swp` that was saved on the SolidWorks 2026 machine. Rev AH changed
   the `.bas`, so an older `.swp` will not create the drawing.
3. Open `Lumber_Efficiency_Designer_Calculator_RevAH.xlsm`. The title should say Rev AH.
   Drawing template should show `(use folder)` and Create drawing should show `Yes`.
4. Put the template in `drawing_templates\` (step above). Save the workbook if you typed
   a path in the cell.
5. Generate the 25×25×25 house crate (the one that exported 38 members). Export to SolidWorks.
6. The finish dialog should **not** say `Built 0 of 38`. `boxFail` should drop. The part
   should show solids, and `Exports\Crate_Weldment_*.SLDPRT` should be well above the
   empty-part size (~26 KB). With a template set, the same name with `.SLDDRW` should
   sit beside it, with a front view and an isometric view that fit the sheet.
7. Open the log if anything is still wrong: macro procedure `OpenCrateLog`, or
   `Exports\crate_designer_log.txt`. A drawing line names the template, `NewDocument
   success=True/False`, and each view (`View *Front ... ok=True/False`,
   `View *Isometric ...`). A good solid-box failure line still names the API, for example
   `CreateBodyFromBox3-raw Err=0` or `FeatureExtrusion3 Err=438`, and the member id.
   Send that file with the part.

`extrudeOk=38` (or whatever the body count is) means the boss-extrude fallback built the
crate because the modeler still returned Nothing. That is a successful solid-box export.
`CreateFeatureFromBody3 ... via CreateBodyFromBox3-packed` means the SolidWorks 2024
array fix was the one that worked, and notch cuts can still run.

`Drawing skipped: No drawing template is set` means the part is fine and the template
step was not done. It is not a failed export.

## Why every member failed with Err 0 (Rev AG, still in this macro)

`MemberBody` builds a temporary solid with `IModeler.CreateBodyFromBox3`, then
`MathUtility.CreateTransform`, then `CreateFeatureFromBody3`. The modeler is late-bound
(`Object`), which is what lets the `.bas` compile without a hard-coded SolidWorks version.

On SolidWorks 2024 that late-bound call returns **Nothing** and does not raise. VBA `Err`
stays **0**. SolidWorks 2026 accepts the same ByRef `Double()` array, which is why a
PandaBird run of this path can succeed. An array of `Object` / `Variant` elements does the
same Nothing-with-Err-0 thing on every version, so the nine box numbers stay a `Double` array.
A packed `Variant` copy of those doubles is the second attempt, then `CreateBodyFromBox2`
and `CreateBodyFromBox`.

`On Error GoTo 0` inside the attempt clears `Err` before the outer `MemberBody` failure
label runs. Logging `Err` only at that label always printed 0, including when an inner
call had a real error number. Rev AG writes the API name and `Err.Number` on that call,
before the clear, and appends `ISldWorks.GetErrorMessages` when the method exists.
There is no `GetLastErrorString` on `ISldWorks`.

If every modeler call returns Nothing, axis-aligned members (the house crate: skids,
stringers, deck, frames, OSB) are created with `FeatureExtrusion3` (merge off, start
offset from the first reference plane). The part then has solids instead of an empty
template. Angled diagonals still need the modeler body. 4-way notch booleans run only on
the modeler body; the extrude fallback logs that those cuts were skipped.

## What was checked without SolidWorks

The cloud agent has no SolidWorks 2024 or 2026. Checked here:

- The macro source keeps a `Double` box array, tries raw then packed then the older
  `CreateBodyFromBox` methods, and logs API name plus `Err` before it is cleared.
- Axis-aligned corner math for a panel and a lumber stick (including a reversed
  centreline) matches the extrude box. A diagonal is refused by that fallback.
- The drawing step runs only after the part file exists. No template, `Create drawing = No`,
  a missing file, or a failed `NewDocument` is a skip message. The part save is already done.
- Template choice (cell, `drawing_template.txt`, a single file in `drawing_templates\`,
  browse, a path from another PC) matches `tests\drawing_template.py`.
- View boxes and the scale cap match `tests\drawing_layout.py` (`DRAW_MARGIN_FRAC` and
  the other `DRAW_` constants in the macro).
- `Lumber_Efficiency_Designer_Calculator_RevAH.xlsm` is a zip copy of Rev AG with
  `vbaProject.bin` unchanged, `AppRev` set to Rev AH, and the Drawing template cells
  added. It was not opened in Excel and was not written with openpyxl.
- `python tests\test_sw2024_box_path.py` and `python tests\test_rev_ah_drawing.py` pass.

Still yours to retest on SolidWorks 2024: import the new `.bas`, export the 38-member
crate, and confirm solids plus a `.SLDDRW` when the template is set. The same workbook
and the same imported macro on SolidWorks 2026 is the PandaBird check.
Full Excel regression (`tests\run_tests.bat`) still targets the Rev U workbook and needs
Windows Excel; it was not run here.
