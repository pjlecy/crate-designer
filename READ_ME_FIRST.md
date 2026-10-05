# READ ME FIRST — SolidWorks 2024 on the work PC

Rev AG is the workbook to open: `Lumber_Efficiency_Designer_Calculator_RevAG.xlsm`.
Generate is the Rev U house-style generator with the revision name set to Rev AG.
The export fix is the macro source `sw_macros\ExportCrateWeldment.bas`. Excel does not
contain that macro. SolidWorks does, after you import the `.bas` on **this** PC.

Git history on GitHub stops at Rev U (plus an unmerged Rev V findings branch). There is
no Rev AF commit in the repo. The 2026-10-05 work-PC log (`MemberBody Fail: Err 0`,
`Built 0 of 38`, `boxFail=38`, saved part about 26 KB, `features=13`) matches the solid-box
path in this macro: every lumber and panel member died in the same call.

## Why every member failed with Err 0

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

## What you do on the work PC

1. Copy this folder (or pull the Rev AG branch). Unblock the workbook if Windows marks it
   as downloaded. Macros need a Trusted Location, same as Rev U.
2. In **SolidWorks 2024**: Tools → Macro → New, save
   `sw_macros\ExportCrateWeldment.swp` **on this PC**. Delete the empty module, import
   `sw_macros\ExportCrateWeldment.bas`, Debug → Compile, save.
   Do not reuse an `.swp` that was saved on the SolidWorks 2026 machine.
3. Open `Lumber_Efficiency_Designer_Calculator_RevAG.xlsm`. The title should say Rev AG.
4. Generate the 25×25×25 house crate (the one that exported 38 members). Export to SolidWorks.
5. The finish dialog should **not** say `Built 0 of 38`. `boxFail` should drop. The part
   should show solids, and `Exports\Crate_Weldment_*.SLDPRT` should be well above the
   empty-part size (~26 KB). `features=` in the log should be above the empty template
   (that run was 13).
6. Open the log if anything is still wrong: macro procedure `OpenCrateLog`, or
   `Exports\crate_designer_log.txt`. A good failure line names the API, for example
   `CreateBodyFromBox3-raw Err=0` or `FeatureExtrusion3 Err=438`, and the member id
   (`PAN-038`, profile, group). Send that file with the part.

`extrudeOk=38` (or whatever the body count is) means the boss-extrude fallback built the
crate because the modeler still returned Nothing. That is a successful solid-box export.
`CreateFeatureFromBody3 ... via CreateBodyFromBox3-packed` means the SolidWorks 2024
array fix was the one that worked, and notch cuts can still run.

## What was checked without SolidWorks

The cloud agent has no SolidWorks 2024 or 2026. Checked here:

- The macro source keeps a `Double` box array, tries raw then packed then the older
  `CreateBodyFromBox` methods, and logs API name plus `Err` before it is cleared.
- Axis-aligned corner math for a panel and a lumber stick (including a reversed
  centreline) matches the extrude box. A diagonal is refused by that fallback.
- `Lumber_Efficiency_Designer_Calculator_RevAG.xlsm` is a zip copy of Rev U with
  `vbaProject.bin` unchanged and `AppRev` set to Rev AG. It was not opened in Excel
  and was not written with openpyxl.

Still yours to retest: steps 2–6 above, on SolidWorks 2024, then the same workbook and
the same imported macro on SolidWorks 2026 if you want the PandaBird path confirmed again.
Full Excel regression (`tests\run_tests.bat`) still targets the Rev U workbook and needs
Windows Excel; it was not run here.
