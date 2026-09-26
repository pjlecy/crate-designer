# Cursor fix pack 7: cut-list DESCRIPTION = material only

Scope: **`sw_macros\ExportCrateWeldment.bas` only**, plus one short docs update. This is a macro-only change:
no `.xlsm` is touched and nothing SolidWorks-related is run by you (it is verified in SolidWorks afterwards).

Peter's workplace BOMs list the material only in DESCRIPTION; the length is in the LENGTH column.

## Change

In `FinishCutList`, for a normal (single cut key) cut-list item, the **Description** custom property becomes the
material text only, with no length, no size and no role / CSV Description text:

| Member | Description |
|---|---|
| Lumber | the CSV ProfileKey as written, trimmed: `2x6`, `2x4` |
| Panel | `PanelLabel(prof) & " " & FracTxt(thickH)`: `OSB 7/16` |

- Add a `matTxt As String` field to `CrateMember`, set in `SetCutInfo` (lumber: `.prof`; panels as above).
- Add `FracTxt(v As Double) As String`: inches as a reduced fraction to the nearest 1/64 (`0.4375` -> `7/16`,
  `0.75` -> `3/4`, `1.125` -> `1 1/8`, `1` -> `1`, `0.5` -> `1/2`). Use it only for the panel thickness here.
- Item: `SetProp cpm, "Description", gMem(first).matTxt`. JoinDesc is no longer used for normal items; remove it
  if it has no other callers.
- The MIXED case keeps its current Description (`MIXED: ...`) so a bad grouping stays visible.
- **Unchanged:** body names, folders, cut-list item folder names (`2x6 x 35`, `OSB 36x60`), LENGTH, PANEL SIZE,
  the QUANTITY handling, the grouping check, the geometry and the finish message. `cutDesc` can be removed if unused.
- Header comment: Rev T.2 (pack 7), Description = material only.

## Docs and checks

- `sw_macros\SW_REBUILD_STEPS.md`: add a short T.2 row to section 2 and fix any section 4 text that shows the old
  Description format (e.g. `2x6 x 35 - Skid ply 2x6` becomes `2x6`; OSB items read `OSB 7/16`).
- `python tests\build\sw_macro_syntax_check.py` must print COMPILE OK.
- `tests\run_tests.bat`: no new FAILs, and RevT's SHA-256 stays
  `1B1D597D7966DE01FB24B6F2C78828C7075573F207768A36F5E83444D856467B`.
- One commit (macro + docs + this pack file). No remote, no push.

## Rules

Never modify, move or delete RevT, RevS or RevR, and never save an `.xlsm` with openpyxl. Move files, never delete.
Don't change Excel macro security or registry values. Leave the pre-existing uncommitted change in
`tests\run_tests.bat` out of the commit. Work autonomously and report the commit hash, the syntax-check and test
results, and the files you edited.
