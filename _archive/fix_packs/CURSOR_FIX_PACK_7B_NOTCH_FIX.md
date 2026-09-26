# Cursor fix pack 7b: fix the T.3 notch cuts in ExportCrateWeldment.bas (verified in SolidWorks)

Scope: **`sw_macros\ExportCrateWeldment.bas` and a line in `sw_macros\SW_REBUILD_STEPS.md` only.** No workbook
changes and no SolidWorks runs (that has already been done). One commit.

## What SolidWorks showed (Python port of T.3, RevU case 48x40x36, 4x4 skids, 4-way: 3 skids, 6 notch rows)
The T.3 `ApplyNotchCuts` (a Combine feature per notch after all bodies) does not work:
- `InsertCombineFeature` takes `(OperationType, MainBody As Body2, ToolBodies As array)`. T.3 passes two arrays in the
  wrong order, and `SW_COMBINE_SUBTRACT = 1` is not the swBodyOperationType value (SWBODYCUT = 15902). With
  `On Error Resume Next` this fails silently, which would leave the notch boxes as extra bodies.
- Even with a correct call, the first Combine renames the skid body (e.g. to `Combine1`). The second notch on the same
  skid can then no longer find its target by name. The combined skid also drops out of the named cut-list item (no
  Description/LENGTH), and the tool features sit outside the folders. Result: 50 bodies, 14 cut-list items, a mismatch.

What works (verified: 47 bodies, 13 items matching the Excel cut list, 6/6 notches, zero interference): **subtract
the notches from the temporary skid body BEFORE the feature is created**, so the member keeps one feature, its name,
its folder and its cut-list item.

## Change
1. Split `AddMemberBox`: move everything up to and including `body.ApplyTransform xForm` into
   `Function MemberBody(isPanel, x1..z2, faceIn, thickIn, thickAxis) As Object` (returns the transformed temporary
   body, or Nothing). `AddMemberBox` gains an optional last parameter for this member's notch rows (for example
   `Optional ByVal notchFor As String = ""`, the member's MemberID):
   - `Set body = MemberBody(...)`.
   - For every `gMem(k).isNotch` with `gMem(k).notchTarget = notchFor` (only when `notchFor <> ""`): `MappedEnds k, q`,
     `Set tool = MemberBody(False, q(0..5), gMem(k).faceW, gMem(k).thickH, MapAxis(gMem(k).thickAx))`, then
     `res = body.Operations2(15902, tool, errCode)` (`Const SW_BODY_CUT As Long = 15902`, `Dim errCode As Long`).
     If `res` is an array with exactly one body, `Set body = res(0)` and add 1 to `gNotchCuts`. Otherwise leave the body
     uncut and add 1 to a new `gNotchFail` counter.
   - Then `CreateFeatureFromBody3` exactly as now.
2. In the folder-order build loop, pass `gMem(i).id` as `notchFor` for lumber members (not panels).
3. Delete `ApplyNotchCuts`, its call, and `SW_COMBINE_SUBTRACT`. Reset `gNotchCuts` / `gNotchFail` at the start of the
   run. The finish message shows "4-way notch cuts applied: n" and, when above 0, "Notch cuts FAILED: n".
4. A notch row whose target MemberID isn't found must add to `gNotchFail`. Count those after the build (notch rows
   whose target never matched a built member).
5. Header comment: T.3 now reads "notch boxes are subtracted from the target skid's temporary body before its
   feature is created (verified in SolidWorks via the Python port, 2026-09-25)". Keep "the .bas itself is untested
   in SolidWorks".
6. `SW_REBUILD_STEPS.md`: in the T.3 row, say how notches are applied now.

## Checks
- `python tests\build\sw_macro_syntax_check.py` must print COMPILE OK.
- `tests\run_tests.bat` (RevU): 66/66 still pass. The RevT, RevS, RevR and RevU SHA-256 are unchanged (RevU
  `CAC9A4F7265B022F00D752FCB7D4D0155D33AFB85FBFC2C4BC8D8240C08B2B5F`).
- One commit (macro + docs + this file). No push.

## Rules
Never modify, move or delete RevT/RevS/RevR (and don't re-save RevU: this pack doesn't touch it). No openpyxl saves.
Don't run or touch SolidWorks or its processes. **Never kill Excel processes you did not start yourself** (use the
PID of the instance you created). Don't change macro-security registry values. Leave `tests\run_tests.bat`'s
pre-existing uncommitted change and the untracked `reference\` files alone. Report the commit hash, the checks,
and the diff summary.
