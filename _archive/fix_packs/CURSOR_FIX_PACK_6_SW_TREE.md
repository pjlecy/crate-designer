# Cursor fix pack 6: SolidWorks export tree (names, folders, weldment cut list)

Scope: **`sw_macros\ExportCrateWeldment.bas` only** (plus the docs listed at the end). This is a macro-only
change. Do not touch any `.xlsm`. `sw_placement.csv` already has everything needed (Group, MemberID,
coordinates, Length, Description, FaceIn/ThickIn/ThickAxis). Nothing SolidWorks-related is run by you; the
verification in SolidWorks is done separately after your commit.

Peter looked at the part the macro makes (FeatureManager: `Solid Bodies(40)`, `Imported1..Imported40`) and
approved three improvements. Material/colour is out of scope.

## Confirmed SolidWorks 2026 API behaviour (tested live, use exactly these calls)

- `Part.FeatureManager.InsertWeldmentFeature()` on the new empty part, **before any body is created**, returns
  the `Weldment` feature; every body feature created after it is a weldment body.
- `Set feat = Part.CreateFeatureFromBody3(body, False, 0)` (existing code) then `feat.Name = "..."` renames the
  feature **and the body takes the same name** (checked with `Part.GetBodies2(0, True)(i).Name`). No separate
  body rename is needed on the solid-box path. Names must be unique (a duplicate rename is silently ignored).
- Folders: `Part.ClearSelection2 True`, then for each member feature `feat.Select2 True, 0`, then
  `Set fold = Part.FeatureManager.InsertFeatureTreeFolder2(2)` (2 = swFeatureTreeFolder_Containing), then
  `fold.Name = "Base"`. The selected features **must be consecutive** in the tree, so create the bodies in
  folder order. (`Extension.SelectByID2 ... "BODYFEATURE"` also works in VBA, but `Select2` is simpler.)
- Cut list: walk `Part.FirstFeature` / `feat.GetNextFeature` to the feature whose `GetTypeName2 = "SolidBodyFolder"`.
  `Set bf = thatFeat.GetSpecificFeature2`, then `bf.SetAutomaticCutList True`, `bf.SetAutomaticUpdate True`,
  `bf.UpdateCutList` (all return True). Then `Part.ForceRebuild3 True`.
- Cut-list items are the sub-features of that folder (`GetFirstSubFeature` / `GetNextSubFeature`) with
  `GetTypeName2 = "CutListFolder"`. For each one: `Set ibf = sub.GetSpecificFeature2`, `ibf.GetBodyCount`,
  `ibf.GetBodies` (Variant array of bodies, use `.Name`). Custom properties:
  `Set cpm = sub.CustomPropertyManager`, then `cpm.Add3 name, 30, value, 2`
  (30 = swCustomInfoText, 2 = swCustomPropertyReplaceValue; returns 0 on success).
- SolidWorks creates `QUANTITY` on every item automatically, linked to the body count
  (`"QUANTITY@@@Cut-List-Item1@Part.SLDPRT"`, which evaluates to the count). **Keep that link; do not overwrite
  it** (`Set2` on it fails). Only `Add3` QUANTITY as plain text with the body count if `cpm.GetNames` does not contain it.
- Cut-list items can be renamed with `sub.Name = "..."`; the names must be unique.

## 1. Real names from the CSV

Give every member a name built from its CSV group, its position within the group and its size. Use CSV axes
(X = length, Y = width, Z = up) **before** `MapPoint`, so the names do not depend on `MATCH_REFERENCE_AXES`.
The index is 1-based within the key shown. Ties sort by CSV order.

| Group | Name | Index / qualifier |
|---|---|---|
| Skid | `Skid 2 (lower) 2x6 x 35` | Pair index by centre X. Within a pair, sorted by Z: 2 plies are `lower` / `upper`; any other count is `ply n` |
| Stringer | `Stringer 3 2x6 x 60` | By centre Y |
| Deck | `Deck 07 2x6 x 31.125` | By centre X, two digits (`Format(n, "00")`) |
| SideRail / SideVert | `Side L rail 1 2x4 x 60`, `Side R vert 2 2x4 x 36` | Side: `L` = the side whose centre Y is below the crate's mid Y, else `R`. Rails indexed by (Z, then X) within the side, verts by X |
| EndRail / EndVert | `End front rail 1 2x4 x 29`, `End back vert 2 2x4 x 27.5` | End: `front` = centre X below mid X, else `back`. Rails by (Z, then Y), verts by Y |
| LidCleat | `Lid cleat 2 2x4 x 28` | By centre Y |
| LidCross | `Lid cross 1 2x4 x 27.5` | By (X, then Y) |
| PanelSide | `Side wall L OSB 36x60` | Side as above. If a side has more than one sheet (seams), add ` (k of n)` by X |
| PanelEnd | `End wall front OSB 31.125x34.5` | End as above, ` (k of n)` by Y if split |
| PanelLid | `Lid OSB 35x60` | ` (k of n)` by X if split |
| anything else | `<Group> <n> <profile> x <len>` | By CSV order within the group |

- The profile text is the CSV ProfileKey as written (`2x6`, `2x4`). A panel prints as `OSB` (or the key
  upper-cased without the thickness if it is not OSB).
- Lumber length is CSV column K (`Length`). Panel size is the two sheet extents other than the thickness axis,
  **smaller first**, joined with `x` and no spaces (`36x60`).
- Numbers use a new `NumTxt(v)`: round to 4 decimals and strip trailing zeros and a trailing point
  (`35`, `31.125`, `20.6875`). Do not use `FmtIn` (it prints `35.0`).
- Uniqueness guard: if a name is already used, add ` #2`, ` #3`, ... (should never happen; count it in the finish message).
- Compute the mid X / mid Y from the CSV bounding box the macro already builds (`bbLo` / `bbHi`), so the pass that
  assigns names runs after all rows are read.

## 2. Folders

Four folders in this order: **Base** (Skid, Stringer, Deck), **Side walls** (SideRail, SideVert, PanelSide),
**End walls** (EndRail, EndVert, PanelEnd), **Lid** (LidCleat, LidCross, PanelLid). Match case-insensitively
by group prefix (`skid`, `stringer`, `deck` / `side`, `panelside` / `end`, `panelend` / `lid`, `panellid`).
Anything else goes in a fifth folder **Other**, created only when it has members.

- Build the solid-box members in folder order (stable, CSV order inside a folder) so each folder's features are
  consecutive, then create each folder with `Select2` + `InsertFeatureTreeFolder2(2)` and rename it. Skip empty folders.
- The Structural Member path (a profile file exists in `sw_profiles\`) keeps its per-profile grouping. Name each
  Structural Member feature `<profile> members <run>-run` and put all of them in one folder
  `Structural members`. It is untested (no profile files exist on the test PC), so say so in the source comment.

## 3. Weldment and cut list

1. Right after `swApp.NewPart`: `Part.FeatureManager.InsertWeldmentFeature` (if it returns Nothing, carry on and
   report `Weldment: FAILED` in the message).
2. Build the bodies (names as in section 1) and the folders (section 2), then `ForceRebuild3`.
3. Cut list: `SetAutomaticCutList True`, `SetAutomaticUpdate True`, `UpdateCutList`, `ForceRebuild3 True`.
4. For every `CutListFolder` item: look up its bodies by name in a name -> member dictionary, and check that they
   all share one cut key: `<profile>|<length>` for lumber or `panel|<size>` for panels (NumTxt values).
   - Rename the item `2x6 x 35` / `2x4 x 27.5` / `OSB 36x60` (unique; on a clash add ` #2`).
   - `Add3` **Description** = `<profile> x <len>` or `OSB <size> x <thickness>`, then ` - ` and the item's
     distinct CSV Description values joined with `; ` (e.g. `2x6 x 35 - Skid ply 2x6`).
   - `Add3` **LENGTH** = the NumTxt length for lumber. For panels, `Add3` **PANEL SIZE** = the size (`36x60`)
     and **LENGTH** = the larger extent.
   - Keep the automatic **QUANTITY** (add it only if missing, as above).
   - If an item mixes cut keys, set Description to start with `MIXED:` and count it as a mismatch.
5. Expected grouping from the CSV: the number of distinct cut keys and the members per key. Compare them with the
   SolidWorks items (count and per-key quantity). This is the same grouping as the Excel Cut List (profile +
   length, panels by size).
6. `ForceRebuild3 True`, then save as now.

## 4. Finish message

Add to the existing message:
- `Weldment: OK / FAILED`
- `Folders: Base n, Side walls n, End walls n, Lid n[, Other n]`
- `Cut list items: N (CSV cut groups: M) - OK` or `- MISMATCH`, then one line per item: `2x6 x 35: 6`
- `Duplicate names fixed: n` (only if > 0)

The reference crate line should also say: 11 cut-list items (2x6 x 35: 6, 2x6 x 60: 3, 2x6 x 31.125: 10,
2x4 x 60: 6, 2x4 x 29: 4, 2x4 x 31.125: 4, 2x4 x 27.5: 4, 2x4 x 28: 2, OSB 36x60: 2, OSB 31.125x34.5: 2, OSB 35x60: 1).

## 5. Keep unchanged

- Box geometry (`AddMemberBox`, `OriginBox`, the transform), bounding-box maths, `MATCH_REFERENCE_AXES`,
  `DesignerRoot`, the CSV columns, `CreateLumberProfiles`, the save path. `AddMemberBox` may return the feature
  (e.g. change it to a Function returning Object, or add a `ByRef feat` argument) so it can be renamed.
- Everything stays late-bound `Object` with no new references, so `SW_REBUILD_STEPS.md` section 1 is unchanged.
- The header comment should say Rev T.1 (pack 6), untested in SolidWorks until verified.

## 6. Checks and docs

- `python tests\build\sw_macro_syntax_check.py` must pass (the macro compiles as VBA in a scratch Excel
  workbook). If its SolidWorks stubs need new members for the new calls, extend the stubs, not the macro.
- `tests\run_tests.bat` on RevT: no new FAILs. It opens RevT read-only in Excel, so RevT's SHA-256 must stay
  `1B1D597D7966DE01FB24B6F2C78828C7075573F207768A36F5E83444D856467B`.
- `sw_macros\SW_REBUILD_STEPS.md`: add a T.1 row to section 2 (names, folders, weldment cut list), and extend the
  section 4 reference check with the folders and the 11 cut-list items above.
- Commit in 1–3 logical commits (macro, docs, tests/stubs if touched). No remote, no push.

## Rules

Never modify, move or delete RevT, RevS or RevR, and never save an `.xlsm` with openpyxl (this pack needs no
workbook change at all). Move files, never delete. Don't change Excel macro security or registry values. Work
autonomously and list your decisions in the final report, with the commit hashes and the syntax-check result.
