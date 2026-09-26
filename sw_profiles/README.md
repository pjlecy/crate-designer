# SolidWorks weldment profiles (Rev S)

Rectangular **actual-size** lumber profiles for Structural Member. The macro reads
`profile_map.csv` in this folder first (key, file name, width, thickness), so a new
size only needs a row there plus its profile file. `CreateLumberProfiles` uses the map keys when the map is non-empty, so every lumber size in the Excel option list (`1x4`, `1x6`, `2x3`, `2x4`, `2x6`, `2x8`, `4x4`, `4x6`, `6x6`) has a row. Built-in fallback sizes match the table.

| Key | Size (in) | File |
|---|---|---|
| 1x4 | 3.5 × 0.75 | `1x4.sldlfp` |
| 1x6 | 5.5 × 0.75 | `1x6.sldlfp` |
| 2x3 | 2.5 × 1.5 | `2x3.sldlfp` |
| 2x4 | 3.5 × 1.5 | `2x4.sldlfp` |
| 2x6 | 5.5 × 1.5 | `2x6.sldlfp` |
| 2x8 | 7.25 × 1.5 | `2x8.sldlfp` |
| 4x4 | 3.5 × 3.5 | `4x4.sldlfp` |
| 4x6 | 5.5 × 3.5 | `4x6.sldlfp` |
| 6x6 | 5.5 × 5.5 | `6x6.sldlfp` |

No `.sldlfp` files are in the repository yet; they have to be made once in SolidWorks.

## Create once in SolidWorks (optional)

Export still builds a solid part **without** these files (box fallback).

1. Build `sw_macros/ExportCrateWeldment.swp` first ([`../sw_macros/SW_REBUILD_STEPS.md`](../sw_macros/SW_REBUILD_STEPS.md)).
2. Tools → Macro → Run → `sw_macros/ExportCrateWeldment.swp`, procedure **`CreateLumberProfiles`**.
   It makes one profile per row of `profile_map.csv`.
3. Confirm `.sldlfp` / `.sldprt` files appear here.
4. If Structural Member rejects a file: open the `.sldprt` → File → Save As → **Library Feature Part (*.sldlfp)**.
   A proper weldment profile is a closed sketch in a Library Feature Part; if SolidWorks still
   refuses it, draw the rectangle by hand (centre rectangle, width × thickness from the table)
   and save it under the file name in `profile_map.csv`.

## Notes

- Profiles are actual dressed sizes (not nominal).
- Panels never use a profile: they are built as solid boxes at the sheet thickness in the CSV.
- The macro finds the designer folder from its own location (`sw_macros\..`); `crate_root.txt`
  is only a fallback and is rewritten by Excel on every export.
