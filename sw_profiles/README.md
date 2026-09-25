# SolidWorks weldment profiles (Rev R)

Rectangular **actual-size** lumber profiles for Structural Member.

| Key | Size (in) | File |
|---|---|---|
| 1x4 | 3.5 × 0.75 | `1x4.sldlfp` |
| 2x3 | 2.5 × 1.5 | `2x3.sldlfp` |
| 2x4 | 3.5 × 1.5 | `2x4.sldlfp` |
| 2x6 | 5.5 × 1.5 | `2x6.sldlfp` |
| 4x4 | 3.5 × 3.5 | `4x4.sldlfp` |
| 4x6 | 5.5 × 3.5 | `4x6.sldlfp` |

## Create once in SolidWorks (optional)

Export still builds a solid part **without** these files (box fallback).

1. Open SolidWorks.
2. Tools → Macro → Run → [`../sw_macros/ExportCrateWeldment.swp`](../sw_macros/ExportCrateWeldment.swp)
3. Run **`CreateLumberProfiles`**.
4. Confirm `.sldlfp` / `.sldprt` files appear here.
5. If Structural Member rejects a file: open the `.sldprt` → File → Save As → **Library Feature Part (*.sldlfp)**.

## Notes

- Profiles are actual dressed sizes (not nominal).
- Project root must be discoverable via `Exports/crate_root.txt` or `sw_macros/crate_root.txt` (written by Excel Generate/Export).
