# Rev R — SolidWorks weldment / solid export

> **Rev S note:** the flow below is unchanged, but Rev S changed the geometry (product-envelope inputs, frame on the
> clear boundary, floor/lid headers to a max spacing, lay-down option) and added CSV columns M–O.
> The "Realism upgrade" bullets describe Rev R only; see [`SW_EXPORT_GEOMETRY.md`](SW_EXPORT_GEOMETRY.md) for Rev S.
> The macro source is now `sw_macros/ExportCrateWeldment.bas` (the old `.swp` was a text file, not a real
> SolidWorks macro). Build the real `.swp` with [`../sw_macros/SW_REBUILD_STEPS.md`](../sw_macros/SW_REBUILD_STEPS.md).

## Flow

1. Open `Lumber_Efficiency_Designer_Calculator_RevR.xlsm`
2. Set OD / options → **Generate**
3. Open the **Layout** tab for Top / Front / Side orthographic preview (lumber + panel skins when sheathed)
4. Click **Export to SolidWorks**
5. Excel writes:
   - `Exports/sw_placement.csv`
   - `Exports/crate_root.txt` and `sw_macros/crate_root.txt` (project root pointer)
6. SolidWorks runs `sw_macros/ExportCrateWeldment.swp` via `main` (or you run it manually)

## Layout tab

- Auto-refreshes on **Generate** from the same `SW Export` placement rows used for SolidWorks
- Three views: Top (X–Y), Front (X–Z), Side (Y–Z); members colored by group
- **Style** (cell B6) follows Wall/Lid picks: ply/OSB walls ⇒ sheathed (no lumber diagonals); `(none)` walls ⇒ open with diagonals
- Panel faces (wall / lid / floor) draw as fill rectangles when present
- Cleared when Generate is invalid / `ClearSWExport` runs

## Realism upgrade (same Rev R)

- Bottom **headers on skids** (no Z-clash with stringers)
- **Side/end diagonals** for open crates only (sheathing provides racking when walls are ply/OSB)
- Rails/stiles **seat to corner posts** (cut L−3 / W−3)
- **Style inference** from Wall (N4) / Lid (N5) / Floor (K7) engineer picks

## What the SolidWorks macro builds

1. **Preferred:** Structural Members when `.sldlfp` (or `.sldprt`) profiles exist under `sw_profiles/`
2. **Fallback:** axis-aligned solid boxes for every lumber member so the part is never empty sketches-only

## One-time SolidWorks setup (optional, for weldment cut list)

1. Tools → Macro → Run → `sw_macros/ExportCrateWeldment.swp`
2. Run procedure **`CreateLumberProfiles`**
3. Confirm files under `sw_profiles/`
4. If Structural Member still fails, open each `.sldprt` → File → Save As → **Library Feature Part (*.sldlfp)**

## Portability

- No hardcoded user path. Root is resolved from `crate_root.txt`, the macro folder parent, or env `CRATE_DESIGNER_ROOT`.
- Keep the workbook beside `Exports/`, `sw_macros/`, and `sw_profiles/`.

## Docs

- Geometry / member rules: [`docs/SW_EXPORT_GEOMETRY.md`](docs/SW_EXPORT_GEOMETRY.md)
- Profile map: [`sw_profiles/profile_map.csv`](sw_profiles/profile_map.csv)
