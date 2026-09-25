# Cursor fix pack 2: Crate Designer geometry (2026-09-25)

Run this ONLY after pack 1 (`CURSOR_FIX_PACK_RevS.md`) is done. Paste everything below the line into Cursor with this folder open.

---

Continue working in `Lumber_Efficiency_Designer_Calculator_RevS.xlsm`. Before you start, back it up to `..._RevS_pre-geometry.xlsm`. The same hard rules as pack 1 apply: never touch RevR, no openpyxl saves, save only when every edit succeeds, and restore the macro security settings afterward.

These rules came from Mech. Where a rule depends on the shop's standard, add an INPUT cell and don't hard-code a guessed number.

## #2 What L/W/H means and where the frame goes (`SWExport.WriteSWExportPlacement` about lines 210-232, `UIHelpers.GenerateCrateFromSize` about lines 426-431)
- The entered L/W/H is the PRODUCT envelope.
- Clear inside L/W = product + 2 x gap. Clear H = product + top gap, plus a bottom gap only when a cushioning input is on.
- The frame's inside faces sit ON the clear boundary. The frame never cuts into the clear space, so remove the L-3/W-3 inset.
- Outside L/W = clear + 2 x (member depth + sheathing thickness). Sheathing goes on the outside of the frame.
- Outside H = skid height + floor deck + clear H + top header depth + top sheathing.
- Show outside L/W/H as derived outputs on Designer (for freight), and use the real member sizes from the profile tables.
- Acceptance test: a 48x40x36 product with gap 0 must give a 48x40 clear opening between frame faces, both in the sheet and in `Exports\sw_placement.csv`.

## #3 Top construction (`SWExport` about lines 193-204)
- Headers span the SHORT dimension and are spaced along the long dimension.
- Deck boards run PERPENDICULAR to the headers, so every board crosses every header.
- Put a header at each end, then add intermediates until the on-center spacing is at or below a new INPUT cell, "Max top header spacing (in)". Leave it blank for Peter to fill, and have the sheet show a clear warning while it's blank.
- Validation: warn if any deck board bears on fewer than 2 headers. For plywood or OSB tops, warn if a sheet edge doesn't land on a header.
- Acceptance test: in crate mode, no TOP deck member in SW Export sits over empty space.

## #10 Orientation (Generate)
- Keep the user's L/W/H as entered by default. H is up.
- Add an "Allow lay-down / any orientation" checkbox or cell, default OFF. Reorient only when it's on.
- When it does reorient, show a visible warning such as "24x24x60 reoriented to 60x24x24, part lies on side". Never reorder silently.
- Acceptance test: 24x24x60 with the option off stays 24x24x60 and shows no reorder.

## Report back
Which items are done, the acceptance-test results, the new input cells (sheet and address), anything left undone, and confirmation that RevR is unchanged.
