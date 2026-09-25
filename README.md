# Crate Designer Calculator (Rev S)

An Excel workbook that designs a shipping crate or pallet around a product and produces
everything the shop needs to build it:

- a lumber and panel bill of materials sized from the product envelope;
- a **Cut List** (which cuts go on which stick of stock, and how each sheet is nested);
- a **Purchase Summary** (boards and sheets to buy, with cost);
- a **Layout** preview (top, front and side views);
- `Exports\sw_placement.csv`, which a SolidWorks macro turns into a 3D part.

Main file: `Lumber_Efficiency_Designer_Calculator_RevS.xlsm`.
`Lumber_Efficiency_Designer_Calculator_RevR.xlsm` is the previous release, kept unchanged
for reference. Older revisions and scripts are in `_archive\`.

## Requirements

- **Excel for Windows, Microsoft 365 or Excel 2024.** The workbook uses dynamic arrays and
  `LET` / `LAMBDA` / `MAP` / `REDUCE`, which Excel 2019 and 2021 do not fully have.
  Excel for Mac and Excel on the web cannot run the macros.
- Macros enabled. The easiest way is a **Trusted Location**:
  1. Excel → **File → Options → Trust Center → Trust Center Settings… → Trusted Locations**.
  2. **Add new location…**, pick this folder, tick *Subfolders of this location are also trusted*.
  3. Reopen the workbook. No yellow macro bar should appear.
  (If the file came from email or the internet, also right-click it → Properties → **Unblock**.)
- SolidWorks is optional and only needed for the 3D part (see `sw_macros\SW_REBUILD_STEPS.md`).

## One-page walkthrough

1. **Open** `Lumber_Efficiency_Designer_Calculator_RevS.xlsm` and go to **Designer Calculator**.
   Cream-filled cells are inputs; everything else is calculated.
2. **Job header** (top right, columns AD–AH): job #, customer, product description, date,
   designed by, product weight. These print on every page of the traveler.
3. **Product and crate inputs** (columns J–N, rows 2–11):
   - Length / Width / Height of the **product** in inches (Height 0 = pallet only) and the air gap per side.
   - Skid (stringer) profile and quantity; top and bottom deck boards (blank qty = automatic).
   - Floor sheet, wall and lid material (`(none)` leaves that panel off; open walls get diagonals).
   - **Max top header spacing** (K10): the shop standard spacing for floor and lid headers.
     It is intentionally blank; while blank the floor gets end headers only and a warning shows.
   - Allow lay-down (M10): lets a tall part be laid on its side. Off by default.
   - Top gap and bottom cushion (K11, M11) if they differ from the side gap.
   Bad values (negative size, gap over 24 in, and so on) are rejected with a message and
   nothing is changed.
4. Press **Generate**. Check the summary dialog and the warnings box (T10): splices for members
   longer than stock, lid/floor sheet joints that miss a header, reorientation, header spacing.
5. Review the results:
   - **Cut List** – stick-by-stick lumber cuts and the sheet nesting (with a diagram on Designer).
   - **Purchase Summary** – what to buy. Prices come from **Stock Lumber** and **Stock Sheets**;
     set the *Prices as of* date there (a warning shows when it is missing or over 90 days old,
     and for stock marked *price TBD*).
   - **Layout** – a preview only; verify the model in SolidWorks.
6. **Print traveler** (button under the job header) sets up Designer, Cut List and Purchase
   Summary to fit one page wide with repeating headers and opens the print preview.
7. **Save job** writes `Jobs\<job #>.json` with the job header and every input; **Load job**
   reads one back (then press Generate).
8. Optional: **Export to SolidWorks** writes `Exports\sw_placement.csv` and runs the SolidWorks
   macro if it has been built.

Instead of Generate you can **Import SW BOM** (a SolidWorks cut list / BOM as .xlsx or .csv).
It asks before replacing the current BOM, reports dropped or skipped lines, and uses the
*SW import units* cell (G3, default `in`) when the file has no unit column. Examples are in
`tests\fixtures\`. **Clear All** empties the BOM, Cut List, Purchase and the layout.

## Folder layout

| Path | What |
|---|---|
| `Lumber_Efficiency_Designer_Calculator_RevS.xlsm` | Current workbook |
| `Lumber_Efficiency_Designer_Calculator_RevR.xlsm` | Previous release (read-only reference) |
| `Exports\` | `sw_placement.csv` and SolidWorks output (rewritten on every Generate) |
| `Jobs\` | Saved jobs (`.json`) |
| `sw_macros\` | SolidWorks macro source and rebuild steps |
| `sw_profiles\` | Weldment profile list (`profile_map.csv`) and profile files |
| `docs\` | Geometry and SolidWorks notes |
| `tests\` | Regression tests (`run_tests.bat`), test cases, fixtures, build scripts |
| `_archive\` | Older revisions, corrupt backups, legacy scripts |
| `CURSOR_*.md` | Fix-pack instructions this revision was built from |

## Tests

`tests\run_tests.bat` (needs Python 3 with `pywin32`) opens a temporary copy of the Rev S
workbook, runs every case in `tests\cases.csv` plus import, clear, job save/load, splice and
print checks, and writes a PASS/FAIL report to `tests\results\<timestamp>.md`. The workbook
itself is never saved by the tests.

## Known limits

- The design is geometric, not structural: no load or stress check. Product weight is recorded
  and printed but does not size anything. Skid and header sizes are the designer's choice.
- Up to 30 lumber lines and 30 panel lines on Designer; an import with more reports what it dropped.
- Members longer than the longest active stock length are split into equal pieces and flagged
  "needs a splice". The splice detail (scab or block, location) is not designed or added to the BOM.
- Sheet nesting is a fast shelf heuristic, not an optimal nest.
- Stock prices are ballpark; new sizes (4x6, Plywood 1/4, 3/8, 5/8, OSB 1/2) are *price TBD*.
  Grade and ISPM-15 columns on Stock Lumber are blank until filled in.
- The Layout sheet is a 2D preview. The SolidWorks macro source was updated for Rev S but has
  **not been run in SolidWorks yet**; follow `sw_macros\SW_REBUILD_STEPS.md` once.
- Windows desktop Excel only (see Requirements).
