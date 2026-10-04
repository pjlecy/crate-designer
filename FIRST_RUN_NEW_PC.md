# First run on a new PC (Crate Designer Rev AF)

## Copy the folder

1. Copy the **whole** `crate designer` folder to a normal local drive (for example `C:\Projects\crate designer`).
2. Do **not** open the workbook straight from email, Outlook `Content.Outlook`, browser `INetCache`, or an online-only OneDrive path. Excel needs a normal local folder beside the `.xlsm`.
3. If Windows blocked the download, right-click the folder -> **Properties** -> **Unblock** (when shown).

## Excel

- Use **Microsoft 365** or **Excel 2021+** (the workbook uses `LET`; older Excel shows `#NAME?` in some cells).
- Enable macros the usual way for your PC (Trust Center -> enable macros for this workbook / trusted location). This project does not change registry or Trust Center settings for you.
- Open `Lumber_Efficiency_Designer_Calculator_RevAF.xlsm` (or the latest Rev in the folder) from the copied folder.
- VBA lives **inside** the workbook; you do not need a `vba\` folder on the work PC.

## Optional folders next to the workbook

- `sw_macros\ExportCrateWeldment.bas` - manual SolidWorks fallback only (direct export is built into the workbook).
- `sw_profiles\profile_map.csv` - optional weldment profile map.
- `Exports\` is created automatically when you Generate or Export.

## SolidWorks (optional)

- Works with standalone SolidWorks 2024 on the work PC (tested here on SolidWorks 2026; report problems and send `Exports\crate_designer_log.txt`).
- **Start SolidWorks first** and wait until it is fully open **before** pressing Generate / Export to SolidWorks. The workbook no longer launches SolidWorks for you.
- If SolidWorks says it cannot create a part, set the default part template: **Tools > Options > System Options > Default Templates > Parts** to a valid `.prtdot` file.
- After export, check cell **P8** on Designer Calculator:
  - **Green** - built OK.
  - **Amber** - built with problems (some members or notch cuts failed); see the log.
  - **Red** - export failed.
- Log file: `Exports\crate_designer_log.txt` (use the OpenCrateLog macro to see the path and last lines).

## Quick check

1. Open Rev AF -> **Designer Calculator** (should be the active sheet, cell A1).
2. Enter a product size (or keep the reference case) -> **Generate**.
3. Status line under the buttons should show warnings/notes and **Geometry OK** when the design succeeds.
4. Start SolidWorks, wait until it is fully open, then **Export to SolidWorks**.

Older workbooks (Rev R-Rev U) live in `_archive\old_revs\`. Move closed revs there when no longer in use.
