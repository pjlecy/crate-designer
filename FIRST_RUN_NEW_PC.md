# First run on a new PC (Crate Designer Rev W)

## Copy the folder

1. Copy the **whole** `crate designer` folder to a normal local drive (for example `C:\Projects\crate designer`).
2. Do **not** open the workbook straight from email, Outlook `Content.Outlook`, browser `INetCache`, or an online-only OneDrive path. Excel needs the `sw_macros\`, `Exports\`, and `vba\` folders beside the `.xlsm`.
3. If Windows blocked the download, right-click the folder → **Properties** → **Unblock** (when shown).

## Excel

- Use **Microsoft 365** or **Excel 2021+** (the workbook uses `LET`; older Excel shows `#NAME?` in some cells).
- Enable macros the usual way for your PC (Trust Center → enable macros for this workbook / trusted location). This project does not change registry or Trust Center settings for you.
- Open `Lumber_Efficiency_Designer_Calculator_RevW.xlsm` from the copied folder.

## SolidWorks (optional)

- Any recent SolidWorks install is fine. Press **Generate**, then **Export to SolidWorks**.
- If SolidWorks is licensed through **3DEXPERIENCE**, start it from the desktop shortcut **SOLIDWORKS Design** (not `SLDWORKS.exe` directly).
- If direct export fails, the message explains the manual fallback: Excel copies `ExportCrateWeldment.bas` to `%LOCALAPPDATA%\CrateDesigner\` and writes `crate_root.txt` there and under the workbook's `Exports\` folder.

## Quick check

1. Open Rev W → **Designer Calculator** (should be the active sheet, cell A1).
2. Enter a product size (or keep the reference case) → **Generate**.
3. Status line under the buttons should show warnings/notes and **Geometry OK** when the design succeeds.
4. **Export to SolidWorks** when SolidWorks is available on that PC.

Older workbooks (Rev R–Rev U) live in `_archive\old_revs\`. Rev V stays in the repo root while in use; move it to `_archive\old_revs\` when it is closed.
