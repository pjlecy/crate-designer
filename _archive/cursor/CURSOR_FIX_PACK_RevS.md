# Cursor fix pack: Crate Designer RevR to RevS (2026-09-25)

Paste everything below the line into Cursor with this folder open.

---

You are fixing `Lumber_Efficiency_Designer_Calculator_RevR.xlsm` in this folder. Findings come from a read-only Bug Hunter pass, and Auditor confirmed #4.

## Hard rules
1. NEVER edit RevR in place. First copy it to `Lumber_Efficiency_Designer_Calculator_RevS.xlsm` and make every change in RevS only.
2. Do NOT save the workbook with openpyxl. That has corrupted it before (RevK/RevQ) and it drops the VBA. Use Excel COM (pywin32) with `keep_vba`-safe saves, or edit the VBA modules and re-import them through Excel.
3. Any COM edit script must open RevS, make its changes, and call `Save` ONLY after all edits succeed. On any exception, `Close(False)`. No `finally: wb.Close(True)`.
4. Do NOT change frame placement, deck orientation, or the dimension ordering (#2, #3, #10). Those are on hold for a mechanical sign-off.
5. After the changes, recalc and report the before and after values listed under each item.

## Fixes

**#4 Cut List vs buy list (16 vs 13 boards).** The `Cut List!A6` LET reads `'Designer Calculator'!$G$13:$G$42` per piece, but G says "pooled" after the first row of each profile (G15, G17 to G20, G22). So it falls back to the shortest active stock at least as long as the cut. Fix it by looking up the preferred stock length per PROFILE, not per row. Second cause (from Auditor): after the length sort, each new board takes the stock length of the cut that opens it, while Designer packs each profile on one length. Make the Cut List pack each profile on the same stock length Designer chose. Done means the Cut List board count equals `Designer!E6`, `Cut List!F3`, and `Purchase Summary!C5` (13 in the current file), with matching stock lengths per profile (for example, 1x4 is 3@120 in both).

**#5 Kerf validation.** `Designer!D3` data validation is set to lessThan 0, so it rejects 0 and 0.125. Change it to decimal >= 0 (a sensible upper limit like 0.5 is fine). The same bug exists in RevQ, so just fix RevS.

**#6 Waste%.** `Designer!K13:K42` computes J/R (the panel Cut H column) and should compute J/AB. K13 reads 176.7% now and should read about 22.1%.

**#7 Panel nest kerf.** `PanelTools.EmitCutListForMat` around line 222, and the same pattern in ShelfSheets around line 105, add kerf only before the first piece. Pieces run past the 48" sheet edge, and the Cut List sheet count disagrees with Designer. Add kerf between every piece. Done means no piece extends past the sheet edge, and the sheet counts match Designer.

**#12 Script safety.** The `_inject_*`, `_fix_*`, and `_patch_*` scripts in this folder save the live workbook in place with no backup, save half-failed edits in `finally`, and permanently set HKCU `AccessVBOM=1` plus enable-all macros. Fix all of them:
- Take the target path as an argument (no hardcoded RevR), and write a timestamped backup copy before opening it.
- Save only on success; on failure call `Close(False)`.
- Read the original `AccessVBOM` and macro-security values, and restore them in `finally`.
- Also update `_export_audit.py`, which still targets RevP.
Don't re-run the old inject scripts against RevS. `_review_vba` is out of sync with the workbook, and re-injecting would revert the nest code.

## Report back
A short list covering which items are done, the before and after values (board counts, K13, D3 validation, sheet counts), anything you could not fix, and confirmation that RevR is unchanged (size 329,684 bytes, modified 9/14).
