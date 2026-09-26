# Cursor fix pack 12 - Rev AA: Polish review fixes + declutter the Designer first page

Build `Lumber_Efficiency_Designer_Calculator_RevAA.xlsm` from a COPY of Rev Z. Peter approved it. Read this whole
pack before you edit anything. Work on branch `revv-fixes`, commit locally per section, and NEVER push.
AppRev becomes `="Rev AA"`.

## 0. Hard rules (breaking any of these fails the pack)
- Peter has **RevY open in his Excel (PID 11336)** and **SolidWorks open (PID 25144)**. Never kill, stop or close ANY
  process: no Stop-Process, taskkill, .Kill or WM_CLOSE, not even your own stuck python. If something hangs, stop and report.
- Never attach to Peter's Excel (no GetObject / GetActiveObject on Excel.Application; xl_safe starts its own instance).
  **Do not touch SolidWorks at all.** Do not change macro security or Trust Center settings.
- Never save any .xlsm with openpyxl. Read-only openpyxl inspection is fine. Save only through Excel COM (xl_safe).
- RevZ and every older rev (root RevV/RevW/RevX/RevY/RevZ, `_archive\old_revs\*`) must stay byte-identical. Add RevZ to
  `PROTECTED` in `tests\xl_safe.py`. Build from `%TEMP%\revaa\RevZ_src.xlsm` (already copied, sha256 F3CDCD72...).
- **Do not write into the repo `Exports\` folder.** `revaa_build.py` builds and saves in `%TEMP%\revaa\build\`, then
  `shutil.copyfile`s the closed result to the repo root. The test suite already uses temp copies; keep it that way.
- Never stage `Exports/`, `reference/`, `*.swp`, root RevV, or the RevV_next deletion.
- **Geometry, BOM, prices, cut list, sw_placement.csv and the SolidWorks direct build must not change.** Reference with
  default rules = 67 pieces / $326.40 / OD 60 x 35 x 40.9375. With PanelSpanMax blank = 44 / $287.70. Peter's job
  66 x 51 x 28 = 63 pieces / $541.80. Brace span PanelSpanMax stays 24 by default.
- Do not move any input or named cell to a new address (VBA, tests, save/load and SW export use hard addresses).
  Change labels, styles, validation, shapes and hints only. Moving LABEL or HINT text is fine. When you hide or clear a
  cell, first grep `vba\`, `tests\` and every workbook formula / defined name for the address. If it is referenced,
  keep the value and hide it with NumberFormat `;;;` plus a neutral style instead of clearing it.

## 1. Rev ordering (do first - two-letter revs)
`LayoutRevAtLeastW/X/Z` compare `Mid$(AppRev, 5, 1)`, so "Rev AA" would read as "A" and switch every W/X/Z feature OFF.
Add `Public Function AppRevOrdinal() As Long` (A=1 ... Z=26, AA=27, AB=28: base-26 over the letters after "Rev ").
Make every `LayoutRevAtLeast*` use it, and add `LayoutRevAtLeastAA()`. Grep for any other `Mid$(rev, 5, 1)` /
`AppRev` letter compare and fix it. Tests: `run_crate_tests.py` REV detection regex must accept `RevAA`
(`Rev([A-Z]{1,2})`). Add a helper `rev_at_least(x)` and use it wherever the harness does `REV == "Z"`, so every Z
case also runs for AA. Add a VBA/pure test that AppRevOrdinal("Rev Z") < ("Rev AA").

## 2. Polish review - top 5 (MUST)
1. **AE6 / AD7 weight wording.** Rev Z's `ApplyRevZDesignRules` wrote the label text into AE6 (the "Designed by"
   INPUT). Fix it:
   - Clear AE6 and keep it a cream unlocked input.
   - Set AD7 to "Product weight (lb or class, optional)" in the AD2:AD6 label style.
   - Change ApplyRevZDesignRules so it writes AD7, never AE6.
   - Test: AE6 is blank after the build, and AD7 has the new label.
2. **G5:I5 colour key.** "Cream = input / Required * / Result" is white text on cream/green (unreadable), and it
   replaced the Waste / Efficiency headings of G6 / I6.
   - Restore the headings in the A5/C5/E5 header style: G5 "Waste (in)" and I5 "Efficiency" (merge like A5:B5 if the
     neighbours are merged).
   - Move the colour key into the notes box (section 5, D20) as dark text on each colour swatch: "Cream = input",
     "* = required", "Green = result".
3. **Purchase Summary G4/G5.** G5 sums lumber line costs only but is titled "Grand total".
   - Make G4 "Grand total (lumber + sheets)" and G5 `=C22` (the COMBINED COST, the same value Designer C7 shows).
   - Check C22 is the combined cost (reference $326.40). Keep G5's number format.
   - Also rename the lumber-only figure next to it if one is shown. purchase_live_case must still pass (update its
     G5 expectation for AA).
4. **J6** says "Skid height" but K6 is the deck gap (0.125). Rename J6 to "Deck gap (in)".
5. **Rules link, print area, cream inputs.**
   - Add a readable hyperlink cell near the status line: "Design rules & settings >" to AD83. Use the retired J10:K10
     (merge J10:K10) or another free cell within J10:M11 that is not an input.
   - Add a back link "< Back to top" to J9 (or A1) inside the rules header area (e.g. AI83), and on the other side
     section headers (AD13, AD34, AD62).
   - Extend the Designer print area from `$A$1:$AN$81` to cover the rules block and notes (`$A$1:$AN$103`).
   - Make AH84:AH93 the standard cream input style (CrateInput, RGB 252,245,228) instead of the teal fill.

## 3. Polish review - D items (MUST/SHOULD)
- **D1** Row 1 buttons (Save job / Load job / Print traveler) overlap the A1 title text. Move or resize them so no
  shape overlaps the title's text. Measure the title width; if needed, shorten the button captions or move the buttons
  right. Test: every row-1 shape `.Left` >= the right edge of the title text estimate, or `.Top` is below row 1.
- **D2** The flow hint "Size > Options > Generate > Export > Cut List" (J8) is hidden under the row-8 buttons. Remove
  it from J8 and put it at the top of the notes box (D20). Update the RevX text-fit test for AA.
- **D3** Clear All sits next to Generate. Move Clear All to the end of the button row (or the far left), with at least
  one button-width gap from Generate. Keep its macro assignment.
- **D4** J5:L5 have fixed alert-like fills (K5 amber FEF3C7, L5 red FEE2E2). Use the normal label style (J/L) and
  result style (K/M), consistent with J4:M7.
- **D5** Material labels: N3 "Wall material" sits above N4 and N6 "Lid material" sits below N5, which is confusing.
  - Label each input next to it: N3 becomes the header "Sheathing (walls N4 / lid N5)", or put small grey "walls" /
    "lid" labels in O4 / O5 if they are free and unreferenced. N6 is cleared if unreferenced.
  - Q5 "Panels" becomes "Panel lines".
- **D8** The status appears in 4 places: J9, the AB10:AE10 display, hidden T10 and A100. Keep **J9** (short + hover)
  and **one readable box**: the status-detail box A100:H103, styled in D20 with the label "Status detail (full text)".
  - Remove the AB10:AE10 display: unmerge, clear, no fill, no comment.
  - Keep T10 as hidden storage (NumberFormat `;;;`). Macros and tests read it.
  - Update `ApplyT10Message` / `RefreshT10Display` / `ClearT10Message` / `EnsureT10DisplayLayout` for AA so nothing
    is written to AB10.
- **D9** With weight blank, spell it out.
  - The J9 rule part and AH97 say "Stacking not checked – enter weight in AE7" (en dash) instead of "stack ?".
  - Keep Peter's required phrase "weight unknown – house style assumed" in J9.
  - Example J9: `Geometry OK | Cleats +23 · Fork OK · Tip OK | weight unknown – house style assumed · Stacking not
    checked – enter weight in AE7`.
  - J9 wraps (8 pt). It must fit the 32 pt row. If it needs 3 lines, raise row 9 to fit 3 lines at 8 pt and update the
    row-height test for AA. Check with a screenshot (worst case: tall narrow 24x18x48 with weight blank).
  - The hover and A100 keep the full detail.
- **D10** AE7 weight input.
  - Validation becomes Information style (a typed number is accepted silently or with an info note, never an error),
    with the input message "Type pounds or pick a class".
  - Tie K7 (Weight tier) and AH50:AH52 to it:
    - K7 shows "–" plus the hover "enter weight in AE7" when AE7 is blank. It shows the tier letter only when a weight
      is set (the tier logic already uses the parsed AE7 weight).
    - AD50:AD52 labels say they apply to the AE7 weight.
  - Update the harness K7 expectations for AA.
- **D12** Rule inputs cream (the same fix as top-5 #5).
- **D13** AD84 and AD88 labels are shrunk to tiny text, and the AD83 header is cut off.
  - Shorten so they fit AD:AG at 9 pt with no shrink:
    - AD84 "Rule 1: max unsupported panel span (in); blank = off"
    - AD88 "Rule 2: suggest 4-way entry when L or W over (in)"
  - AD83: "DESIGN RULES - editable; 'confirm' = shop default, not a published source". It must be fully visible
    (merged AD83:AI83; wrap and raise the row only if needed).
  - Check every AD84:AD93 label fits without ShrinkToFit (estimate chars vs width, and check the screenshot).
- **D14** AH95:AH97 results are cut off ("tip OK, stack" ...) and the labels look like code names.
  - Labels:
    - AD95 "Rule 1 - wall/lid cleats"
    - AD96 "Rule 2 - fork & handling"
    - AD97 "Rule 3 - tip-over & stacking"
  - Result texts must fit the AH cell, e.g. "OK, +23 pcs", "OK", "Tip OK; stack not checked". Shorten the texts
    and/or widen column AH (check nothing above in AH breaks).
  - Keep the named cells RuleCleats/RuleFork/RuleStack.
  - Update my harness asserts: they check AH95 == "OK +23 pcs" etc. Change them to the new wording.
  - DesignRulesStatusShort must still produce the J9 parts.
- **D15** Wrong dropdowns: AF72 (wall sheathing formula cell) carries the "2x4 flat,..." wall-frame list, and AF76
  (lid sheathing formula cell) carries "2-way,4-way". Delete validation on AF72 and AF76 only. AF74 / AF80 keep theirs.
- **D16** Grey default hints for the option inputs AF64:AF80. For each option row whose input is blank, show the
  default in grey italic next to it (AI column), e.g. `=IF(TRIM(AF64)="","default: 2x6 stacked flat x2","")`.
  Use the first entry of each list, matching the "blank = default" rule in AD62. Skip AF72/AF76 (formula cells).
- **D20** Restyle the notes A82:I103 as one clean block. It is the "Reference & status detail" box:
  - Header band (the A9 style) "NOTES & REFERENCE".
  - Colour key with swatches (from #2).
  - Flow hint (from D2).
  - Summary-math and BOM-column notes in plain dark 9 pt text. Remove the stray dark fills on B92/B95 that hide
    text, the cream unlocked B96, and the random fills.
  - The status-detail box A100:H103 labelled "Status detail (full text)", wrapped and readable.
  - No text cut off in the screenshot.
- **S1** "Yellow = editable" becomes "Cream = editable" on Stock Lumber A2 and Stock Sheets A2 (and anywhere else;
  grep sharedStrings and VBA).
- **T1** Stock Sheets A2 "Material names must match Panel Calculator." becomes "Material names must match the Designer
  N4/N5 list."

## 4. NEW from Peter: declutter the Designer first page
"Make the first page remove anything not needed to keep clutter down." Keep the core inputs (K2, M2, K3, M3, D3, G3,
N4, N5, L10/M10, J11/K11, L11/M11, M-column house values), buttons, key results (A5:I7, P5:X7, P10 OD) and the status
line J9 visible up top. Everything else not needed day to day is hidden, grouped, or moved to the linked side section,
with a link there and a back link:
- Retired cells J10/K10, AD14, AD15, AD23, AD35, AH35: remove the "Retired - not used" text and grey fill (neutral,
  locked). Only if unreferenced; otherwise hide with `;;;`. Existing names that point at them stay.
- Duplicate status text: AB10 display (D8). G10 "Clear:" duplicates M7 "Clear inside", so remove E10 "Enter size",
  F10 "Clear:" and G10 if unreferenced; otherwise hide with `;;;`. Update the text-fit test (it checks E10) for AA.
- Stale hints: J8 flow hint (D2). H3 "No unit col/suffix" becomes a hover note on G3. E7 "Lumber $ + Sheets $ (live
  from Purchase Summary)" becomes a hover note on C7. A2 "Job header ->" becomes a readable link (NICE below). Remove
  the G5:I5 key (#2).
- Helper columns: hide pure calculation helper columns on the Designer that have no user-facing header (check AA
  and AB; AB is already hidden). Never hide a column holding an input or a result a user reads.
- Shop-wide default settings and rule constants (AD13:AI24 shop standards, AD34:AI60 house style inputs, AD83:AI97
  rules) stay at their addresses in the side section (columns AD+). Make it clearly a linked side section:
  - A band above AD13, e.g. AD12 "SHOP SETTINGS & RULES (shop-wide - rarely changed)", with a "< Back to top" link.
  - A link from the first page: the J10 link from #5 can read "Settings & design rules >".
  - The job header AD1:AE7 and the construction options AD62:AI81 (per-job) stay reachable: J1 "More options >"
    link (readability NICE below), A2 job-header link.
- Related NICEs:
  - A2 "Job header ->" becomes readable: white or light text on the dark band, at least 9 pt, and a hyperlink to AD1.
  - J1 link text becomes readable on the dark fill (white, underlined, hyperlink to AD62).
  - Purchase Summary A2: replace the stale "Run Recalc Nest after panel edits" with current wording (the nest runs
    automatically on Generate), e.g. "Lumber (top) + sheets (below). Panel BOM is on Designer Calculator (Panels);
    the nest updates automatically on Generate."
  - Stock Lumber: hide columns Z:AA (helpers).
  - Stock Sheets: hide column Z (Z5:Z13 helper list). First check that no dropdown or formula needs them visible;
    hidden is fine for formulas.
- Freeze panes stay at A11. Nothing that was visible and used in rows 1-11 may disappear except the listed items.

## 5. Setup macro, build, tests
- New module `vba\RevAAPolish.bas` with `Public Sub ApplyRevAAPolish()`, idempotent like ApplyRevZDesignRules:
  - It does all the workbook-layout changes above.
  - It runs after ApplyRevWWorkbookFixes, ApplyRevXTextFit and ApplyRevZDesignRules (make sure those, when re-run,
    don't undo AA changes; gate with LayoutRevAtLeastAA).
- `tests\build\revaa_build.py`, copied from revz_build:
  - Source `%TEMP%\revaa\RevZ_src.xlsm`, build in `%TEMP%\revaa\build\`.
  - Push `vba\` modules, run the setup macros including ApplyRevAAPolish, set AppRev `="Rev AA"`.
  - Reference inputs, then Generate. Assert 67 pieces / 326.40 / OD 60 x 35 x 40.9375, and 44 / 287.70 with
    PanelSpanMax blank (then restore 24).
  - Leave the reference generated, P8 blank, A1 selected. Save via Excel and copy to the repo root.
- Tests (`tests\run_crate_tests.py` REV "AA", DEFAULT_WB RevAA; every Z case also runs for AA) plus
  `tests\test_revaa_checks.py` (pure python/openpyxl read-only).
- One new harness case per item: top-5 #1-#5, D1, D2, D3, D4, D5, D8, D9, D10, D12, D13, D14, D15, D16, D20, S1, T1,
  the declutter list and each NICE. Each asserts the cell text/style/validation/shape position/hidden state in the
  built workbook. Plus:
  - A case that fails if any defined name is broken (`#REF!`).
  - The Generate reference / Peter 66x51x28 counts and prices above.
  - The SW placement CSV unchanged vs Rev Z for the reference: compare row count and member names (from the
    existing sw_placement harness, no SolidWorks).
  - Save/load job round trip.
  - Every button's OnAction macro still exists.

## 6. Docs and wrap-up
- README: add a Rev AA section (what moved, where settings live, the links).
- Archive this pack to `_archive\fix_packs\`.
- Run all of these:
  - `python tests\build\make_sw_excel_module.py check`
  - `python tests\build\vba_compile_check.py Lumber_Efficiency_Designer_Calculator_RevAA.xlsm`
  - `python tests\test_revaa_checks.py`
  - `python tests\test_revz_checks.py` (it must still pass or be REV-gated)
  - the full suite: `set NOPAUSE=1`, then `python -X faulthandler tests\run_crate_tests.py
    Lumber_Efficiency_Designer_Calculator_RevAA.xlsm`
- Report every result, files changed, and anything skipped with the reason. Commit locally (no push).
