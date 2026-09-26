# Cursor fix pack 11 - Rev Z: three design rules (panel span cleats, fork/handling, stacking/tip-over)

Build `Lumber_Efficiency_Designer_Calculator_RevZ.xlsm` from a COPY of Rev Y. Peter approved the three rules below.
Read this whole pack before editing. Work on branch `revv-fixes`; commit locally per section; NEVER push.

## 0. Hard rules (breaking any of these fails the pack)
- Peter has **RevY open in his Excel (PID 11336)** and **SolidWorks open (PID 25144)**. Never kill / stop / close ANY
  process (no Stop-Process, taskkill, .Kill, WM_CLOSE, not even your own stuck python). If something hangs, stop and report.
- Never attach to Peter's Excel (no GetObject / GetActiveObject on Excel.Application; xl_safe starts its own instance).
  Do not touch SolidWorks at all. Do not change macro security / Trust Center settings.
- Never save any .xlsm with openpyxl (read-only openpyxl inspection is fine). Save only through Excel COM (xl_safe).
- RevY and every older rev (root RevV/RevW/RevX/RevY, `_archive\old_revs\*`) must stay byte-identical. Add RevX and RevY
  to `PROTECTED` in `tests\xl_safe.py`. Build from `%TEMP%\revz\RevY_src.xlsm` (already copied, sha256 15B257A8...).
- **Do not write into the repo `Exports\` folder.** GenerateCrate writes `<workbook folder>\Exports\`, so `revz_build.py`
  must build and save the workbook in `%TEMP%\revz\build\` and only then `shutil.copyfile` the closed result to the repo
  root as `Lumber_Efficiency_Designer_Calculator_RevZ.xlsm`. The test suite already works on temp copies - keep it so.
- Never stage `Exports/`, `reference/`, `*.swp`, root RevV, or the RevV_next deletion.
- House style stays the default: every construction option at its default must still give the RevY geometry except
  where rule 1 adds members (section 2). Nothing else in the reference BOM may change.

## 1. Design rules block (inputs, one place)
New module `vba\DesignRules.bas` (or extend HouseStyle / CrateOptions - your call, keep it tidy) plus a workbook setup
macro `ApplyRevZDesignRules` (idempotent, like ApplyRevXTextFit) that builds a block on Designer Calculator below the
construction options, e.g. `AD83:AI97` (check it is empty first; pick the next free rows if not):

Header row: `DESIGN RULES (Rev Z) - editable thresholds; "shop default - confirm" = not from a published source`.
Columns: label in AD (same style as the HOUSE STYLE INPUTS block), value in AH (cream input style), basis in AI
(small grey text, wrapped or shrink - must be readable in a screenshot), and a hover note on each AH cell repeating the
basis. Workbook names for every value cell:

| Name | Default | Label | Basis text (AI) |
|---|---|---|---|
| PanelSpanMax | 24 | Rule 1: max unsupported OSB/plywood span between frame members or cleats (in); blank = rule off | shop default - confirm (Peter's start value; 7/16 OSB sheathing is commonly stamped 24/16 for roof/floor supports - check the stamp) |
| ForkHMin (existing AH36) | 3 | fork_h_min: least fork opening height (in) | shop default - confirm (3 in actual clear) |
| ForkTineW | 6 | Rule 2: typical fork tine width (in) | shop default - confirm (measure your forklift) |
| ForkTineClear | 1 | Rule 2: total side clearance a tine needs in an opening (in) | shop default - confirm |
| ForkSpreadMax | 42 | Rule 2: max fork spread, outside to outside (in) | shop default - confirm (measure your forklift) |
| FourWayOver | 72 | Rule 2: recommend 4-way entry when outside length or width is over (in) | shop default - confirm |
| TipRatioMax | 1.5 | Rule 3: warn when outside height / narrow outside base is over | shop default - confirm (common crating practice) |
| LidFb | 875 | Rule 3: allowable bending stress of lid cleat / joist lumber (psi) | shop default - confirm (use the design value for your species and grade) |
| LumberPcf | 35 | Rule 3: lumber density for crate tare weight (lb/ft3) | shop default - confirm |
| SheathPsf | 1.4 | Rule 3: sheathing weight for crate tare (lb/ft2, 7/16 OSB) | shop default - confirm |
| DoNotStack | (blank) | Rule 3: Do not stack (Yes / blank) | job flag - prints on the status line and traveler |

Do not invent citations beyond these texts. `ForkGapMin` (AH37) stays an optional HARD limit (DESIGN FAIL) and stays
blank by default; when blank it must no longer produce a "not checked" note (rule 2's tine-fit check replaces it).

**Weight input.** Keep the existing `JobWeight` cell (AE7). It now accepts EITHER a number (lb) OR a class picked from a
dropdown: `under 500 lb`, `500-1,500 lb`, `over 1,500 lb` (list validation with the error alert OFF or Information style so
a typed number is still accepted; label it "Product weight (lb or class, optional)"). One parser used everywhere
(`WeightInput(raw, ByRef lb As Double, ByRef cls As String) As Boolean` - returns False when blank):
- number > 0 -> lb = number, cls = "" ; `under 500 lb` -> lb = 500 ; `500-1,500 lb` -> lb = 1500 ;
  `over 1,500 lb` -> lb = 1500 and rule 3 = needs attention ("over 1,500 lb: enter the actual weight or engineer the lid").
  (Class = its upper bound, conservative.) Accept reasonable spellings (en dash, no comma, "<500", ">1500").
- Existing tier logic keeps using a numeric weight (class -> its lb value). Update LoadHouseInputs, UncheckedInputNotes,
  JobTools save/load (weight saved as text so classes round-trip), and any `ShopNum("JobWeight")` use.
- Blank weight: run every check that does not need weight, assume house style, and the status line shows
  **`weight unknown – house style assumed`** (en dash). Remove "weight" from the NOT CHECKED list.
- Include the new names in JobTools save/load (as shop/house settings are) so a saved job restores them.

## 2. Rule 1 - frame and cleat spacing (auto-add members)
When `PanelSpanMax` is a positive number, cap the house span limits used to space members:
`sVert = min(SVertMax, P)`, `hRail = min(HRailMax, P)`, `sLid = min(SLidMax, P)`, `sLidShort = min(SLidShortMax, P)` -
only for walls/lid that have sheathing (walls (none) keep their open-frame logic). The existing NEven spacing then adds
evenly spaced intermediate verticals, rails, lid long cleats and lid cross cleats of the normal frame / cleat profile, so
they flow into the BOM, Cut List, Purchase, layout drawings, sw_placement.csv and the SolidWorks direct build with no
special cases. Seams (PlanAllSeams) run after, as now.
- Count the members added by the rule vs the house limits alone (compute both counts) and report, e.g. `NOTE: Rule 1
  panel span: side walls +2 verticals +1 rail each, end walls +1 vertical +1 rail each, lid +1 long +2 cross cleats
  (bays were up to 53 x 29 in, max 24 in)`. Largest remaining bay (walls and lid) is shown in the hover detail.
- Rule 1 status: `OK` (no members needed), `OK +N cleats` (members added), `off` (blank). Never "needs attention" unless
  the member count exceeds the generator limits (existing fail path).
- Blank PanelSpanMax = exact RevY geometry. This must be tested (section 6).

## 3. Rule 2 - fork and handling (replace the "not checked" fork notes with real checks)
Using the built geometry (skids across W, 2-way openings in the long faces between skids, openings forkGap wide and
hSkid high; 4-way end openings as existing):
- **Opening height**: hSkid >= ForkHMin (and 4-way openD >= ForkHMin) - existing warnings, now with the default 3.
- **Tine fit**: every opening forkGap >= ForkTineW + ForkTineClear, else needs attention.
- **Spread**: find the most central symmetric pair of openings (about the crate centre); tines pushed to the inner edges
  need outside spread `s_min = (distance between the pair's inner opening edges) + 2*ForkTineW`; tines pushed to the outer
  edges give `s_max = distance between outer edges`. OK when s_min <= ForkSpreadMax. Report the usable spread range
  `s_min .. min(s_max, ForkSpreadMax)` in the hover detail (e.g. "set tines 17.5-42 in outside").
- **Skid spacing**: report skid centre spacing vs PSkidMax (always within by construction; say so).
- **4-way recommendation**: 2-way crate with ODL or ODW > FourWayOver -> NOTE recommending 4-way (status stays OK with
  "4-way suggested"). Not a warning.
- **Chamfer note**: always add NOTE "Chamfer skid ends about 45 deg x 1 in for fork entry and dragging (shop default -
  confirm)".
- Rule 2 status: `OK` / `needs attention` (+ short reason). Needs attention also goes in g.warn (AddWarn) so T10 shows it.
- Delete the old notes "Fork gaps ... not checked: least gap between skids ... is blank" and "Fork-entry height ... not
  checked" and the "fork gap" / "fork-entry height" items in UncheckedInputNotes (keep a NOT CHECKED item only if
  ForkHMin / ForkTineW / ForkSpreadMax is blank).

## 4. Rule 3 - stacking and tip-over
- **Tip-over**: ratio = ODH / min(ODL, ODW). ratio > TipRatioMax -> needs attention (AddWarn: "tip-over risk: height
  X is Y x the narrow base Z (max 1.5) - widen the base / add outriggers / brace in transit"). Pallet-only (H=0) skips.
- **Do not stack** = Yes: stacking check skipped, status "Do not stack", NOTE "Mark crate DO NOT STACK"; also add the flag
  to the traveler/Print output if there is a notes area (don't restructure the traveler).
- **Weight blank** (and not Do-not-stack): NOTE "stackable: unknown (no weight)"; rule 3 status shows tip result +
  "stack ?".
- **Weight given**: lid stack-load check for an identical crate stacked on top. Stack load P = product lb + crate tare,
  tare = (sum of lumber member volumes, ft3) * LumberPcf + (sum of sheathing panel areas, ft2) * SheathPsf.
  Uniform load q = P / (ODL * ODW). Simple-beam model, pick the stronger of the member families present:
  lid cross cleats spanning g.w with tributary width = their clear spacing + face; lid long cleats spanning g.l with
  tributary = their spacing; stackable-lid joists (StackLid Yes) on edge spanning g.w, tributary = joist spacing.
  M = q*trib*span^2/8, S = b*h^2/6 of the member as oriented (lid cleats lie flat: b = face, h = thickness;
  joists on edge: b = 1.5, h = 3.5), stress = M/S. OK when stress <= LidFb. Report stress, LidFb, P and tare in the hover
  detail ("model: cleats as simple beams under uniform load - confirm"). Fail -> needs attention: "lid not rated to
  stack an identical crate (X psi > 875): set Stackable lid (AH48) Yes, heavier cleats, or Do not stack".
- Rule 3 status examples: `OK` ; `tip OK, stack ?` ; `needs attention` ; `Do not stack`.

## 5. Status line J9:M9 (same pattern as Rev X: short text + hover note, A100 full text)
Extend UpdateStatusLine / StatusLineShort. Store each rule's status + detail in named output cells inside the rules
block (e.g. RuleCleats / RuleFork / RuleStack in AH rows under a "Results (from Generate)" sub-header, grey, not inputs),
written by GenerateCrate and cleared by Clear All / failed Generate.
- Short text (must stay readable in J9:M9 - widen the 70-char cap only if the text still fits the merged width; check
  with a screenshot) e.g. `Geometry OK | Cleats +13 · Fork OK · Tip OK, stack ? | weight unknown – house style assumed`.
  If too long, abbreviate the rule parts, never the weight phrase.
- Any rule "needs attention" -> amber (or red if T10 is a WARNING, as today). All OK -> green.
- Hover note (and A100): the full text with one line per rule: `Rule 1 cleats: ...`, `Rule 2 fork: ...`,
  `Rule 3 stack/tip: ...`, then the weight line, then the existing notes.

## 6. Tests (no SolidWorks; Cursor must NOT touch SolidWorks)
Add `tests\test_revz_checks.py` (pure Python, like test_revy_checks) and harness cases in `tests\run_crate_tests.py`
(REV = "Z", DEFAULT_WB RevZ; every case that runs for W/X/Y also runs for Z; `LayoutRevAtLeastW/X` treat Z as >= X).
Existing expectations: add `"PanelSpanMax": None` (rule off) to the legacy HOUSE_DEFAULTS path only where a legacy case
checks RevY house geometry, so every existing geometry case still proves the engine is unchanged; update the defaults
check to the new defaults (ForkHMin 3 etc.). Update the Python geometry port (`pack5_checks.house_geometry` or where the
expected member counts come from) to apply the same min() capping so default-setting cases are checked too.
New harness cases (each asserts in the workbook, and for BOM/CSV reads the generated sw_placement.csv on the temp copy):
1. **Reference, rule off** (PanelSpanMax blank): 44 pieces, $287.70 (C7), OD 60 x 35 x 40.9375 - byte-level same
   lumber BOM rows as RevY.
2. **Reference, default rules**: OD unchanged; pieces = 44 + exact added count; the added members listed by group and
   cut length; C7 price reported; status line contains "weight unknown – house style assumed" and all three rules OK.
3. **Small crate** 24 x 18 x 12: rule 1 adds nothing (count equal with PanelSpanMax blank vs 24).
4. **Long crate** 96 x 40 x 40: rule 1 adds intermediate members - more wall verticals / rails / lid cleats in the BOM
   AND in sw_placement.csv (row count and groups), every added body's SW-frame box inside the OD (reuse
   sw_macro_port.member_sw_corners) and upright checks from the Rev Y harness still pass; 4-way suggested note.
5. **Tall narrow** 24 x 18 x 48: tip-over needs attention (ratio > 1.5) in rule 3 and T10.
6. **Weight blank vs given**: blank -> "stackable: unknown (no weight)" + status phrase; `under 500 lb` -> stack OK on
   the reference; number 3000 -> stack needs attention; `over 1,500 lb` -> needs attention; Do not stack = Yes -> status
   "Do not stack", no stack math. Save/load job round-trips a weight class.
7. **Fork on the reference**: opening 21.75 x 3.0, tine fit OK, spread range reported, rule 2 OK, no "not checked" note.
8. **Status line**: short text readable (no "#"), hover note has the three rule lines; Purchase Summary still live
   (existing purchase_live_case must pass for Z).
`tests\build\revz_build.py`: from `%TEMP%\revz\RevY_src.xlsm` -> build in `%TEMP%\revz\build\` -> push `vba\` modules,
run ApplyRevWWorkbookFixes, ApplyRevXTextFit, ApplyRevZDesignRules, AppRev `="Rev Z"`, reference inputs, Generate,
assert OD 60 x 35 x 40.9375, Geometry OK, pieces == the expected default-rule count (compute and hard-code it with a
comment explaining the added members), and with PanelSpanMax blank pieces == 44 (restore 24 after); leave the reference
case generated, P8 blank, A1 selected; save via Excel; then copy to the repo root. Reword "Rev Y" literals in VBA to be
rev-neutral where they name the current rev.

## 7. Docs and wrap-up
README (Rev Z section: the three rules, the thresholds and their "confirm" status, weight input, how to turn rule 1 off),
SW_REBUILD_STEPS if the build line changes, archive this pack to `_archive\fix_packs\`. Run:
`python tests\build\make_sw_excel_module.py check`, `python tests\build\vba_compile_check.py <RevZ>`,
`python tests\test_revz_checks.py`, and the full suite `set NOPAUSE=1` + `python -X faulthandler tests\run_crate_tests.py
Lumber_Efficiency_Designer_Calculator_RevZ.xlsm`. Report every result, the reference default-rule piece count and price,
files changed, and anything skipped. Commit locally (no push).
