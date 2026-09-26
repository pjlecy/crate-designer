# Cursor fix pack 10 — Rev Y: SolidWorks model must stand upright (base at the bottom)
Approved by Peter 12:04 PM CT Sat 9/26/2026. Local branch `revv-fixes`, git `D:\Git\cmd\git.exe`. Commit locally per section. NO push / merge.

## 0. Hard rules
- Peter has **RevX open in his Excel** and **SolidWorks open** with his part `Crate_Weldment_20260926_120204`. Never kill / stop / close ANY process
  (no Stop-Process, taskkill, .Kill, WM_CLOSE — not even your own stuck python; if something hangs, stop and report). Never attach to his Excel.
  Only use Excel instances you create via `tests\xl_safe.py` (DispatchEx) and Quit via COM. **Do not run or touch SolidWorks** (I will do the SW test builds).
- RevX, RevW, root RevV and `_archive\old_revs\*` must stay byte-identical. Build from a plain file copy: copy root RevX to `%TEMP%\revy\RevX_src.xlsm`.
  Add RevX to `PROTECTED` in `tests\xl_safe.py` (sha256 `13EBEA007FC052BB901560913632FADBD608071F966E1264CB212E98B65639C8`).
- Never save an .xlsm with openpyxl. Don't touch macro security / registry. Don't stage `Exports/`, `reference/`, `*.swp`, root RevV, RevV_next deletion.

## 1. Root cause (already diagnosed — fix exactly this)
`MemberBody` in `sw_macros\ExportCrateWeldment.bas` (and the generated `vba\SWDirectBuild.bas`) uses the CSV coordinates directly as
SolidWorks model coordinates. The CSV is **Z-up** (X = crate length, Y = crate width, Z = height: skids at Z 0–3, lid at the top).
SolidWorks is **Y-up** (Top Plane = floor, standard Isometric / Front views show +Y up). So every exported crate lies on its back:
the lid faces the viewer in the Front/Iso view and the skids stick out at the back/top (Peter's screenshot). Not option- or size-specific.

## 2. Fix
- In `MemberBody`, after the member frame (e1, e2, e3) and origin `o` are computed in CSV inches, map every vector and the origin from
  CSV to SolidWorks with the proper rotation **R: (x, y, z) -> (x, z, -y)** (rotation -90 deg about X; right-handed, no mirroring):
  SW X = CSV X (length), SW Y = CSV Z (height, up), SW Z = -CSV Y (width, toward the back). Apply R to e1, e2, e3 and o before building `arr`.
  Put R in ONE small helper (e.g. `CsvToSw(v)` / `CsvToSwPoint`) and a comment explaining the convention. Everything that places geometry
  (members, panels, notch tools in `ApplyNotchCuts` which call MemberBody) must go through it. Naming/sorting by CSV centres stays as is.
- Also expose a pure function usable from Excel without SolidWorks, e.g. `Public Function SwUpAxisPoint(x, y, z, idx)` or equivalent, so tests
  can call the exact same mapping through `run_macro` (do not duplicate the math only in Python).
- Regenerate `vba\SWDirectBuild.bas` with `python tests\build\make_sw_excel_module.py` (and `check`). Keep CVar() array passing (ByRef arrays crash SW).
- After the build, show the model in the Isometric view (`Part.ShowNamedView2 "*Isometric", 7` then `ViewZoomtofit2`) if the code already sets a view; don't add anything risky.
- Update `sw_macros\SW_REBUILD_STEPS.md` / README: "the model is built Y-up: base on the Top Plane at Y = 0, crate length along X, width along -Z".

## 3. Tests (must not need SolidWorks)
Add a harness case (Rev Y) "SW model stands upright: base below walls, inside footprint". For the reference case AND a non-reference size
(66 x 51 x 28, Peter's job: OD 69.875 x 54.875 x 35.9375) AND a 0 = pallet height case AND 4x4 4-way (U5: 48 x 40 x 36, opt_Skid=4x4, opt_ForkEntry=4-way):
Generate, read `Exports\sw_placement.csv` of the test copy, compute each member's 8 box corners exactly the way MemberBody does (you may port the
frame math to Python in tests\sw_macro_port.py) and map them through the VBA `SwUpAxisPoint` (check the Python port equals VBA on a few points), then assert:
- up axis: overall SW-Y extent == OD height (P10 / Q10:S10), SW-X extent == OD length, SW-Z extent == OD width, min SW-Y == 0, SW-Z range == [-W, 0];
- every Base body (groups Skid, Stringer, Deck, and panel deck if any): min SW-Y >= 0, max SW-Y <= deck top, and inside the footprint (X in [0, L], Z in [-W, 0]);
- every skid's top <= the lowest bottom of every wall body (Side*, End*, Panel Side/End) and of every lid body; every lid body's bottom >= every wall top minus 0.001;
- deck top < lid bottom; base centroid SW-Y < wall centroid SW-Y < lid centroid SW-Y.
Keep all existing tests passing; update any that assumed the old SW orientation (e.g. bbox axis order in tests or tools).

## 4. Revision / build
- `tests\build\revy_build.py` (model on revx_build.py): copy `%TEMP%\revy\RevX_src.xlsm` -> `Lumber_Efficiency_Designer_Calculator_RevY.xlsm`, import all vba\,
  set AppRev `="Rev Y"`, run the Rev W + Rev X layout fixes (idempotent; `LayoutRevAtLeastW/X` must treat Y as >= X), Generate the reference case,
  assert 44 pieces / OD 60 x 35 x 40.9375 / Geometry OK, select Designer A1, blank P8, save via xl_safe.
- The revision test forbids other `Rev <letter>` text in VBA/cells when AppRev = Rev Y: reword any "Rev X" comments/strings.
- `tests\run_crate_tests.py`: DEFAULT_WB -> RevY, REV = "Y", run the W/X-only cases for Y too (`REV in ("W","X","Y")`).
- README: short Rev Y section. Archive this pack to `_archive\fix_packs\` at the end.

## 5. Verify, then report
`python tests\build\vba_compile_check.py Lumber_Efficiency_Designer_Calculator_RevY.xlsm`, `python tests\build\make_sw_excel_module.py check`,
`set NOPAUSE=1` + `python -X faulthandler tests\run_crate_tests.py Lumber_Efficiency_Designer_Calculator_RevY.xlsm` -> all PASS.
Final report: what changed in plain words, test results, anything not done.
