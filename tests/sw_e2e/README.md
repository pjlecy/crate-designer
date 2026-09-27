# SolidWorks end-to-end checks (Rev AA / Rev AB)

Builds NEW parts in the running SolidWorks session through the workbook's own Export to SolidWorks path.
Each case works on a temp copy in `%TEMP%\revab_sw\<tag>\` (set `SW_E2E_DIR=revaa_sw` and `SW_E2E_WB=<RevAA path>`
for Rev AA; own DispatchEx Excel; the part is saved in that folder's `Exports\`, never the repo `Exports\`).
Read-only checks, then close only the parts it built (`close_my.py` only closes docs under `%TEMP%\revaa_sw` or
`%TEMP%\revab_sw`). Never touches documents the user has open.

    python tests\sw_e2e\run_case.py ref 56.125 31.125 33
    python tests\sw_e2e\run_case.py peter 66 51 28
    python tests\sw_e2e\run_case.py peter_run 66 51 28 opt_Runners=Yes
    python tests\sw_e2e\run_case.py large 96 48 48
    python tests\sw_e2e\run_case.py way4_4x4 48 40 36 opt_Skid=4x4 opt_ForkEntry=4-way
    python tests\sw_e2e\close_my.py <new part title>

Checks: bodies = Excel pieces = Cut List rows; bbox = OD with Y up (H); skids at Y=0 (on top of the 1x4 runners
when opt_Runners = Yes); lid on top, walls above skids; no floating bodies; max clear frame bay per panel <= Rule 1
span (24 in); weldment feature, folders, cut-list items vs Excel; `sw_colors.py` compares body colours with the
SW Export Color column.

Colours (Rev AB): the first Rev AB run (26 Sep 2026 7:17 PM CT) crashed SolidWorks (slduiu.dll 0xc0000005) about
5 s into the build: the macro coloured each new imported-body feature inside the build loop, before any rebuild
(feature appearance set with Empty config names, then per-face colours). The macro now colours every finished
body once, after the last rebuild (ColourBodies, IBody2.MaterialPropertyValues2, error-guarded). Verified 26 Sep
7:53-7:57 PM CT on small 24x18x18, reference and Peter's job with runners: all bodies coloured, no crash.
`e2e_batch.py "<tag> L W H [opt=val]" ...` runs cases one by one, stops if SolidWorks is gone or a user document is
open, adds verify_revab.py (runners, 1/4 in lengths) and closes only its own part. SW_E2E_WINSHOT=<prefix> also
captures the SolidWorks window before closing.
Note: sw_verify_u.py `bbox_matches_od` assumes X=W; RevAA/AB build X=L, so use verify_revaa.py `bbox_ok`.
