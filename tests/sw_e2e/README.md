# SolidWorks end-to-end checks (Rev AA)

Builds NEW parts in the running SolidWorks session through the workbook's own Export to SolidWorks path.
Each case works on a temp copy in `%TEMP%\revaa_sw\<tag>\` (own DispatchEx Excel; the part is saved in
that folder's `Exports\`, never the repo `Exports\`). Read-only checks, then close only the parts it built
(`close_my.py` only closes docs under `%TEMP%\revaa_sw`). Never touches documents the user has open.

    python tests\sw_e2e\run_case.py ref 56.125 31.125 33
    python tests\sw_e2e\run_case.py peter 66 51 28
    python tests\sw_e2e\run_case.py small 24 18 18
    python tests\sw_e2e\run_case.py large 96 48 48
    python tests\sw_e2e\run_case.py way4_4x4 48 40 36 opt_Skid=4x4 opt_ForkEntry=4-way
    python tests\sw_e2e\close_my.py <new part title>

Checks: bodies = Excel pieces = Cut List rows; bbox = OD with Y up (H); skids at Y=0, lid on top, walls above
skids; no floating bodies; no body-body interference (SW intersect); max clear frame bay per panel <= Rule 1
span (24 in); weldment feature, Base / Side walls / End walls / Lid folders, cut-list items vs Excel.
Note: sw_verify_u.py `bbox_matches_od` assumes X=W; RevAA builds X=L, so use verify_revaa.py `bbox_ok`.
Its cut-list compare rounds lengths to 4 dp, so 20.59375 can split 20.5937 / 20.5938 (not a model error).
