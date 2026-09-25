# MASTER PROMPT: paste this one into Cursor (crate designer folder open)

Work through these three files in order, fully finishing each before starting the next:
1. `CURSOR_FIX_PACK_RevS.md` (formula, kerf, and nest fixes, plus script safety)
2. `CURSOR_FIX_PACK_RevS_geometry.md` (frame placement, top deck, orientation)
3. `CURSOR_FIX_PACK_RevS_pack3.md` (leftovers, shop features, cleanup, test loop, git; SolidWorks section is write-up only)

Start with pack 3 section E: `git init` and commit the current state as "baseline RevR" before any change. Commit after each pack.
After each pack, run the test harness from pack 3 section D once it exists and fix any FAIL before moving on.
Hard rules for all of them: never modify RevR, no openpyxl saves of .xlsm, save only when every edit succeeds, restore Excel macro security, and move files rather than delete them.
The "Max top header spacing" input stays blank for Peter.
At the end, give me one combined report: done and not done per pack, the latest test results table, and anything you need from me.
