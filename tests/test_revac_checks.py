"""Pure-Python checks for Rev AC (Peter's reference wall joinery, realistic SW colours). No Excel and no SolidWorks.

Run: python tests/test_revac_checks.py
"""
from __future__ import annotations

import math
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
FAILS: list[str] = []


def check(label: str, ok: bool, detail: str = "") -> None:
    if ok:
        print(f"ok  {label}")
    else:
        FAILS.append(f"{label}: {detail}")
        print(f"FAIL  {label}: {detail}")


def rd(rel: str) -> str:
    return (ROOT / rel).read_text(encoding="utf-8", errors="replace")


def wall_pieces(n_v: int, n_r: int) -> int:
    """Rev AC wall frame count: rails run through (nR), verticals cut between each pair of rails (nV x (nR - 1))."""
    return n_r + n_v * (n_r - 1) if n_r >= 2 else n_v + n_r


def main() -> int:
    check("xl_safe protects RevAB", "revab.xlsm" in rd("tests/xl_safe.py"))
    hs = rd("vba/HouseStyle.bas")
    check("side mid rails run the full frame length (0 .. ODL)",
          re.search(r'AddMem "SideMidRail", "SideRail", "Side mid rail".*?, prof, 0, yWall, c\(k\), _\s*g\.ODL, yWall', hs, re.S) is not None)
    check("end mid rails run between the side walls (bo .. bo + w)",
          re.search(r'AddMem "EndMidRail", "EndRail", "End mid rail".*?xc, g\.bo, c\(k\), _\s*xc, g\.bo \+ g\.w, c\(k\)', hs, re.S) is not None)
    check("side verticals cut between rails j and j + 1", "g.rsZ(j) + g.rsF(j), c(k), yWall, g.rsZ(j + 1)" in hs)
    check("end verticals cut between rails j and j + 1", "g.reZ(j) + g.reF(j), xc, cc, g.reZ(j + 1)" in hs)
    check("end verticals kept inside the CutRound-floored end rails", "If mCutQ > 0 Then FloorSpan eyA, eyB" in hs and "If cc + f / 2# > eyB Then cc = eyB - f / 2#" in hs)
    check("no 'mid rail piece' cut between verticals any more", '"Side mid rail piece"' not in hs and '"End mid rail piece"' not in hs)
    dr = rd("vba/DesignRules.bas")
    check("WallPieces: nR + nV x (nR - 1)", "p = nR + nV * (nR - 1)" in dr)
    check("rule 1 note describes the joinery", "rails run through the full frame length" in dr)
    # Reference crate (60 x 35 x 40.9375 OD), rule 1 on: side wall 3 rails x 4 verticals = 3 + 4 x 2 = 11 (Rev AB: 2 rails + 4 verticals
    # + 3 mid-rail pieces = 9); rule off: 2 rails + 2 verticals = 4 per wall (Peter's weldment BOM).
    check("side wall 3 rails x 4 verticals -> 11 pieces", wall_pieces(4, 3) == 11)
    check("rule off wall 2 rails + 2 verticals -> 4 pieces", wall_pieces(2, 2) == 4)
    check("rule 1 per wall: ApplyWallSpanRule called after the house counts", "ApplyWallSpanRule g, panelSpan, rule1Off" in hs)
    check("rule 1 no longer caps wall spacing in both directions", "g.sVert = Application.Min(g.sVert, p)" not in dr and "g.hRail = Application.Min(g.hRail, p)" not in dr)
    check("rule 1: bay passes on its short side, compares verticals vs rails by pieces then lineal", all(k in dr for k in ("Sub ChooseWall", "WallLineal", "WallFits", "BayOf")))
    check("rule 1: sheet strong-axis direction handed to the panel layout", "gWallOrientSide" in hs and "gWallOrientEnd" in hs and 'orient = "H" And ok1' in hs)
    check("rule 1 label / note explain the rule", "short side" in dr and "strong axis" in dr and "short side" in rd("vba/RevACSetup.bas"))
    check("splices: wall rails alternate joint spots by height", "Function RailParity" in hs and "Optional ByVal parity As String" in rd("vba/Splices.bas"))
    # Reference crate side wall (60 in long, 2x4 frame 3.5 in, limit 24): house bays 53 x 29 -> short side 29 > 24;
    # +2 verticals (bays 15.3 x 29, strong axis horizontal, 6 pieces) beats +1 rail (bays 53 x 12.75, 7 pieces)
    check("side wall: 4 verticals x 2 rails = 6 pieces < 2 verticals x 3 rails = 7", wall_pieces(4, 2) == 6 and wall_pieces(2, 3) == 7)
    mf = rd("vba/Manufacture.bas")
    m = re.search(r"Function SWColorDefault.*?End Function", mf, re.S)
    body = m.group(0) if m else ""
    cols = dict(re.findall(r'Case "([^"]+)":\s*SWColorDefault = "(\d+,\d+,\d+)"', body))
    check("SWColorDefault covers all 8 rows", len(cols) == 8, str(cols))
    rgb = {k: tuple(int(x) for x in v.split(",")) for k, v in cols.items()}
    check("lid = OSB walls (OSB tan, not green)", rgb.get("Lid") == rgb.get("OSB walls") and rgb.get("Lid", (0, 1, 0))[1] < rgb.get("Lid", (0, 1, 0))[0])
    pine = [v for k, v in rgb.items() if k not in ("Lid", "OSB walls")]
    check("pine rows blond (R > G > B, R >= 195) and distinct", all(v[0] > v[1] > v[2] and v[0] >= 195 for v in pine) and len(set(pine)) == len(pine), str(pine))
    check("lid panels map to the Lid row, lid cleats to Wall frames",
          re.search(r'Case "PanelLid": SWColorRow = "Lid"', mf) is not None and re.search(r'Case "LidCleat", "LidCross", "LidJoist": SWColorRow = "Wall frames"', mf) is not None)
    setup = rd("vba/RevACSetup.bas")
    check("RevACSetup writes the defaults into AH106:AH113", "ApplyRevACSetup" in setup and "SWColorDefault" in setup)
    mac = rd("sw_macros/ExportCrateWeldment.bas")
    check("macro falls back to pine / OSB when the CSV has no Color", "Function DefaultColour" in mac and '"196;158;104"' in mac
          and "If Len(gMem(idx).colr) = 0 Then gMem(idx).colr = DefaultColour(gMem(idx))" in mac)
    check("SWDirectBuild regenerated from the macro", "DefaultColour" in rd("vba/SWDirectBuild.bas"))
    check("CrateOptions: LayoutRevAtLeastAC", "Function LayoutRevAtLeastAC" in rd("vba/CrateOptions.bas"))
    bld = rd("tests/build/revac_build.py")
    check("build copies from a RevAB temp copy, never saves RevAB", "RevAB_src" in bld and "ApplyRevACSetup" in bld)
    check("build asserts Peter's weldment BOM (rule 1 off, rounding off)", "31.125, 4" in bld and "27.5, 4" in bld)
    print(f"\n{len(FAILS)} failure(s)")
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main())
