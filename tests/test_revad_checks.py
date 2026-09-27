"""Pure-Python checks for Rev AD (efficiency: cost-optimal cut-from-stock nest, strong-axis sheet nest with offcut
reuse, load sizing, deck snapping, efficiency summary). No Excel and no SolidWorks.

Run: python tests/test_revad_checks.py
"""
from __future__ import annotations

import itertools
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


def fits(cuts, L, kerf):
    return sum(cuts) + (len(cuts) - 1) * kerf <= L + 1e-9


def best_cost(cuts, stock, kerf):
    """Brute force (small cases): cheapest set of boards holding all cuts, by the Rev AD fit rule."""
    best = None
    n = len(cuts)
    # assign each cut to a board index 0..n-1, boards take the cheapest length that holds them
    for assign in itertools.product(range(n), repeat=n):
        if any(assign[i] > max(assign[:i] + (-1,)) + 1 for i in range(n)):
            continue
        cost = 0.0
        ok = True
        for b in set(assign):
            cs = [cuts[i] for i in range(n) if assign[i] == b]
            opts = [p for L, p in stock if fits(cs, L, kerf)]
            if not opts:
                ok = False
                break
            cost += min(opts)
        if ok and (best is None or cost < best):
            best = cost
    return best


def next_fit_single(cuts, L, kerf):
    n, rem = 0, 0.0
    for c in sorted(cuts, reverse=True):
        if n and c + kerf <= rem + 1e-9:
            rem -= c + kerf
        else:
            n, rem = n + 1, L - c
    return n


def main() -> int:
    check("xl_safe protects RevAC", "revac.xlsm" in rd("tests/xl_safe.py"))
    co = rd("vba/CrateOptions.bas")
    check("LayoutRevAtLeastAD defined", "Public Function LayoutRevAtLeastAD()" in co)
    check("skid build / stringer choice refactored out of LoadOptions", "Public Sub ApplySkidBuild(" in co and "Public Sub ApplyStrChoice(" in co)
    check("skid dropdown still offers 2x6 stacked (default) and 4x4", '"2x6 stacked flat x2,2x6 on edge,4x4,' in co)
    sn = rd("vba/StockNest.bas")
    for fn in ("NestBest", "NestRevAC", "NominalBF", "ParseLenList", "BoardUsed", "StockLensFor"):
        check(f"StockNest.{fn}", f"Public Function {fn}(" in sn)
    check("Stock Plan signature covers kerf, BOM, stock and NestStockLens",
          "'Designer Calculator'!$D$3,'Designer Calculator'!$B$13:$E$42,'Stock Lumber'!$A$5:$C$103,'Stock Lumber'!$F$5:$F$103,NestStockLens" in sn)
    check("unpriced (TBD) stock only used when it clearly pays", "maxRate * 3#" in sn)
    su = rd("vba/RevADSetup.bas")
    for nm in ("NestStockLens", "LoadSizing", "SafetyFactor", "MemberFb", "NearLimit", "DeckGapLoadMax", "SkidSpanMax",
               "SnapTol", "AutoSkidList", "AutoStrList"):
        check(f"setting {nm} created by RuleInputRow", f'"{nm}"' in su)
    check("BOM / Purchase / Cut List formulas fall back to Rev AC when the plan is stale",
          su.count("IFERROR(StockPlanOK,FALSE)") >= 7)
    pt = rd("vba/PanelTools.bas")
    check("sheet nest: MaxRects packer and strong-axis lock", "Private Function NestMaxRects(" in pt and "OrientOK(i, True, sw, sh)" in pt)
    check("sheet nest: Rev AC baseline counter", "Public Function BaselineSheets(" in pt)
    hs = rd("vba/HouseStyle.bas")
    check("wall pieces carry the strong-axis note", hs.count("sheet long side along") == 2)
    check("load sizing / deck snap hooked into ComputeHouseGeom (Rev AD only)",
          "If LayoutRevAtLeastAD() Then LoadSizeChoose g" in hs and "If g.lsOn Then LoadSizeApplyCounts g" in hs and
          "SnapDeckLength g" in hs)
    ls = rd("vba/LoadSizing.bas")
    check("load sizing needs a weight and LoadSizing = Yes", 'ShopText("LoadSizing")' in ls and "LoadWeight(" in ls)
    check("margin = allowable / stress with the safety factor", "SafetyFactor" in ls and "MemberFb" in ls)
    ui = rd("vba/UIHelpers.bas")
    check("baseline computed before, summary written after the nest", "EffBaselineCompute g" in ui and "EffWriteSummary g" in ui)
    es = rd("vba/EffSummary.bas")
    check("baseline runs with efficiency off and always resets it", es.count("gEffOff = True") == 1 and "gEffOff = False" in es)

    # ---- nesting examples (hand checks of the objective)
    stock = [(96, 12.50), (120, 15.75), (144, 18.90), (192, 25.60)]
    cuts = [48, 48, 48, 48]
    check("4 x 48 in (kerf 1/8): a 96 cannot hold 2 x 48 + kerf, cheapest is 2 x 120 in",
          abs(best_cost(cuts, stock, 0.125) - 2 * 15.75) < 1e-6, str(best_cost(cuts, stock, 0.125)))
    cuts2 = [47.75, 47.75, 47.75, 47.75]
    check("deck snap 48 -> 47.75: two per 96 in board, cheaper than 2 x 120 in",
          abs(best_cost(cuts2, stock, 0.125) - 2 * 12.50) < 1e-6, str(best_cost(cuts2, stock, 0.125)))
    cuts3 = [60, 60, 31, 31, 31]
    nf = min(next_fit_single(cuts3, L, 0.125) * p for L, p in stock if L >= 60)
    check("mixed lengths never cost more than the best single-length next-fit", best_cost(cuts3, stock, 0.125) <= nf + 1e-6,
          f"{best_cost(cuts3, stock, 0.125)} vs {nf}")

    # ---- load sizing hand calc (96 x 48 clear, 1000 lb, 2x6 flat deck boards on 3 stringers, SF 2, Fb 875)
    q = 1000 / (96 * 48)
    span = (48 - 5.5) / 2
    trib = 5.5 + 2.0
    m = q * trib * span ** 2 / 8
    s = 5.5 * 1.5 ** 2 / 6
    margin = (875 / 2) / (m / s)
    check("hand calc: 2x6 flat deck boards, 21.25 in span, 2 in gaps, 1000 lb -> margin > 1", margin > 1, f"{margin:.2f}")
    print()
    print("FAILS:", len(FAILS))
    return 1 if FAILS else 0


if __name__ == "__main__":
    sys.exit(main())
