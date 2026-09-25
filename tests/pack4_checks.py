"""Pack 4 checks measured from Exports/sw_placement.csv and the Designer sheet: wall sheathing lap and ground
clearance, fork openings, splices (count, pieces, keep-outs, stagger, scabs), laminated skids, hardware BOM.
Expected values come from cases.csv (hand calculations) and from the test-only shop values of the case,
never from the workbook's own warning text."""
from __future__ import annotations

import math
import re
from collections import defaultdict

from crate_checks import LEGACY_F, num

TOL = 0.01
BASE_KEYS = {"stringer", "topdeck", "bottomdeck", "bottomend"}


def _zmin(m):
    return m["box"][2][0]


def _dir(m):
    d = (m["X2"] - m["X1"], m["Y2"] - m["Y1"], m["Z2"] - m["Z1"])
    ln = math.sqrt(sum(x * x for x in d)) or 1.0
    return tuple(x / ln for x in d)


def _along_x(m) -> bool:
    return abs(m["X2"] - m["X1"]) > abs(m["Y2"] - m["Y1"])


def panel_line(ws, prefix: str):
    for r in ws.Range("O13:T42").Value:
        if str(r[0] or "").startswith(prefix):
            return num(r[2]), num(r[3]), num(r[4])
    return None


def lumber_lines(ws):
    return [r for r in ws.Range("B13:F42").Value if r[0] not in (None, "")]


def panel_lines(ws):
    return [r for r in ws.Range("O13:T42").Value if r[0] not in (None, "")]


def hardware(ws) -> dict:
    """{'nails': qty or None, 'splice': qty or None} from the Designer hardware BOM AD27:AH32."""
    out = {}
    for r in ws.Range("AD27:AH32").Value:
        item = str(r[0] or "")
        if item.startswith("Nails"):
            q = num(r[2])
            out["nails"] = (out.get("nails") or 0) + q if q is not None else out.get("nails")
            out.setdefault("nails_rows", 0)
            out["nails_rows"] += 1
        elif item.startswith("Splice fasteners"):
            out["splice"] = num(r[2])
    return out


# ------------------------------------------------------------------ wall sheathing
def sheathing_checks(c, rows, ws, ov: dict, exp_walls: dict) -> None:
    walls = [m for m in rows if m["group"] == "panelwall"]
    skids = [m for m in rows if m["group"] == "stringer"]
    heads = [m for m in rows if m["group"] == "bottomend"]
    if not walls or not skids:
        return
    long_thin = "Y" if _along_x(skids[0]) else "X"
    long_w = [w for w in walls if w["axis"] == long_thin]
    short_w = [w for w in walls if w["axis"] != long_thin]
    sk_bot, sk_top = min(m["box"][2][0] for m in skids), max(m["box"][2][1] for m in skids)
    hd_bot = min(m["box"][2][0] for m in heads) if heads else sk_top
    hd_top = max(m["box"][2][1] for m in heads) if heads else sk_top
    gc = ov.get("GroundClear")
    if gc is None:
        exp_long = sk_bot if sk_bot > 1e-6 else sk_top
        exp_short = hd_bot
    else:
        exp_long = min(max(sk_bot, gc), sk_top)
        exp_short = min(max(hd_bot, gc), hd_top)
    got_long = sorted({round(_zmin(w), 3) for w in long_w})
    got_short = sorted({round(_zmin(w), 3) for w in short_w})
    c.check("Long-side sheathing bottom = skid bottom (raised to ground clearance, never to the ground)",
            got_long and all(abs(z - exp_long) <= TOL for z in got_long),
            f"wall bottom z {got_long}, skids z {sk_bot:g}-{sk_top:g}, GroundClear {gc if gc is not None else 'blank'} -> expect {exp_long:g}")
    c.check("End sheathing bottom flush with end-header bottom", got_short and all(abs(z - exp_short) <= TOL for z in got_short),
            f"wall bottom z {got_short}, end header bottom {hd_bot:g} -> expect {exp_short:g}")
    floor = gc if gc is not None else 1e-6
    c.check("No sheathing below the ground clearance", all(_zmin(w) >= floor - TOL for w in walls),
            f"lowest wall z {min(_zmin(w) for w in walls):g} vs {'GroundClear ' + format(gc, 'g') if gc is not None else 'ground 0'}")

    ys = sorted(((m["box"][1] if _along_x(m) else m["box"][0]) for m in skids))
    gaps = [(ys[i][1], ys[i + 1][0]) for i in range(len(ys) - 1) if ys[i + 1][0] - ys[i][1] > TOL]
    blocked = []
    for w in short_w:
        span = w["box"][1] if long_thin == "Y" else w["box"][0]
        for g0, g1 in gaps:
            if span[0] < g1 - TOL and span[1] > g0 + TOL and _zmin(w) < sk_top - TOL:
                blocked.append(f"{w['MemberID']} z {_zmin(w):g} over gap {g0:g}-{g1:g}")
    c.check("No sheathing across the fork openings", not blocked,
            "; ".join(blocked) if blocked else f"{len(gaps) * len(short_w)} opening(s) clear below z {sk_top:g}")

    for key, prefix in (("side", "Side wall"), ("end", "End wall")):
        if key in exp_walls:
            want = tuple(float(x) for x in exp_walls[key].split("x"))
            got = panel_line(ws, prefix)
            c.check(f"{prefix} panel W x H = hand calc", got is not None and all(abs(a - b) <= TOL for a, b in zip(got[:2], want)),
                    f"got {got[0]:g} x {got[1]:g}" if got else "no line", )


def hardware_checks(c, ws, exp_hw: dict) -> None:
    if not exp_hw:
        return
    hw = hardware(ws)
    for key, want in exp_hw.items():
        got = hw.get(key)
        if want == "-":
            ok = got is None
        else:
            ok = got is not None and abs(got - float(want)) < 1e-6
        c.check(f"Hardware BOM {key} qty = hand calc", ok, f"got {got if got is not None else 'blank'}, want {want}")


# ------------------------------------------------------------------ splices
def _members(rows, prefix: str):
    by_id = defaultdict(list)
    for m in rows:
        sid = (m.get("SpliceID") or "").strip()
        if sid.startswith(prefix):
            by_id[sid].append(m)
    return by_id


def _joint(a, b):
    ends_a = [(a["X1"], a["Y1"], a["Z1"]), (a["X2"], a["Y2"], a["Z2"])]
    ends_b = [(b["X1"], b["Y1"], b["Z1"]), (b["X2"], b["Y2"], b["Z2"])]
    for pa in ends_a:
        for pb in ends_b:
            if max(abs(x - y) for x, y in zip(pa, pb)) <= TOL:
                far_a = ends_a[1] if pa == ends_a[0] else ends_a[0]
                far_b = ends_b[1] if pb == ends_b[0] else ends_b[0]
                return pa, far_a, far_b
    return None


def splice_checks(c, rows, ws, geo: dict, ov: dict, exp_n, exp_joints: dict) -> None:
    sp = _members(rows, "SP")
    n = len(sp)
    if exp_n is not None:
        c.check("Splice count = hand calc", n == exp_n, f"{n} splice(s), want {exp_n:g}")
    bad, info = [], []
    for sid, ms in sorted(sp.items(), key=lambda kv: int(kv[0][2:])):
        if len(ms) != 2 or ms[0]["group"] != ms[1]["group"]:
            bad.append(f"{sid}: {len(ms)} piece(s)")
            continue
        j = _joint(ms[0], ms[1])
        d0, d1 = _dir(ms[0]), _dir(ms[1])
        if j is None or abs(abs(sum(x * y for x, y in zip(d0, d1))) - 1) > 1e-6:
            bad.append(f"{sid}: pieces not end to end in line")
            continue
        p, fa, fb = j
        start, end = (fa, fb) if sum(x * y for x, y in zip(fa, d0)) <= sum(x * y for x, y in zip(fb, d0)) else (fb, fa)
        L = math.dist(start, end)
        u = math.dist(start, p)
        info.append({"id": sid, "group": ms[0]["group"], "p": p, "start": start, "end": end, "L": L, "u": u,
                     "dir": _dir(ms[0]), "prof": (ms[0].get("ProfileKey") or "").lower()})
    c.check("Each splice joins exactly 2 collinear pieces end to end", (n > 0 or exp_n == 0) and not bad,
            "; ".join(bad)[:200] if bad else f"{n} splice(s)")

    lum, pan = lumber_lines(ws), panel_lines(ws)
    many = [r[0] for r in lum if re.search(r"pc [3-9]/", str(r[0]))]
    pcs = sum(num(r[3]) or 0 for r in lum if "pc 1/2 (spliced)" in str(r[0]))
    c.check("At most one splice per member (BOM pc 1/2 qty = splices, no pc 3/n)", not many and pcs == n,
            f"pc 1/2 qty {pcs:g}, splices {n}" + (f"; {many}" if many else ""))
    scabs = sum(num(r[3]) or 0 for r in lum if str(r[0]).startswith("Splice scab"))
    gus = sum(num(r[4]) or 0 for r in pan if str(r[0]).startswith("Splice gusset"))
    c.check("2 scabs / gussets per splice (both faces)", scabs + gus == 2 * n, f"scabs {scabs:g} + gussets {gus:g}, splices {n}")
    fac = ov.get("ScabLenFactor")
    if fac is not None:
        wrong = [f"{r[0]} {r[2]}" for r in lum if str(r[0]).startswith("Splice scab")
                 and abs((num(r[2]) or 0) - round(fac * LEGACY_F.get(str(r[1]).lower(), 0) * 8) / 8) > TOL]
        c.check("Scab length = ScabLenFactor x member depth", not wrong, "; ".join(wrong) if wrong else f"factor {fac:g}")

    ko = ov.get("SpliceKeepOut") or 0
    lift = ov.get("LiftPoints")
    X0 = min(m["box"][0][0] for m in rows); X1 = max(m["box"][0][1] for m in rows)
    Y0 = min(m["box"][1][0] for m in rows); Y1 = max(m["box"][1][1] for m in rows)
    long_x = (X1 - X0) >= (Y1 - Y0)
    gap = ov.get("_gap", 0)
    cb = geo.get("clear_box")
    skids = sorted((m["box"][1] if _along_x(m) else m["box"][0]) for m in rows if m["group"] == "stringer")
    forks = [(skids[i][1], skids[i + 1][0]) for i in range(len(skids) - 1)]
    viol = []
    for s in info:
        d = s["dir"]
        if s["u"] < ko - TOL or s["L"] - s["u"] < ko - TOL:
            viol.append(f"{s['id']} {s['u']:g} in from an end")
        horiz = abs(d[2]) < 1e-6
        ax_x = horiz and abs(d[0]) > 0.99
        ax_y = horiz and abs(d[1]) > 0.99
        coord = s["p"][0] if ax_x else s["p"][1] if ax_y else None
        pts = []
        if s["group"] in BASE_KEYS and cb and coord is not None:
            pts += [cb[0] + gap, cb[1] - gap] if ax_x else [cb[2] + gap, cb[3] - gap]
        if lift is not None and coord is not None and (ax_x == long_x) and (ax_x or ax_y):
            o0, o1 = (X0, X1) if ax_x else (Y0, Y1)
            pts += [o0 + lift, o1 - lift]
        for q in pts:
            if abs(coord - q) < ko - TOL:
                viol.append(f"{s['id']} joint {coord:g} within {ko:g} of load/lift point {q:g}")
        if s["group"] in BASE_KEYS and coord is not None and (ax_x != long_x):
            for g0, g1 in forks:
                if g0 - ko + TOL < coord < g1 + ko - TOL:
                    viol.append(f"{s['id']} joint {coord:g} in fork opening {g0:g}-{g1:g} (+{ko:g})")
    c.check("Splice joints clear of keep-outs (ends, load points, lift points, fork openings)", not viol,
            "; ".join(viol)[:220] if viol else f"keep-out {ko:g} in")

    stag = ov.get("SpliceStagger") or 0
    sv, pairs = [], 0
    layers = defaultdict(list)
    for m in rows:
        if m["group"] in ("panelwall", "panellid", "panelfloor"):
            continue
        d = _dir(m)
        mid = tuple((a + b) / 2 for a, b in zip((m["X1"], m["Y1"], m["Z1"]), (m["X2"], m["Y2"], m["Z2"])))
        key = (m["group"], tuple(round(abs(x), 3) for x in d), round(mid[2], 2) if abs(d[2]) < 1e-6 else None)
        layers[key].append(m)
    joints = {s["id"]: s for s in info}
    for key, ms in layers.items():
        d = _dir(ms[0])
        perp = (lambda m: (m["Y1"] if abs(d[0]) > abs(d[1]) else m["X1"]))
        seq = []
        for m in sorted(ms, key=perp):
            sid = (m.get("SpliceID") or "")
            tag = sid if sid.startswith("SP") else m["MemberID"]
            if not seq or seq[-1] != tag:
                seq.append(tag)
        for a, b in zip(seq, seq[1:]):
            if a in joints and b in joints:
                pairs += 1
                dd = abs(sum((x - y) * z for x, y, z in zip(joints[a]["p"], joints[b]["p"], joints[a]["dir"])))
                if dd < stag - TOL:
                    sv.append(f"{a}/{b} {dd:g} in apart")
    c.check("Adjacent splices staggered >= SpliceStagger", not sv, "; ".join(sv)[:200] if sv else f"{pairs} adjacent pair(s), stagger {stag:g} in")

    for grp, want in exp_joints.items():
        got = sorted({round(s["u"], 3) for s in info if s["group"] == grp.lower()})
        w = sorted(float(x) for x in want.split("/"))
        c.check(f"{grp} joint positions = hand calc", got == w, f"got {got}, want {w}")


def lam_checks(c, rows, ov: dict, exp_lam: str) -> None:
    lam = _members(rows, "LAM")
    c.check("Laminated skids in the 3D export", bool(lam), f"{len(lam)} skid(s)")
    stag, ko = ov.get("SpliceStagger") or 0, ov.get("SpliceKeepOut") or 0
    bad, lens = [], set()
    for sid, ms in lam.items():
        L0 = min(min(m["X1"], m["X2"]) for m in ms); L1 = max(max(m["X1"], m["X2"]) for m in ms)
        layers = defaultdict(list)
        for m in ms:
            layers[round(m["Y1"], 3)].append(m)
            lens.add(round(m["Length"], 3))
        prev = None
        for y in sorted(layers):
            segs = sorted((min(m["X1"], m["X2"]), max(m["X1"], m["X2"])) for m in layers[y])
            if abs(segs[0][0] - L0) > TOL or abs(segs[-1][1] - L1) > TOL or any(abs(a[1] - b[0]) > TOL for a, b in zip(segs, segs[1:])):
                bad.append(f"{sid} layer y={y}: pieces do not run end to end")
            jts = [s[1] for s in segs[:-1]]
            if any(j - L0 < ko - TOL or L1 - j < ko - TOL for j in jts):
                bad.append(f"{sid} layer y={y}: joint within {ko:g} of the skid end")
            if prev is not None and any(abs(a - b) < stag - TOL for a in jts for b in prev):
                bad.append(f"{sid} layer y={y}: joint closer than {stag:g} to the next layer's")
            prev = jts
    c.check("Laminated layers full length, joints staggered and clear of the ends", lam and not bad, "; ".join(bad)[:200])
    if exp_lam:
        want = sorted(float(x) for x in exp_lam.split(","))
        c.check("Laminated piece lengths = hand calc", sorted(lens) == want, f"got {sorted(lens)}, want {want}")
