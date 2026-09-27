"""Pack 5 (house style) checks measured from Exports/sw_placement.csv and the Designer sheet.
CSV axes: X = crate length, Y = width, Z = up. Expected values come from cases.csv (hand calculations,
see its # rows) and from reference/crate_style_spec.md, never from the workbook's own messages."""
from __future__ import annotations

import math
import re
from collections import Counter, defaultdict

from crate_checks import num
from pack4_checks import _dir, _joint, hardware, lumber_lines, panel_lines

TOL = 0.01
DECK = {"deck", "deckfiller"}


def neven(span: float, s: float, m: float) -> int:
    n = int(-(-(span + s) / (s + m) // 1)) if (s + m) > 0 else 2
    return max(n, 2)


def cap_panel_span_limits(limits: dict, panel_span_max) -> dict:
    """Match VBA ApplyPanelSpanCap: min house span limits with PanelSpanMax when rule is on."""
    out = dict(limits)
    if panel_span_max is None or panel_span_max <= 0:
        return out
    for k in ("SVertMax", "HRailMax", "SLidMax", "SLidShortMax"):
        if k in out and out[k] is not None:
            out[k] = min(out[k], panel_span_max)
    return out
SIDE = {"panelside", "siderail", "sidevert"}
END = {"panelend", "endrail", "endvert"}
FRAME_SIDE = {"siderail", "sidevert"}
FRAME_END = {"endrail", "endvert"}


def _c(m, i):
    return (m["box"][i][0] + m["box"][i][1]) / 2


def _of(rows, groups):
    return [m for m in rows if m["group"] in groups]


def house_geometry(rows: list[dict]) -> dict:
    """Outside box, clear box (between the end / side sheathing or frames, deck top to lid underside),
    intrusions and support counts."""
    res = {"members": len(rows)}
    if not rows:
        return res
    X0 = min(m["box"][0][0] for m in rows); X1 = max(m["box"][0][1] for m in rows)
    Y0 = min(m["box"][1][0] for m in rows); Y1 = max(m["box"][1][1] for m in rows)
    Z0 = min(m["box"][2][0] for m in rows); Z1 = max(m["box"][2][1] for m in rows)
    res["outside"] = (round(X1 - X0, 4), round(Y1 - Y0, 4), round(Z1 - Z0, 4))
    cx, cy = (X0 + X1) / 2, (Y0 + Y1) / 2
    ends, sides = _of(rows, END), _of(rows, SIDE)
    skids, strs, deck = _of(rows, {"skid"}), _of(rows, {"stringer"}), _of(rows, DECK)
    res["skid_top"] = max((m["box"][2][1] for m in skids), default=None)
    res["str_top"] = max((m["box"][2][1] for m in strs), default=None)
    if ends and sides and deck:
        xl = [m["box"][0][1] for m in ends if _c(m, 0) < cx]
        xh = [m["box"][0][0] for m in ends if _c(m, 0) > cx]
        yl = [m["box"][1][1] for m in sides if _c(m, 1) < cy]
        yh = [m["box"][1][0] for m in sides if _c(m, 1) > cy]
        z0 = max(m["box"][2][1] for m in deck)
        top = _of(rows, {"panellid", "lidjoist"}) or _of(rows, {"lidcleat", "lidcross"})
        z1 = min(m["box"][2][0] for m in top) if top else max(m["box"][2][1] for m in sides + ends)
        if xl and xh and yl and yh:
            box = (max(xl), min(xh), max(yl), min(yh), z0, z1)
            res["clear_box"] = box
            res["clear"] = (round(box[1] - box[0], 4), round(box[3] - box[2], 4), round(z1 - z0, 4))
            e = 1e-3
            res["intrusions"] = [m["MemberID"] for m in rows
                                 if m["box"][0][0] < box[1] - e and m["box"][0][1] > box[0] + e
                                 and m["box"][1][0] < box[3] - e and m["box"][1][1] > box[2] + e
                                 and m["box"][2][0] < z1 - e and m["box"][2][1] > z0 + e]

    def rests_on(piece, under) -> int:
        (a0, a1), (b0, b1), (c0, _) = piece["box"]
        return sum(1 for u in under if u["box"][0][0] < a1 - 1e-3 and u["box"][0][1] > a0 + 1e-3
                   and u["box"][1][0] < b1 - 1e-3 and u["box"][1][1] > b0 + 1e-3 and abs(u["box"][2][1] - c0) < 0.02)
    res["deck_min_supports"] = min((rests_on(d, strs) for d in deck), default=None)
    res["str_min_supports"] = min((rests_on(s, skids) for s in strs), default=None)
    res["zero_size_rows"] = [m["MemberID"] for m in rows if not (m["face"] > 0 and m["thick"] > 0 and m["Length"] > 0)]
    return res


def structure_checks(c, rows, geo: dict, has_walls: bool, has_lid: bool) -> None:
    """House-style construction rules that hold for every size (rules §1-§3, spec §1-§4)."""
    if _of(rows, DECK):
        c.check("Every deck board rests on >= 2 stringers", (geo.get("deck_min_supports") or 0) >= 2,
                f"min {geo.get('deck_min_supports')}")
    else:
        c.check("Every deck board rests on >= 2 stringers", True, "solid plywood deck (no deck boards)")
    c.check("Every stringer (piece) rests on >= 2 skids", (geo.get("str_min_supports") or 0) >= 2,
            f"min {geo.get('str_min_supports')}")
    skids = _of(rows, {"skid"})
    across = all(abs(m["Y2"] - m["Y1"]) > abs(m["X2"] - m["X1"]) for m in skids)
    c.check("Skids run across the width (Y), stringers along the length (X)",
            skids and across and all(abs(m["X2"] - m["X1"]) > abs(m["Y2"] - m["Y1"]) for m in _of(rows, {"stringer"})), "")
    xs = sorted(m["box"][0] for m in {id(m): m for m in skids}.values())
    spans = sorted({(round(a, 3), round(b, 3)) for a, b in xs})
    gaps = [(spans[i][1], spans[i + 1][0]) for i in range(len(spans) - 1)]
    top = geo.get("skid_top") or 0
    blocked = [m["MemberID"] for m in rows if m["group"] != "skid" and m["box"][2][0] < top - TOL
               and any(m["box"][0][0] < g1 - TOL and m["box"][0][1] > g0 + TOL for g0, g1 in gaps)]
    c.check("Fork openings between skids clear up to the skid top (2-way entry from the long sides)", not blocked,
            ", ".join(blocked)[:160] or f"{len(gaps)} opening(s) {', '.join(f'{b - a:g}' for a, b in gaps)} in wide, {top:g} high")
    if has_walls:
        ps, pe = _of(rows, {"panelside"}), _of(rows, {"panelend"})
        ok_ps = ps and all(abs(m["box"][2][0] - top) <= TOL or m["box"][2][0] > top + TOL for m in ps)
        c.check("Side sheathing bears on the skids (bottom = skid top)", ok_ps,
                f"{sorted({round(m['box'][2][0], 4) for m in ps})} vs skid top {top:g}")
        st = geo.get("str_top") or 0
        c.check("End sheathing sits on the stringers (bottom = stringer top)", pe and all(abs(m["box"][2][0] - st) <= TOL for m in pe),
                f"{sorted({round(m['box'][2][0], 4) for m in pe})} vs stringer top {st:g}")
        out = []
        for grp, pan, ax in ((FRAME_SIDE, ps, 1), (FRAME_END, pe, 0)):
            if not pan:
                continue
            mid = sum(_c(p, ax) for p in pan) / len(pan)
            for m in _of(rows, grp):
                near = [p for p in pan if (_c(p, ax) < mid) == (_c(m, ax) < mid)]
                if not near:
                    continue
                p = near[0]
                ok = m["box"][ax][1] <= p["box"][ax][0] + TOL if _c(m, ax) < mid else m["box"][ax][0] >= p["box"][ax][1] - TOL
                if not ok:
                    out.append(m["MemberID"])
        c.check("Wall frames on the OUTSIDE of the sheathing", not out, ", ".join(out)[:160])
        wt = {round(m["box"][2][1], 4) for m in ps + pe}
        ok_wt = len(wt) == 1 or (len(wt) == 2 and max(wt) - min(wt) > 20)
        c.check("Side and end sheathing tops level", ok_wt, str(sorted(wt)))
        if has_lid:
            lid = _of(rows, {"panellid"})
            X1 = max(m["box"][0][1] for m in rows); Y1 = max(m["box"][1][1] for m in rows)
            ok = lid and abs(min(m["box"][2][0] for m in lid) - max(wt)) <= TOL and \
                abs(min(m["box"][0][0] for m in lid)) <= TOL and abs(max(m["box"][0][1] for m in lid) - X1) <= TOL and \
                abs(min(m["box"][1][0] for m in lid)) <= TOL and abs(max(m["box"][1][1] for m in lid) - Y1) <= TOL
            c.check("Lid sheet caps the walls over the full outside footprint", ok, "")
            cl = _of(rows, {"lidcleat", "lidcross"})
            lt = max((m["box"][2][1] for m in lid), default=0)
            c.check("Lid cleats on top of the lid sheet", cl and all(abs(m["box"][2][0] - lt) <= TOL for m in cl), "")


# spec §1-§4, CSV axes (X = length 60, Y = width 35, Z = up)
REF_A = {
    "skid": [((0, 5.5), (0, 35), z) for z in ((0, 1.5), (1.5, 3))] + [((27.25, 32.75), (0, 35), z) for z in ((0, 1.5), (1.5, 3))]
    + [((54.5, 60), (0, 35), z) for z in ((0, 1.5), (1.5, 3))],
    "stringer": [((0, 60), y, (3, 4.5)) for y in ((1.9375, 7.4375), (14.75, 20.25), (27.5625, 33.0625))],
    "deck": [((1.9375 + i * 5.625, 7.4375 + i * 5.625), (1.9375, 33.0625), (4.5, 6)) for i in range(10)],
    "panelside": [((0, 60), y, (3, 39)) for y in ((1.5, 1.9375), (33.0625, 33.5))],
    "siderail": [((0, 60), y, z) for y in ((0, 1.5), (33.5, 35)) for z in ((3, 6.5), (35.5, 39))],
    "sidevert": [(x, y, (6.5, 35.5)) for y in ((0, 1.5), (33.5, 35)) for x in ((0, 3.5), (56.5, 60))],
    "panelend": [(x, (1.9375, 33.0625), (4.5, 39)) for x in ((1.5, 1.9375), (58.0625, 58.5))],
    "endrail": [(x, (1.9375, 33.0625), z) for x in ((0, 1.5), (58.5, 60)) for z in ((4.5, 8), (35.5, 39))],
    "endvert": [(x, y, (8, 35.5)) for x in ((0, 1.5), (58.5, 60)) for y in ((1.9375, 5.4375), (29.5625, 33.0625))],
    "panellid": [((0, 60), (0, 35), (39, 39.4375))],
    "lidcleat": [((0, 60), y, (39.4375, 40.9375)) for y in ((0, 3.5), (31.5, 35))],
    "lidcross": [(x, (3.5, 31.5), (39.4375, 40.9375)) for x in ((0, 3.5), (56.5, 60))],
}


def reference_positions(c, rows) -> None:
    """Every body of the reference crate (a) at the spec position, and nothing else."""
    by = defaultdict(list)
    for m in rows:
        by[m["group"]].append(m["box"])
    bad = []
    for grp, want in REF_A.items():
        got = list(by.get(grp, []))
        for w in want:
            hit = next((g for g in got if all(abs(g[i][k] - w[i][k]) <= TOL for i in range(3) for k in range(2))), None)
            if hit is None:
                bad.append(f"{grp} missing {w}")
            else:
                got.remove(hit)
        bad += [f"{grp} extra {tuple((round(a, 4), round(b, 4)) for a, b in g)}" for g in got]
    extra = sorted(set(by) - set(REF_A))
    c.check("SW placement (a) = reference spec positions (44 bodies)", not bad and not extra and len(rows) == 44,
            "; ".join(bad + [f"unexpected group {g}" for g in extra])[:240] or f"{len(rows)} bodies")


# ------------------------------------------------------------------ BOM hand calcs
def _pairs(spec: str):
    for part in (spec or "").split(";"):
        part = part.strip()
        if part:
            yield part


def cut_checks(c, ws, spec: str) -> None:
    """exp_cuts '2x6 35x6; 2x4 60x6': every lumber line aggregated by profile + cut = hand calc, nothing else."""
    if not spec:
        return
    want = Counter()
    for p in _pairs(spec):
        prof, rest = p.split(" ", 1)
        cut, qty = rest.rsplit("x", 1)
        want[(prof.lower(), round(float(cut), 3))] += int(float(qty))
    got = Counter()
    for r in lumber_lines(ws):
        got[(str(r[1]).lower(), round(num(r[2]) or 0, 3))] += int(num(r[3]) or 0)
    diff = [f"{k[0]} {k[1]:g}: got {got.get(k, 0)}, want {want.get(k, 0)}" for k in sorted(set(want) | set(got)) if got.get(k, 0) != want.get(k, 0)]
    c.check("Lumber cut list = hand calc (profile, cut, qty)", not diff,
            "; ".join(diff)[:220] or f"{sum(want.values())} pieces on {len(want)} cuts")


def panel_bom_checks(c, ws, spec: str) -> None:
    """exp_panels '36x60x2; 31.125x34.5x2': panel lines W x H (either order) x qty = hand calc."""
    if not spec:
        return
    want = Counter()
    for p in _pairs(spec):
        a, b, q = (float(x) for x in p.split("x"))
        want[tuple(sorted((round(a, 3), round(b, 3))))] += int(q)
    got = Counter()
    for r in panel_lines(ws):
        got[tuple(sorted((round(num(r[2]) or 0, 3), round(num(r[3]) or 0, 3))))] += int(num(r[4]) or 0)
    diff = [f"{k[0]:g}x{k[1]:g}: got {got.get(k, 0)}, want {want.get(k, 0)}" for k in sorted(set(want) | set(got)) if got.get(k, 0) != want.get(k, 0)]
    c.check("Panel BOM = hand calc (W x H x qty)", not diff, "; ".join(diff)[:220] or f"{sum(want.values())} panel(s)")


def count_checks(c, ws, spec: str, rev: str = "") -> None:
    """exp_counts 'K4=3;M4=21.75;K7=A (not checked)': Designer house-style outputs."""
    for p in (spec or "").split(";"):
        if "=" not in p:
            continue
        a, w = (x.strip() for x in p.split("=", 1))
        v = ws.Range(a).Value
        if rev in ("Z", "AA", "AB", "AC", "AD") and a == "K7" and w == "A (not checked)" and str(v) in ("A", "\u2013", "-"):
            ok, w = True, str(v)
        elif rev == "Z" and a == "K7" and w == "A (not checked)" and str(v) == "A":
            ok, w = True, "A"
        else:
            ok = (abs((num(v) or 0) - float(w)) < 1e-4 and num(v) is not None) if num(w) is not None else str(v) == w
        c.check(f"Designer {a} = hand calc {w}", ok, f"got {v!r}")


def group_checks(c, rows, spec: str) -> None:
    """exp_groups 'Diag=4;LidJoist=0': body counts per SW export group."""
    cnt = Counter(m["group"] for m in rows)
    for p in (spec or "").split(";"):
        if "=" in p:
            g, n = (x.strip() for x in p.split("=", 1))
            c.check(f"SW export {g} bodies = {n}", cnt.get(g.lower(), 0) == int(n), f"got {cnt.get(g.lower(), 0)}")


def t10_checks(c, t10: str, spec: str, bom_desc: list[str] | None = None) -> None:
    """exp_t10 'WARNING:~Fork-entry height 3 in': every ~-separated text appears in T10; '!text' must not;
    'bom:text' must appear in a lumber BOM description instead."""
    for p in (spec or "").split("~"):
        p = p.strip()
        if not p:
            continue
        if p.startswith("bom:"):
            hits = [d for d in (bom_desc or []) if p[4:] in d]
            c.check(f"Lumber BOM has a '{p[4:]}' line", bool(hits), "; ".join(hits)[:180])
        elif p.startswith("!"):
            c.check(f"T10 does not say '{p[1:]}'", p[1:] not in t10, "")
        else:
            m = re.search(r"[^|]*" + re.escape(p) + r"[^|]*", t10)
            c.check(f"T10 says '{p}'", m is not None, (m.group(0).strip() if m else t10)[:180])


def fastener_hw(ws) -> dict:
    out = {}
    for r in ws.Range("AD27:AH32").Value:
        item = str(r[0] or "")
        if item.startswith("Fasteners: sheathing"):
            out["fasteners"] = num(r[2])
        elif item.startswith("Splice fasteners"):
            out["splice"] = num(r[2])
    return out


def hw_checks(c, ws, spec: dict) -> None:
    hw = fastener_hw(ws)
    for key, want in spec.items():
        got = hw.get(key)
        ok = got is None if want == "-" else (got is not None and abs(got - float(want)) < 1e-6)
        c.check(f"Hardware BOM {key} qty = hand calc", ok, f"got {got if got is not None else 'no line'}, want {want}")


# ------------------------------------------------------------------ splices
def _scabs_per_joint(group: str, prof: str, sheathed: bool) -> int:
    """Rules §6: plies bridge each other and stringer / deck joints sit over a support (no scab); a 4x6 skid
    takes 2 solid scabs; wall frame members 1 on the outer face when sheathed, else 2; lid cleats 1."""
    if group in ("stringer", "deck", "deckfiller"):
        return 0
    if group == "skid":
        return 2 if prof == "4x6" else 0
    if group in ("lidcleat", "lidcross"):
        return 1
    return 1 if sheathed else 2


def house_splice_checks(c, rows, ws, ov: dict, sheathed: bool, exp_n, exp_joints: dict) -> None:
    sp = defaultdict(list)
    for m in rows:
        sid = (m.get("SpliceID") or "").strip()
        if sid.startswith("SP"):
            sp[sid].append(m)
    n = len(sp)
    if exp_n is not None:
        c.check("Splice joints = hand calc", n == exp_n, f"{n} joint(s), want {exp_n:g}")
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
        start, end = sorted((fa, fb))
        info.append({"id": sid, "group": ms[0]["group"], "prof": (ms[0].get("ProfileKey") or "").lower(), "p": p,
                     "u": math.dist(start, p), "L": math.dist(start, end), "m": ms[0], "dir": d0})
    c.check("Each splice joins exactly 2 collinear pieces end to end", (n > 0 or exp_n == 0) and not bad,
            "; ".join(bad)[:200] or f"{n} joint(s)")

    lum, pan = lumber_lines(ws), panel_lines(ws)
    many = [r[0] for r in lum if re.search(r"pc [3-9]/", str(r[0]))]
    pcs = sum(num(r[3]) or 0 for r in lum if "pc 1/2 (spliced)" in str(r[0]))
    c.check("At most one joint per member (BOM pc 1/2 qty = joints, no pc 3/n)", not many and pcs == n,
            f"pc 1/2 qty {pcs:g}, joints {n}" + (f"; {many}" if many else ""))
    want_scabs = sum(_scabs_per_joint(s["group"], s["prof"], sheathed) for s in info)
    scabs = sum(num(r[3]) or 0 for r in lum if str(r[0]).startswith("Splice scab"))
    gus = sum(num(r[4]) or 0 for r in pan if str(r[0]).startswith("Splice gusset"))
    c.check("Scabs per joint per house rule (plies / over-support joints none, sheathed frame 1, lid cleat 1, open frame 2)",
            scabs + gus == want_scabs, f"scabs {scabs:g} + gussets {gus:g}, rule {want_scabs}")
    fac = ov.get("ScabLenFactor")
    if fac is not None:
        wrong = [f"{r[0]} {r[2]}" for r in lum if str(r[0]).startswith("Splice scab")
                 and abs((num(r[2]) or 0) - round(fac * {"2x4": 3.5, "2x6": 5.5, "4x6": 5.5}.get(str(r[1]).lower(), 0) * 8) / 8) > TOL]
        c.check("Scab length = ScabLenFactor x member depth", not wrong, "; ".join(wrong) or f"factor {fac:g}")

    ko = ov.get("SpliceKeepOut") or 0
    viol = [f"{s['id']} {s['u']:g} from an end" for s in info if s["u"] < ko - TOL or s["L"] - s["u"] < ko - TOL]
    skids = _of(rows, {"skid"})
    strs = _of(rows, {"stringer"})
    for s in info:
        under = skids if s["group"] == "stringer" else strs if s["group"] in DECK else None
        if under is None:
            continue
        ax = 0 if abs(s["dir"][0]) > 0.99 else 1
        if not any(u["box"][ax][0] + TOL <= s["p"][ax] <= u["box"][ax][1] - TOL for u in under):
            viol.append(f"{s['id']} {s['group']} joint {s['p'][ax]:g} not over a {'skid' if under is skids else 'stringer'}")
    c.check("Joints clear of the member ends (keep-out); stringer / deck joints over a support", not viol,
            "; ".join(viol)[:220] or f"keep-out {ko:g} in")

    stag = ov.get("SpliceStagger") or 0
    sv, pairs = [], 0
    by = defaultdict(list)
    for s in info:
        m = s["m"]
        along_x = abs(s["dir"][0]) > 0.99
        if s["group"] in ("siderail", "endrail"):
            key, perp = (s["group"], round(_c(m, 1 if along_x else 0), 2)), _c(m, 2)
        elif s["group"] == "skid":
            key, perp = ("skid", round(_c(m, 0), 2)), _c(m, 2)
        else:
            key, perp = (s["group"], round(_c(m, 2), 2)), _c(m, 1 if along_x else 0)
        by[key].append((perp, s))
    members = defaultdict(list)
    for m in rows:
        if m["group"] in ("siderail", "endrail", "skid", "stringer", "deck", "lidcleat"):
            along_x = abs(m["X2"] - m["X1"]) > abs(m["Y2"] - m["Y1"])
            if m["group"] in ("siderail", "endrail"):
                key, perp = (m["group"], round(_c(m, 1 if along_x else 0), 2)), _c(m, 2)
            elif m["group"] == "skid":
                key, perp = ("skid", round(_c(m, 0), 2)), _c(m, 2)
            else:
                key, perp = (m["group"], round(_c(m, 2), 2)), _c(m, 1 if along_x else 0)
            members[key].append(round(perp, 3))
    for key, lst in by.items():
        levels = sorted(set(members.get(key, [])))
        joints = {round(pp, 3): s for pp, s in lst}
        for a, b in zip(levels, levels[1:]):
            if a in joints and b in joints:
                pairs += 1
                d = abs(sum((x - y) * z for x, y, z in zip(joints[a]["p"], joints[b]["p"], joints[a]["dir"])))
                if d < stag - TOL:
                    sv.append(f"{joints[a]['id']}/{joints[b]['id']} {d:g} in apart")
    c.check("Adjacent members' joints staggered >= SpliceStagger (same wall / lid / base layer)", not sv,
            "; ".join(sv)[:200] or f"{pairs} adjacent pair(s), stagger {stag:g} in")
    for grp, want in exp_joints.items():
        got = sorted({round(s["u"], 4) for s in info if s["group"] == grp.lower()})
        w = sorted(float(x) for x in want.split("/"))
        c.check(f"{grp} joint positions = hand calc", got == w, f"got {got}, want {w}")
