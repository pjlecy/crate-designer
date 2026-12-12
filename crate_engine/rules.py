"""Design rules 1-4 ported from DesignRules.bas and Manufacture.bas."""
from __future__ import annotations

import math

from .catalog import allowed_stock_lengths, ceil_t, max_stock_len, n_even, num_txt, sheet_size, MAX_STOCK_LEN
from .models import CrateGeom, JobSpec, LumberBomLine, Member, RuleResult, ShopConfig, StockCatalog
from .validation import weight_input, weight_needs_attention


def apply_panel_span_cap(g: CrateGeom, config: ShopConfig) -> tuple[float, bool, tuple[float, float, float, float]]:
    """Cap lid span limits when PanelSpanMax > 0. Returns (panel_span, rule_off, orig_house_limits)."""
    orig = (g.s_vert, g.h_rail, g.s_lid, g.s_lid_short)
    p = config.panel_span_max
    if config.design_rules_on and p is not None and p > 0:
        if g.has_lid:
            g.s_lid = min(g.s_lid, p)
            g.s_lid_short = min(g.s_lid_short, p)
        return p, False, orig
    return 0.0, True, orig


def _wall_pieces(nv: int, nr: int, diag: bool, studs_through: bool = False) -> int:
    if nr >= 2:
        p = (2 + nv + (nv - 1) * max(0, nr - 2)) if studs_through else (nr + nv * (nr - 1))
    else:
        p = nv + nr
    if diag and nv > 1 and nr > 1:
        p += (nv - 1) * (nr - 1)
    return p


def _lid_pieces(nll: int, nlx: int) -> int:
    return (nll + nlx * (nll - 1)) if nll > 1 else (nll + nlx)


def _bay_of(span: float, n: int, m: float) -> float:
    if n < 2:
        return span
    return max(0.0, (span - n * m) / (n - 1))


def _ctr_of(span: float, n: int, m: float) -> float:
    return span if n < 2 else (span - m) / (n - 1)


def _wall_lineal(L: float, H: float, m: float, nv: int, nr: int) -> float:
    return nr * L + nv * (H - nr * m)


def _wall_fits(orient: str, L: float, H: float, m: float, nv: int, nr: int, sl: float, ss: float) -> bool:
    a, b = (sl, ss) if orient == "H" else (ss, sl)
    return (L <= a + 0.0001 or (nv >= 3 and _ctr_of(L, nv, m) + m / 2.0 <= a + 0.0001)) and (
        H <= b + 0.0001 or (nr >= 3 and _ctr_of(H, nr, m) + m / 2.0 <= b + 0.0001)
    )


def _sheet_pcs(orient: str, L: float, H: float, sl: float, ss: float) -> int:
    a, b = (sl, ss) if orient == "H" else (ss, sl)
    return int(-math.floor(-(L / a - 1e-6))) * int(-math.floor(-(H / b - 1e-6)))


def _choose_wall(
    L: float,
    H: float,
    m: float,
    nv0: int,
    nr0: int,
    p: float,
    sl: float,
    ss: float,
    dg: bool,
    lp: float = 0.0,
    smart: bool = False,
    use_studs_through: bool = False,
) -> tuple[int, int, str, str]:
    if lp <= 0:
        lp = L
    bw = _bay_of(L, nv0, m)
    bh = _bay_of(H, nr0, m)
    if bw <= p + 1e-6 and bh <= p + 1e-6:
        return nv0, nr0, "", ""
    if bw <= p + 1e-6 and _wall_fits("H", lp, H, m, nv0, nr0, sl, ss):
        return nv0, nr0, "H", ""
    if bh <= p + 1e-6 and _wall_fits("V", lp, H, m, nv0, nr0, sl, ss):
        return nv0, nr0, "V", ""
    if smart:
        if bh <= 0.625 * p + 1e-6 and _wall_fits("H", lp, H, m, nv0, nr0, sl, ss):
            return nv0, nr0, "H", ""
        if bw <= 0.625 * p + 1e-6 and _wall_fits("V", lp, H, m, nv0, nr0, sl, ss):
            return nv0, nr0, "V", ""

    av = max(nv0, n_even(L, p, m))
    ar = nr0
    while not _wall_fits("H", lp, H, m, av, ar, sl, ss) and ar < 60:
        ar += 1
    oka = _wall_fits("H", lp, H, m, av, ar, sl, ss)

    br = max(nr0, n_even(H, p, m))
    bv = nv0
    while not _wall_fits("V", lp, H, m, bv, br, sl, ss) and bv < 60:
        bv += 1
    okb = _wall_fits("V", lp, H, m, bv, br, sl, ss)

    if oka and okb:
        pa = _wall_pieces(av, ar, dg, studs_through=(use_studs_through and ar >= 3)) + _sheet_pcs("H", lp, H, sl, ss)
        pb = _wall_pieces(bv, br, dg, studs_through=(use_studs_through and br >= 3)) + _sheet_pcs("V", lp, H, sl, ss)
        if pa != pb:
            use_a = pa < pb
        elif smart and use_studs_through and ar != br:
            use_a = ar < br
        else:
            use_a = _wall_lineal(L, H, m, av, ar) <= _wall_lineal(L, H, m, bv, br) + 0.0001
    elif oka or okb:
        use_a = oka
    else:
        return av, br, "", "both directions capped (no sheet layout fits either fix)"

    nv, nr, orient = (av, ar, "H") if use_a else (bv, br, "V")
    how = ""
    if nv > nv0:
        how = f"+{nv - nv0} vertical" + ("" if nv - nv0 == 1 else "s")
    if nr > nr0:
        if how:
            how += " "
        how += f"+{nr - nr0} rail" + ("" if nr - nr0 == 1 else "s")
    return nv, nr, orient, how


def apply_wall_span_rule(
    g: CrateGeom,
    panel_span: float,
    rule_off: bool,
    catalog: StockCatalog,
    smart: bool = False,
    use_studs_through: bool = False,
) -> None:
    g.wall_orient_side = ""
    g.wall_orient_end = ""
    g.wall_how_side = ""
    g.wall_how_end = ""
    if rule_off or g.pallet_only or not g.has_walls or panel_span <= 0:
        return
    _, sl, ss = sheet_size(g.wall_mat, catalog)
    dg = g.diag or g.diag_forced
    nv, nr, o, h = _choose_wall(
        g.od_l, g.h_side, g.m_f, g.n_vs, g.n_rs, panel_span, sl, ss, dg,
        smart=smart, use_studs_through=use_studs_through,
    )
    g.n_vs, g.n_rs, g.wall_orient_side, g.wall_how_side = nv, nr, o, h
    ew = g.w
    if g.cut_q > 0:
        ew = g.cut_q * math.floor(g.w / g.cut_q + 1e-6)
    nv, nr, o, h = _choose_wall(
        g.w, g.h_end, g.m_f, g.n_ve, g.n_re, panel_span, sl, ss, dg, ew,
        smart=smart, use_studs_through=use_studs_through,
    )
    g.n_ve, g.n_re, g.wall_orient_end, g.wall_how_end = nv, nr, o, h


def refine_diag_bays(g: CrateGeom, catalog: StockCatalog, smart: bool = False) -> None:
    """Keep diagonal brace bays within effective truss angles (>= 32 deg) and tighten open-frame spans."""
    if not smart or g.pallet_only or not (g.diag or g.diag_forced):
        return

    if g.diag_forced:
        sv_open = min(g.s_vert, 36.0)
        g.n_vs = max(g.n_vs, n_even(g.od_l, sv_open, g.m_f))
        g.n_ve = max(g.n_ve, n_even(g.w, sv_open, g.m_f))

    _, sl, ss = sheet_size(g.wall_mat, catalog) if g.has_walls else (False, 96.0, 48.0)
    min_tan = math.tan(math.radians(32.0))

    def widen_verticals(span: float, height: float, nv: int, nr: int, orient: str, lp: float) -> int:
        bh = _bay_of(height, nr, g.m_f)
        if bh <= 0:
            return nv
        cur = nv
        bw = _bay_of(span, cur, g.m_f)
        while bw > bh / min_tan + 0.01 and bw > 16.0 and cur < 24:
            cand = cur + 1
            if g.has_walls and orient and not _wall_fits(orient, lp, height, g.m_f, cand, nr, sl, ss):
                break
            cur = cand
            bw = _bay_of(span, cur, g.m_f)
        return cur

    g.n_vs = widen_verticals(g.od_l, g.h_side, g.n_vs, g.n_rs, g.wall_orient_side, g.od_l)
    ew = (g.cut_q * math.floor(g.w / g.cut_q + 1e-6)) if g.cut_q > 0 else g.w
    g.n_ve = widen_verticals(g.w, g.h_end, g.n_ve, g.n_re, g.wall_orient_end, ew)


def _orient_txt(o: str) -> str:
    if o == "H":
        return "OSB strong axis (long sheet direction) horizontal, across the verticals"
    if o == "V":
        return "OSB strong axis (long sheet direction) vertical, across the rails"
    return "either sheet direction"


def _wall_how_txt(how: str, o: str) -> str:
    if how:
        return f"{how} each ({_orient_txt(o)})"
    if o:
        return f"no extra members ({_orient_txt(o)})"
    return "no extra members"


def _largest_bay(span: float, s: float, m: float) -> float:
    n = n_even(span, s, m)
    if n < 2:
        return span
    return max(0.0, (span - m) / (n - 1) - m)


def evaluate_rule1(
    g: CrateGeom,
    panel_span: float,
    rule_off: bool,
    orig_limits: tuple[float, float, float, float],
    res: RuleResult,
) -> None:
    if rule_off:
        res.cleats_stat = "off"
        res.cleats_det = ""
        return
    orig_sv, orig_hr, orig_sl, orig_ss = orig_limits
    cap_vs = g.n_vs if (g.has_walls and not g.pallet_only) else 0
    cap_rs = g.n_rs if (g.has_walls and not g.pallet_only) else 0
    cap_ve = g.n_ve if (g.has_walls and not g.pallet_only) else 0
    cap_re = g.n_re if (g.has_walls and not g.pallet_only) else 0
    cap_ll = g.n_ll if g.has_lid else 0
    cap_lx = g.n_lx if g.has_lid else 0

    base_vs = n_even(g.od_l, orig_sv, g.m_f) if (g.has_walls and not g.pallet_only) else 0
    base_rs = n_even(g.h_side, orig_hr, g.m_f) if (g.has_walls and not g.pallet_only) else 0
    base_ve = n_even(g.w, orig_sv, g.m_f) if (g.has_walls and not g.pallet_only) else 0
    base_re = n_even(g.h_end, orig_hr, g.m_f) if (g.has_walls and not g.pallet_only) else 0
    base_ll = n_even(g.od_w, orig_ss, g.m_l) if g.has_lid else 0
    base_lx = n_even(g.od_l, orig_sl, g.m_l) if g.has_lid else 0

    l_l0 = l_w0 = l_l1 = l_w1 = 0.0
    sh0 = sv0 = eh0 = ev0 = sh1 = sv1 = eh1 = ev1 = 0.0
    if g.has_walls:
        sh0 = _largest_bay(g.od_l, orig_sv, g.m_f)
        sv0 = _largest_bay(g.h_side, orig_hr, g.m_f)
        eh0 = _largest_bay(g.w, orig_sv, g.m_f)
        ev0 = _largest_bay(g.h_end, orig_hr, g.m_f)
        sh1 = _bay_of(g.od_l, cap_vs, g.m_f)
        sv1 = _bay_of(g.h_side, cap_rs, g.m_f)
        eh1 = _bay_of(g.w, cap_ve, g.m_f)
        ev1 = _bay_of(g.h_end, cap_re, g.m_f)
    if g.has_lid:
        l_l0 = _largest_bay(g.od_l, orig_sl, g.m_l)
        l_w0 = _largest_bay(g.od_w, orig_ss, g.m_l)
        l_l1 = _bay_of(g.od_l, cap_lx, g.m_l)
        l_w1 = _bay_of(g.od_w, cap_ll, g.m_l)

    def _wall_bay_txt(sh: float, sv: float, eh: float, ev: float) -> str:
        if abs(sh - eh) < 0.01 and abs(sv - ev) < 0.01:
            return f"walls {num_txt(sh)} x {num_txt(sv)} in"
        return f"walls side {num_txt(sh)} x {num_txt(sv)} / end {num_txt(eh)} x {num_txt(ev)} in"

    bay_parts0 = []
    bay_parts1 = []
    if g.has_walls:
        bay_parts0.append(_wall_bay_txt(sh0, sv0, eh0, ev0))
        bay_parts1.append(_wall_bay_txt(sh1, sv1, eh1, ev1))
    if g.has_lid:
        bay_parts0.append(f"lid {num_txt(l_l0)} x {num_txt(l_w0)} in")
        bay_parts1.append(f"lid {num_txt(l_l1)} x {num_txt(l_w1)} in")
    bay_txt = (
        f" (largest bays without rule 1: {', '.join(bay_parts0)}; "
        f"with rule 1: {', '.join(bay_parts1)}; max {num_txt(panel_span)} in)"
    )

    add_n = 0
    add_p = 0
    parts = ""
    dg = g.diag or g.diag_forced
    if g.has_walls:
        add_n += 2 * (cap_vs - base_vs) + 2 * (cap_rs - base_rs) + 2 * (cap_ve - base_ve) + 2 * (cap_re - base_re)
        add_p += 2 * (
            _wall_pieces(cap_vs, cap_rs, dg, g.studs_through) - _wall_pieces(base_vs, base_rs, dg, g.studs_through)
        ) + 2 * (
            _wall_pieces(cap_ve, cap_re, dg, g.studs_through) - _wall_pieces(base_ve, base_re, dg, g.studs_through)
        )
        parts = f"side walls {_wall_how_txt(g.wall_how_side, g.wall_orient_side)}, end walls {_wall_how_txt(g.wall_how_end, g.wall_orient_end)}"
    if g.has_lid:
        add_n += (cap_ll - base_ll) + (cap_lx - base_lx)
        add_p += _lid_pieces(cap_ll, cap_lx) - _lid_pieces(base_ll, base_lx)
        if parts:
            parts += ", "
        parts += f"lid +{cap_ll - base_ll} long +{cap_lx - base_lx} cross cleats"

    max_bay_in = 0.0
    if g.has_walls:
        max_bay_in = max(
            max_bay_in,
            min(_bay_of(g.od_l, cap_vs, g.m_f), _bay_of(g.h_side, cap_rs, g.m_f)),
            min(_bay_of(g.w, cap_ve, g.m_f), _bay_of(g.h_end, cap_re, g.m_f)),
        )
    if g.has_lid:
        max_bay_in = max(max_bay_in, min(_bay_of(g.od_l, cap_lx, g.m_l), _bay_of(g.od_w, cap_ll, g.m_l)))

    if add_n <= 0 or add_p <= 0:
        res.cleats_stat = "OK"
        res.cleats_det = f"no extra members needed (max bay {num_txt(max_bay_in)} in, limit {num_txt(panel_span)} in)"
    else:
        res.cleats_stat = f"OK, +{add_p} pcs"
        wall_rule_txt = (
            "top and bottom rails run through, verticals run full height between them, mid-rails are cut between verticals"
            if g.studs_through
            else "rails run through the full frame length, verticals are cut between the rails"
        )
        full_parts = (
            f"{parts} = {add_n} more frame / cleat lines, +{add_p} pieces "
            "(a wall gets extra verticals OR rails only where a bay's short side is over the limit, "
            f"whichever needs fewer pieces / lineal feet; {wall_rule_txt}; "
            "lid cross cleats are cut between the long cleats)"
        )
        res.cleats_det = full_parts + bay_txt
        g.add_note(f"Rule 1 panel span: {full_parts}{bay_txt}")


def _opening_center(g: CrateGeom, idx0: int) -> float:
    return g.skid_x[idx0] + g.s_f + g.fork_gap / 2.0


def _fork_spread_pair(g: CrateGeom) -> tuple[int, int]:
    n_gap = g.n_skid - 1
    i_best, j_best = 0, n_gap - 1
    best = 1e30
    for i in range(n_gap):
        for j in range(i + 1, n_gap):
            ci = _opening_center(g, i)
            cj = _opening_center(g, j)
            diff = abs((ci + cj) / 2.0 - g.od_l / 2.0)
            if diff < best - 0.001 or (diff < best + 0.001 and abs(i - j) < abs(i_best - j_best)):
                best = diff
                i_best, j_best = i, j
    return i_best, j_best


def evaluate_rule2(g: CrateGeom, config: ShopConfig, res: RuleResult) -> None:
    res.fork_stat = "OK"
    res.fork_det = ""
    fork_h = config.fork_h_min
    tine_w = config.fork_tine_w
    tine_clr = config.fork_tine_clear or 0.0
    spread_max = config.fork_spread_max
    four_over = config.four_way_over if config.four_way_over is not None else 72.0

    reasons: list[str] = []
    if fork_h is not None and fork_h > 0:
        if g.h_skid < fork_h - 0.001:
            reasons.append(f"opening height {num_txt(g.h_skid)} in below fork_h_min {num_txt(fork_h)} in")
            g.add_warn(
                f"Fork-entry height {num_txt(g.h_skid)} in ({g.skid_build} skid) is below the minimum "
                f"fork-entry height {num_txt(fork_h)} in"
            )
        if g.four_way and g.open_d < fork_h - 0.001:
            reasons.append(f"4-way openings {num_txt(g.open_d)} in high")
            g.add_warn(
                f"4-way end-entry openings are {num_txt(g.open_d)} in high, below fork_h_min {num_txt(fork_h)} in"
            )

    need_w = (tine_w + tine_clr) if (tine_w is not None and tine_w > 0) else 0.0
    if need_w > 0 and g.fork_gap < need_w - 0.001:
        reasons.append(f"gap {num_txt(g.fork_gap)} in < tine {num_txt(need_w)} in")
        g.add_warn(
            f"Fork gap {num_txt(g.fork_gap)} in is less than fork tine width + clearance {num_txt(need_w)} in"
        )

    det = ""
    if spread_max is not None and spread_max > 0 and g.n_skid == 2:
        s_min = (2.0 * tine_w + tine_clr) if (tine_w is not None and tine_w > 0) else 0.0
        s_max = g.fork_gap
        usable = min(s_max, spread_max)
        if s_min > usable + 0.001:
            det = (
                f"opening {num_txt(g.fork_gap)} x {num_txt(g.h_skid)}; no tine setting fits "
                f"(needs {num_txt(s_min)} in outside, openings / forklift allow {num_txt(usable)} in)"
            )
        else:
            det = (
                f"opening {num_txt(g.fork_gap)} x {num_txt(g.h_skid)}; set tines "
                f"{num_txt(s_min)}-{num_txt(usable)} in outside"
            )
        if s_min > spread_max + 0.001:
            reasons.append(f"spread {num_txt(s_min)} in > max {num_txt(spread_max)} in")
            g.add_warn(
                f"Fork spread needs at least {num_txt(s_min)} in outside, over ForkSpreadMax {num_txt(spread_max)} in"
            )
    elif spread_max is not None and spread_max > 0 and g.n_skid > 2:
        i1, i2 = _fork_spread_pair(g)
        inner1 = g.skid_x[i1 + 1]
        inner2 = g.skid_x[i2] + g.s_f
        outer1 = g.skid_x[i1] + g.s_f
        outer2 = g.skid_x[i2 + 1]
        s_min = inner2 - inner1
        if tine_w is not None and tine_w > 0:
            s_min += 2.0 * tine_w
        s_max = outer2 - outer1
        usable = min(s_max, spread_max)
        if s_min > usable + 0.001:
            det = (
                f"opening {num_txt(g.fork_gap)} x {num_txt(g.h_skid)}; no tine setting fits "
                f"(needs {num_txt(s_min)} in outside, openings / forklift allow {num_txt(usable)} in)"
            )
        else:
            det = (
                f"opening {num_txt(g.fork_gap)} x {num_txt(g.h_skid)}; set tines "
                f"{num_txt(s_min)}-{num_txt(usable)} in outside"
            )
        if s_min > spread_max + 0.001:
            reasons.append(f"spread {num_txt(s_min)} in > max {num_txt(spread_max)} in")
            g.add_warn(
                f"Fork spread needs at least {num_txt(s_min)} in outside, over ForkSpreadMax {num_txt(spread_max)} in"
            )
    else:
        det = f"opening {num_txt(g.fork_gap)} x {num_txt(g.h_skid)}"

    if g.n_skid > 1:
        act_pitch = (g.od_l - g.s_f) / (g.n_skid - 1)
        if act_pitch <= g.p_skid + 0.01:
            det += f"; skid spacing within PSkidMax {num_txt(g.p_skid)} in by construction"
        else:
            det += f"; load-sized skid spacing {num_txt(act_pitch)} in (PSkidMax {num_txt(g.p_skid)} in)"

    if not g.four_way and (g.od_l > four_over + 0.001 or g.od_w > four_over + 0.001):
        g.add_note(
            f"4-way entry suggested: outside {num_txt(g.od_l)} x {num_txt(g.od_w)} in exceeds "
            f"{num_txt(four_over)} in (FourWayOver)"
        )
        if not reasons:
            res.fork_stat = "OK, 4-way suggested"

    g.add_note("Chamfer skid ends about 45 deg x 1 in for fork entry and dragging (shop default - confirm)")
    if reasons:
        res.fork_stat = "needs attention"
        res.fork_det = "; ".join(reasons) + (f"; {det}" if det else "")
    else:
        res.fork_det = det


def _member_volume_ft3(members: list[Member]) -> float:
    return sum((m.face_in * m.thick_in * (m.cut_in / 12.0)) / 144.0 for m in members)


def _sheath_area_ft2(g: CrateGeom) -> float:
    a = 0.0
    if g.has_walls:
        a += 2.0 * g.od_l * g.h_side + 2.0 * g.w * g.h_end
    if g.has_lid:
        a += g.od_l * g.od_w
    return a / 144.0


def _stack_beam_stress(g: CrateGeom, q: float) -> tuple[float, str]:
    candidates: list[tuple[float, str]] = []
    if g.has_lid and g.n_lx >= 2:
        trib = g.od_l / g.n_lx
        s_mod = g.m_l * g.t_cleat * g.t_cleat / 6.0
        if s_mod > 0:
            candidates.append(((q * trib * g.w * g.w / 8.0) / s_mod, "lid cross cleats"))
    if g.has_lid and g.n_ll >= 2:
        trib = g.od_w / g.n_ll
        s_mod = g.m_l * g.t_cleat * g.t_cleat / 6.0
        if s_mod > 0:
            candidates.append(((q * trib * g.l * g.l / 8.0) / s_mod, "lid long cleats"))
    if g.stack and g.n_j >= 2:
        trib = g.l / g.n_j
        s_mod = 1.5 * 3.5 * 3.5 / 6.0
        if s_mod > 0:
            candidates.append(((q * trib * g.w * g.w / 8.0) / s_mod, "stack joists"))
    candidates = [(st, fam) for st, fam in candidates if st > 0]
    if not candidates:
        return 0.0, ""
    return min(candidates, key=lambda x: x[0])


def finish_design_rules(
    g: CrateGeom, job: JobSpec, config: ShopConfig, members: list[Member], res: RuleResult
) -> None:
    if not config.design_rules_on:
        return
    res.stack_stat = "OK"
    res.stack_det = ""
    tip_bad = False

    wt_set, wt_lb, wt_cls = weight_input(job.product_weight_lb)
    if not g.pallet_only:
        tip_max = config.tip_ratio_max if (config.tip_ratio_max and config.tip_ratio_max > 0) else 1.5
        narrow = min(g.od_l, g.od_w)
        if narrow > 0:
            ratio = g.od_h / narrow
            if ratio > tip_max + 0.001:
                tip_bad = True
                res.stack_stat = "needs attention"
                res.stack_det = (
                    f"tip-over ratio {num_txt(ratio)} (H {num_txt(g.od_h)} / base {num_txt(narrow)}, "
                    f"max {num_txt(tip_max)})"
                )
                g.add_warn(
                    f"tip-over risk: height {num_txt(g.od_h)} is {num_txt(ratio)} x the narrow base "
                    f"{num_txt(narrow)} (max {num_txt(tip_max)}) - widen the base / add outriggers / brace in transit"
                )
            else:
                res.stack_det = f"tip-over ratio {num_txt(ratio)} OK (max {num_txt(tip_max)})"

    dns = (job.do_not_stack or config.do_not_stack or "").strip().upper()
    if dns in ("YES", "Y"):
        if not tip_bad:
            res.stack_stat = "Do not stack"
        res.stack_det = (res.stack_det + "; " if res.stack_det else "") + "Do not stack flag set - no stack check"
        g.add_note("Mark crate DO NOT STACK")
    elif not wt_set:
        g.add_note("stackable: unknown (no weight)")
        if res.stack_stat == "OK":
            res.stack_stat = "Tip OK; stack not checked"
        res.stack_det = (res.stack_det + "; " if res.stack_det else "") + "stackable: unknown (no weight)"
    elif weight_needs_attention(wt_cls):
        res.stack_stat = "needs attention"
        res.stack_det = (
            (res.stack_det + "; " if res.stack_det else "")
            + f"{wt_cls}: enter actual weight or engineer the lid"
        )
        g.add_warn("over 1,500 lb: enter the actual weight or engineer the lid")
    elif not g.has_lid:
        g.add_note("no lid - not stackable")
        if res.stack_stat == "OK":
            res.stack_stat = "N/A (pallet only)" if g.pallet_only else "Tip OK; no lid"
        res.stack_det = (res.stack_det + "; " if res.stack_det else "") + "no lid - not stackable"
    else:
        lid_fb = config.lid_fb if (config.lid_fb and config.lid_fb > 0) else 875.0
        pcf = config.lumber_pcf if (config.lumber_pcf and config.lumber_pcf > 0) else 35.0
        psf = config.sheath_psf if (config.sheath_psf and config.sheath_psf > 0) else 1.4
        tare = _member_volume_ft3(members) * pcf + _sheath_area_ft2(g) * psf
        total_p = wt_lb + tare
        q = total_p / (g.od_l * g.od_w)
        stress, fam = _stack_beam_stress(g, q)
        res.stack_det = (
            (res.stack_det + "; " if res.stack_det else "")
            + f"model: {fam} as simple beams under uniform load - confirm; stress {num_txt(stress)} psi "
            f"vs {num_txt(lid_fb)} psi; load {num_txt(total_p)} lb (tare {num_txt(tare)} lb)"
        )
        if stress > lid_fb + 0.001:
            res.stack_stat = "needs attention"
            g.add_warn(
                f"lid not rated to stack an identical crate ({num_txt(stress)} psi > {num_txt(lid_fb)}): "
                "set Stackable lid (AH48) Yes, heavier cleats, or Do not stack"
            )
        elif res.stack_stat == "OK":
            res.stack_stat = "tip OK, stack OK"

    if wt_set:
        res.weight_line = f"weight {num_txt(wt_lb)} lb" + (f" ({wt_cls})" if wt_cls else "")
    else:
        res.weight_line = "weight unknown \u2013 house style assumed"


def evaluate_cut_rules(
    g: CrateGeom,
    bom_lines: list[LumberBomLine],
    members: list[Member],
    catalog: StockCatalog,
    res: RuleResult,
    config: ShopConfig | None = None,
) -> None:
    allow_lens = allowed_stock_lengths(config)
    unique_keys: set[str] = set()
    short_seen: set[str] = set()
    short_txts: list[str] = []
    n_short = 0
    over_txts: list[str] = []
    n_over = 0

    for line in bom_lines:
        if line.qty > 0 and line.profile:
            k = f"{line.profile.lower()}|{line.cut_in:.4f}"
            unique_keys.add(k)
            if g.cut_min > 0 and line.cut_in < g.cut_min - 1e-6:
                n_short += line.qty
                if k not in short_seen:
                    short_seen.add(k)
                    short_txts.append(f"{line.desc} {num_txt(line.cut_in)} in")
            ls = max_stock_len(line.profile, catalog, nest_stock_lens=allow_lens) or MAX_STOCK_LEN
            if line.cut_in > ls + 0.0001:
                n_over += line.qty
                over_txts.append(f"{line.desc} {num_txt(line.cut_in)} in (longest {line.profile} {num_txt(ls)} in)")

    spliced_map: dict[str, str] = {}
    n_spl = 0
    for m in members:
        ls = max_stock_len(m.profile, catalog, nest_stock_lens=allow_lens) or MAX_STOCK_LEN
        if m.cut_in > ls + 0.0001:
            n_spl += 1
            k = f"{m.desc} {m.profile}"
            if k not in spliced_map:
                spliced_map[k] = num_txt(m.cut_in)

    res.unique_cuts = len(unique_keys)
    if n_short > 0:
        g.add_warn(
            f"Rule 4: {n_short} lumber cut(s) under {num_txt(g.cut_min)} in (CutMinLen): "
            + ", ".join(short_txts)
            + " - hard to cut and nail safely; check the layout"
        )
    if n_over > 0:
        g.add_warn(f"Rule 4: {n_over} lumber cut(s) longer than the longest stock: " + ", ".join(over_txts))
    if n_spl > 0:
        spl_str = ", ".join(f"{k} {v} in" for k, v in spliced_map.items())
        g.add_note(f"Rule 4: {n_spl} member(s) longer than the longest stock are spliced ({spl_str})")

    res.cuts_stat = "needs attention" if (n_short > 0 or n_over > 0) else "OK"
    res.cuts_det = (
        f"{res.unique_cuts} unique cut lengths"
        + (f"; cuts on {num_txt(g.cut_q)} in" if g.cut_q > 0 else "; rounding off")
        + (f"; under {num_txt(g.cut_min)} in: {n_short}" if g.cut_min > 0 else "; min length off")
        + f"; over stock: {n_over}"
        + (f" ({n_spl} spliced)" if n_spl > 0 else "")
    )
    if g.runners:
        res.fork_det = (
            (res.fork_det + "; " if res.fork_det else "")
            + "1x4 runners below the skids: forks enter above them, opening height unchanged"
        )
