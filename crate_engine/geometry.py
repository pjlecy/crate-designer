"""House-style geometry computation and member/panel generation ported from HouseStyle.bas."""
from __future__ import annotations

import math

from .catalog import (
    EPS,
    JOIST_PROF,
    RUNNER_PROF,
    RUNNER_T,
    RUNNER_W,
    apply_wall_frame,
    ceil_q,
    ceil_t,
    floor_q,
    floor_t,
    load_options,
    lum_t,
    lum_w,
    n_even,
    num1,
    num_txt,
    option_value,
    sheath_thick,
    sheet_size,
    yes_text,
)
from .load_sizing import load_size_apply_counts, load_size_choose, snap_deck_length
from .models import CrateGeom, JobSpec, Member, Notch, Panel, RuleResult, ShopConfig, StockCatalog
from .rules import apply_panel_span_cap, apply_wall_span_rule, evaluate_rule1, evaluate_rule2, refine_diag_bays
from .validation import weight_input

MIN_BLOCK = 3.5
MIN_ABOVE_NOTCH = 2.0
TIER_B_SKID = 3.5
MAX_UNBRACED_STR = 5.5


def _load_house_inputs(g: CrateGeom, job: JobSpec, config: ShopConfig, catalog: StockCatalog) -> None:
    load_options(g, job, config, catalog)
    g.fork_h_min = config.fork_h_min or 0.0
    g.fork_h_set = g.fork_h_min > 0
    g.fork_gap_min = config.fork_gap_min or 0.0
    g.fork_gap_set = g.fork_gap_min > 0
    g.p_skid = config.p_skid_max or 0.0
    g.s_str = config.s_str_max or 0.0
    g.s_vert = config.s_vert_max or 0.0
    g.h_rail = config.h_rail_max or 0.0
    g.s_lid = config.s_lid_max or 0.0
    g.s_lid_short = config.s_lid_short_max or 0.0
    g.g_min = config.deck_gap_min if config.deck_gap_min is not None else 0.0
    g.g_max = config.deck_gap_max or 0.0
    g.g_max_set = g.g_max > 0
    g.deck_fit = max(0.0, config.deck_fit)
    g.diag = yes_text(job.diagonal_bracing or config.diag_bracing)
    g.stack = yes_text(job.stackable_lid or config.stack_lid)
    g.joist_sp = config.lid_joist_max_sp or 0.0
    g.joist_sp_set = g.joist_sp > 0
    g.weight_set, g.weight, g.weight_cls = weight_input(job.product_weight_lb)
    g.runners = option_value(g, "opt_Runners", job.opt_runners) == "Yes"
    g.runner_mid = config.runner_mid_over or 0.0
    cq = config.cut_round or 0.0
    g.cut_q = cq if (0.0625 - EPS <= cq <= 2.0 + EPS) else 0.0
    g.cut_min = config.cut_min_len or 0.0


def _round_clear_to_cuts(g: CrateGeom, smart: bool = False) -> None:
    q = g.cut_q
    l0, w0, h0 = g.l, g.w, g.h
    g.l = ceil_q(g.l + 2.0 * g.bo, q) - 2.0 * g.bo
    g.w = ceil_q(g.w + 2.0 * g.bo, q) - 2.0 * g.bo
    if not g.pallet_only:
        jd = lum_w(JOIST_PROF) if (g.stack and g.has_lid) else 0.0
        ledger_h = lum_w("2x4") if (smart and g.stack and g.has_lid) else 0.0
        hs = g.t_str + g.t_deck + g.h + ledger_h + jd
        g.h = g.h + ceil_q(hs, q) - hs
    if abs(g.l - l0) > EPS or abs(g.w - w0) > EPS or abs(g.h - h0) > EPS:
        g.add_note(
            f"Cut rounding (CutRound = {num_txt(q)} in): clear inside grown from "
            f"{num_txt(l0)} x {num_txt(w0)} x {num_txt(h0)} to {num_txt(g.l)} x {num_txt(g.w)} x {num_txt(g.h)} "
            f"in so the outside size and wall heights land on {num_txt(q)} in"
        )


def _plan_seams(a0: float, a1: float, max_len: float, centers: list[float]) -> tuple[bool, list[float]]:
    seams: list[float] = []
    st = a0
    while a1 - st > max_len + 0.0001:
        best = None
        for ck in centers:
            if ck > st + 0.0001 and ck - st <= max_len + 0.0001 and ck < a1 - 0.0001:
                best = ck
        if best is None or len(seams) >= 20:
            return False, []
        seams.append(best)
        st = best
    return True, seams


def _plan_panel(
    a0: float,
    a1: float,
    b0: float,
    b1: float,
    sl: float,
    ss: float,
    ca: list[float],
    cb: list[float],
    orient: str = "",
) -> tuple[bool, list[float], list[float], bool]:
    ok1, s1 = _plan_seams(a0, a1, sl, ca)
    t1: list[float] = []
    if ok1:
        ok1, t1 = _plan_seams(b0, b1, ss, cb)
    ok2, s2 = _plan_seams(a0, a1, ss, ca)
    t2: list[float] = []
    if ok2:
        ok2, t2 = _plan_seams(b0, b1, sl, cb)

    if not ok1 and not ok2:
        return False, [a0, a1], [b0, b1], True

    if ok1 and ok2:
        use_first = (len(s1) + 1) * (len(t1) + 1) <= (len(s2) + 1) * (len(t2) + 1)
    else:
        use_first = ok1

    if orient == "H" and ok1:
        use_first = True
    if orient == "V" and ok2:
        use_first = False
    orient_ok = (orient == "" or (orient == "H") == use_first)
    sa, tb = (s1, t1) if use_first else (s2, t2)
    return True, [a0, *sa, a1], [b0, *tb, b1], orient_ok


def _even_out(p: list[float], f: list[float], a0: float, a1: float) -> None:
    n = len(p)
    if n < 2:
        return
    bay = (a1 - a0 - sum(f)) / (n - 1)
    p[0] = a0
    for i in range(1, n):
        p[i] = p[i - 1] + f[i - 1] + bay


def _snap_seam(c: float, a0: float, tol: float, q: float) -> float:
    if tol < 0:
        return c
    best = c
    best_d = 1e99
    base_k = int(math.floor((c - a0) / 24.0))
    for k in range(base_k - 1, base_k + 3):
        t = a0 + k * 24.0
        if k > 0 and abs(t - c) <= tol + EPS and abs(t - c) < best_d:
            best = t
            best_d = abs(t - c)
    if best_d < 1e98:
        return best
    t = a0 + q * round((c - a0) / q)
    if abs(t - c) <= tol + EPS:
        return t
    return c


def _mfg_wall(
    g: CrateGeom,
    pa: list[float],
    fa: list[float],
    a0: float,
    a1: float,
    s0: float,
    pb: list[float],
    fb: list[float],
    b0: float,
    b1: float,
    u: list[float],
    v: list[float],
    sl: float,
    ss: float,
    over: bool,
    nm: str,
) -> None:
    if len(pa) < 2 or len(pb) < 2:
        return
    q = g.cut_q
    oa = list(pa)
    ob = list(pb)
    ou = list(u)
    ov = list(v)
    _even_out(pa, fa, a0, a1)
    _even_out(pb, fb, b0, b1)

    for k in range(1, len(u) - 1):
        for i in range(1, len(pa) - 1):
            if abs(oa[i] + fa[i] / 2.0 - ou[k]) < 1e-6:
                u[k] = _snap_seam(pa[i] + fa[i] / 2.0, s0, fa[i] / 2.0 - 0.75, q)
    for k in range(1, len(v) - 1):
        for i in range(1, len(pb) - 1):
            if abs(ob[i] + fb[i] / 2.0 - ov[k]) < 1e-6:
                v[k] = _snap_seam(pb[i] + fb[i] / 2.0, b0, fb[i] / 2.0 - 0.75, q)

    ok = True
    if not over:
        for a in range(1, len(u)):
            for b in range(1, len(v)):
                du = u[a] - u[a - 1]
                dv = v[b] - v[b - 1]
                if not ((du <= sl + 0.0001 and dv <= ss + 0.0001) or (du <= ss + 0.0001 and dv <= sl + 0.0001)):
                    ok = False
                if du <= 0 or dv <= 0:
                    ok = False
    if not ok:
        pa[:] = oa
        pb[:] = ob
        u[:] = ou
        v[:] = ov
        g.add_note(
            f"Equal-length framing: the {nm} keeps its planned spacing "
            "(even spacing would push a sheathing piece past the sheet)"
        )


def _plan_deck_filler(g: CrateGeom) -> None:
    g.has_filler = False
    g.filler_w = 0.0
    if not g.g_max_set or g.deck_gap <= g.g_max + EPS:
        return
    span_w = g.w if g.no_stringers else g.l
    arr = g.deck_y if g.no_stringers else g.deck_x
    where = "mid-width" if g.no_stringers else "mid-length"
    k = g.n_deck // 2
    big_gap = span_w - g.n_deck * g.d_f - (g.n_deck - 2) * g.g_min
    if big_gap - 2.0 * g.g_min < 0.25 - EPS:
        g.add_warn(
            f"Deck gap {num_txt(g.deck_gap)} in is over the maximum deck gap {num_txt(g.g_max)} in, "
            "but a filler would be under 1/4 in wide - no filler board"
        )
        return
    for idx in range(g.n_deck):
        i = idx + 1
        if i <= k:
            arr[idx] = g.bo + (i - 1) * (g.d_f + g.g_min)
        else:
            arr[idx] = g.bo + span_w - (g.n_deck - i + 1) * g.d_f - (g.n_deck - i) * g.g_min
    g.has_filler = True
    g.filler_w = round(big_gap - 2.0 * g.g_min, 4)
    g.filler_x = arr[k - 1] + g.d_f + g.g_min
    g.deck_gap = g.g_min
    orig_gap = (span_w - g.n_deck * g.d_f) / (g.n_deck - 1)
    g.add_note(
        f"Deck gap would be {num_txt(orig_gap)} in (over the maximum deck gap {num_txt(g.g_max)}): "
        f"gaps set to the minimum deck gap {num_txt(g.g_min)} with one {g.deck_prof} ripped to "
        f"{num_txt(g.filler_w)} in at {where}"
    )


def _plan_deck_ply(g: CrateGeom, catalog: StockCatalog) -> None:
    g.has_filler = False
    g.filler_w = 0.0
    g.n_blk = 0
    g.blk_x = []
    g.blk_y = []
    g.deck_over = False
    y1 = g.deck_y0 + g.deck_len
    g.deck_u = [g.bo, g.bo + g.l]
    g.deck_v = [g.deck_y0, y1]

    stocked, sl, ss = sheet_size(g.deck_mat, catalog)
    if not stocked:
        g.add_note(f"No active {g.deck_mat} sheet on Stock Sheets: deck checked against 96 x 48")

    if g.no_stringers:
        cb_x = [g.skid_x[i] + g.s_f / 2.0 for i in range(g.n_skid)]
        x0 = g.bo
        x1 = g.bo + g.l
        ny1 = ceil_t(g.deck_len / ss)
        ok1, s1 = _plan_seams(x0, x1, sl, cb_x)
        ok1 = (ny1 <= 20) and ok1

        ny2 = ceil_t(g.deck_len / sl)
        ok2, s2 = _plan_seams(x0, x1, ss, cb_x)
        ok2 = (ny2 <= 20) and ok2

        if not ok1 and not ok2:
            g.deck_over = True
            g.deck_pieces = 1
            g.add_warn(
                f"Plywood deck {num_txt(g.l)} x {num_txt(g.deck_len)}: no layout of the {num_txt(ss)} x {num_txt(sl)} "
                f"{g.deck_mat} sheet puts its seams along Y on a skid centre line - seam unsupported: "
                "lower max skid pitch or use deck boards (deck flagged OVER STOCK SIZE)"
            )
            return

        if ok1 and ok2:
            use_first = ny1 * (len(s1) + 1) <= ny2 * (len(s2) + 1)
        else:
            use_first = ok1

        if use_first:
            ny, b, tu = ny1, ss, s1
        else:
            ny, b, tu = ny2, sl, s2

        g.deck_u = [x0, *tu, x1]
        g.deck_v = [g.deck_y0 + k * b for k in range(ny)] + [y1]
        g.blk_y = [g.deck_v[k] for k in range(1, ny)]
        g.n_blk = len(g.blk_y)
        g.deck_pieces = (len(g.deck_u) - 1) * (len(g.deck_v) - 1)
        if g.deck_pieces > 1:
            msg = f"Plywood deck on skids: {g.deck_pieces} {g.deck_mat} pieces"
            if len(tu) > 0:
                msg += ", seams along Y on skid centre lines"
            if g.n_blk > 0:
                msg += f", {g.n_blk} seam(s) across the skids on 2x4 flat blocking"
            g.add_note(msg)
        return

    cb = [g.str_y[i] + g.st_f / 2.0 for i in range(g.n_str)]

    n1 = ceil_t(g.l / sl)
    ok1, t1 = _plan_seams(g.deck_y0, y1, ss, cb)
    ok1 = (n1 <= 20) and ok1

    n2 = ceil_t(g.l / ss)
    ok2, t2 = _plan_seams(g.deck_y0, y1, sl, cb)
    ok2 = (n2 <= 20) and ok2

    if not ok1 and not ok2:
        g.deck_over = True
        g.deck_pieces = 1
        g.add_warn(
            f"Plywood deck {num_txt(g.l)} x {num_txt(g.deck_len)}: no layout of the {num_txt(ss)} x {num_txt(sl)} "
            f"{g.deck_mat} sheet puts its seams along X on a stringer centre line - seam unsupported: "
            "lower the max stringer spacing or use deck boards (deck flagged OVER STOCK SIZE)"
        )
        return

    if ok1 and ok2:
        use_first = n1 * (len(t1) + 1) <= n2 * (len(t2) + 1)
    else:
        use_first = ok1

    if use_first:
        a, n, tv = sl, n1, t1
    else:
        a, n, tv = ss, n2, t2

    g.deck_u = [g.bo + k * a for k in range(n)] + [g.bo + g.l]
    g.deck_v = [g.deck_y0, *tv, y1]
    g.blk_x = [g.deck_u[k] for k in range(1, n)]
    g.n_blk = len(g.blk_x)
    g.deck_pieces = (len(g.deck_u) - 1) * (len(g.deck_v) - 1)
    if g.deck_pieces > 1:
        msg = f"Plywood deck: {g.deck_pieces} {g.deck_mat} pieces"
        if len(tv) > 0:
            msg += ", seams along X on stringer centre lines"
        if g.n_blk > 0:
            msg += f", {g.n_blk} seam(s) across the stringers on {g.str_prof} blocking between the stringers"
        g.add_note(msg)
    if g.str_on_edge and g.deck_pieces > 1:
        g.add_note(
            f"Plywood deck seams bear on {num_txt(g.st_f)} in on-edge {g.str_prof} (half each side): consider a nailer"
        )


def _plan_lid_joists(g: CrateGeom) -> None:
    g.n_j = 0
    g.j_x = []
    if not g.stack:
        return
    span = g.l - g.t_joist
    if g.joist_sp_set:
        g.n_j = min(60, max(2, ceil_t(span / g.joist_sp) + 1))
    else:
        g.n_j = 2
        g.add_warn("Stackable lid: joist spacing (AH49) is blank - joists at the two ends only; enter the joist spacing")
    g.j_x = [g.bo + i * span / (g.n_j - 1) for i in range(g.n_j)]
    ledger_note = (
        f"; {g.ledger_prof} on-edge interior bearing ledgers add {num_txt(g.ledger_h)} in"
        if g.ledger_h > 0
        else ""
    )
    g.add_note(
        f"Stackable lid: {g.n_j} {JOIST_PROF} joists on edge under the sheet add {num_txt(g.joist_d)} in to the wall height{ledger_note}"
    )


def _panels_fit(u: list[float], v: list[float], sl: float, ss: float) -> bool:
    for a in range(1, len(u)):
        du = u[a] - u[a - 1]
        if du <= 0:
            return False
        for b in range(1, len(v)):
            dv = v[b] - v[b - 1]
            if dv <= 0:
                return False
            if not ((du <= sl + 0.0001 and dv <= ss + 0.0001) or (du <= ss + 0.0001 and dv <= sl + 0.0001)):
                return False
    return True


def _auto_stagger_corner_seams(g: CrateGeom) -> None:
    """Shift conflicting end-wall horizontal panel seams away from side-wall seams at corners."""
    if not g.has_walls or len(g.side_v) <= 2 or len(g.end_v) <= 2 or g.n_re <= 2:
        return
    q = g.cut_q if g.cut_q > 0 else 0.25
    min_bay = max(g.cut_min or 0.0, 6.0)
    max_bay = max(g.h_rail, 29.0) + 0.01
    shifted_msgs: list[str] = []

    for k in range(1, len(g.end_v) - 1):
        ev = g.end_v[k]
        conflicts = [sv for sv in g.side_v[1:-1] if abs(sv - ev) < g.m_f - EPS]
        if not conflicts:
            continue
        r_idx = min(range(1, g.n_re - 1), key=lambda i: abs((g.re_z[i] + g.re_f[i] / 2.0) - ev))
        if abs((g.re_z[r_idx] + g.re_f[r_idx] / 2.0) - ev) > 0.25:
            continue

        sv_ref = min(conflicts, key=lambda sv: abs(sv - ev))
        sgn = 1.0 if ev >= sv_ref else -1.0
        steps: list[float] = []
        max_steps = int(round(12.0 / q))
        for step_i in range(1, max_steps + 1):
            steps.append(sgn * step_i * q)
        for step_i in range(1, max_steps + 1):
            steps.append(-sgn * step_i * q)

        old_z = g.re_z[r_idx]
        old_ev = g.end_v[k]
        for delta in steps:
            new_ev = old_ev + delta
            if any(abs(sv - new_ev) < g.m_f - EPS for sv in g.side_v[1:-1]):
                continue
            new_z = old_z + delta
            lo_bay = new_z - (g.re_z[r_idx - 1] + g.re_f[r_idx - 1])
            hi_bay = g.re_z[r_idx + 1] - (new_z + g.re_f[r_idx])
            if lo_bay < min_bay - EPS or hi_bay < min_bay - EPS:
                continue
            if lo_bay > max_bay or hi_bay > max_bay:
                continue
            cand_v = list(g.end_v)
            cand_v[k] = new_ev
            if not g.end_over and not _panels_fit(g.end_u, cand_v, g.wall_sl, g.wall_ss):
                continue
            g.re_z[r_idx] = new_z
            g.end_v[k] = new_ev
            shifted_msgs.append(f"z {num_txt(old_ev)} -> {num_txt(new_ev)} in")
            break

    if shifted_msgs:
        g.add_note(
            f"Staggered end-wall horizontal seam rail(s) at corner ({', '.join(shifted_msgs)}) "
            f"by at least {num_txt(g.m_f)} in from side-wall seams"
        )


def _snap_axis_to_cut_q(
    pos: list[float],
    face: list[float],
    is_seam: list[bool],
    seams: list[float],
    ortho_seams: list[float],
    other_u: list[float],
    sl: float,
    ss: float,
    over: bool,
    q: float,
    avoid_seams: list[float] | None = None,
    avoid_dist: float = 0.0,
    is_v_axis: bool = True,
) -> None:
    """Snap interior member positions so clear spans between members land on cut_q increments."""
    n = len(pos)
    if n <= 2 or q <= 0:
        return
    m = n - 1
    total_clear = (pos[-1] - (pos[0] + face[0])) - sum(face[1:-1])
    if m >= 2 and abs(total_clear / q - round(total_clear / q)) < 1e-4:
        total_q = int(round(total_clear / q))
        base_q, rem = divmod(total_q, m)
        if base_q >= 1 and base_q * q > 0.25:
            order = sorted(range(m), key=lambda k: (abs(k - (m - 1) / 2.0), k))
            bays_q = [base_q] * m
            for bi in order[:rem]:
                bays_q[bi] += 1
            eq_pos = list(pos)
            for i in range(1, n):
                eq_pos[i] = eq_pos[i - 1] + face[i - 1] + bays_q[i - 1] * q
            eq_seams = list(seams)
            eq_ok = True
            for i in range(1, n - 1):
                cur = pos[i]
                cand_pos = eq_pos[i]
                if is_seam[i] and len(eq_seams) > 2:
                    k_match = [
                        k for k in range(1, len(eq_seams) - 1)
                        if cur - EPS <= eq_seams[k] <= cur + face[i] + EPS
                    ]
                    if not k_match:
                        eq_ok = False
                        break
                    k = k_match[0]
                    seam_c = eq_seams[k]
                    if cand_pos + 0.75 - EPS <= seam_c <= cand_pos + face[i] - 0.75 + EPS:
                        if avoid_seams and any(abs(seam_c - sv) < avoid_dist - EPS for sv in avoid_seams):
                            eq_ok = False
                            break
                    else:
                        new_c = seam_c + (cand_pos - cur)
                        new_c = max(cand_pos + 0.75, min(cand_pos + face[i] - 0.75, new_c))
                        if avoid_seams and any(abs(new_c - sv) < avoid_dist - EPS for sv in avoid_seams):
                            eq_ok = False
                            break
                        eq_seams[k] = new_c
            if eq_ok and not over and len(eq_seams) > 2:
                ok_fit = _panels_fit(other_u, eq_seams, sl, ss) if is_v_axis else _panels_fit(eq_seams, ortho_seams, sl, ss)
                if not ok_fit:
                    eq_ok = False
            if eq_ok:
                pos[:] = eq_pos
                seams[:] = eq_seams
                return
    for i in range(1, n - 1):
        prev_hi = pos[i - 1] + face[i - 1]
        cur = pos[i]
        snapped = prev_hi + q * round((cur - prev_hi) / q)
        alt_snapped = (snapped + q) if snapped < cur else (snapped - q)
        cands = [c for c in (snapped, alt_snapped) if abs(c - cur) >= 1e-6]
        for cand_pos in cands:
            if cand_pos <= prev_hi + 0.25 or cand_pos + face[i] >= pos[i + 1] - 0.25:
                continue
            if is_seam[i] and len(seams) > 2:
                k_match = [k for k in range(1, len(seams) - 1) if cur - EPS <= seams[k] <= cur + face[i] + EPS]
                if not k_match:
                    continue
                k = k_match[0]
                seam_c = seams[k]
                # Prefer keeping the modular sheet seam untouched when the shifted frame still provides >= 0.75" edge bearing on both sheets
                if cand_pos + 0.75 - EPS <= seam_c <= cand_pos + face[i] - 0.75 + EPS:
                    if not (avoid_seams and any(abs(seam_c - sv) < avoid_dist - EPS for sv in avoid_seams)):
                        pos[i] = cand_pos
                        break
                new_c = seam_c + (cand_pos - cur)
                new_c = max(cand_pos + 0.75, min(cand_pos + face[i] - 0.75, new_c))
                if avoid_seams and any(abs(new_c - sv) < avoid_dist - EPS for sv in avoid_seams):
                    continue
                cand = list(seams)
                cand[k] = new_c
                if not over:
                    ok = _panels_fit(other_u, cand, sl, ss) if is_v_axis else _panels_fit(cand, ortho_seams, sl, ss)
                    if not ok:
                        continue
                seams[k] = new_c
            pos[i] = cand_pos
            break


def _snap_frame_to_cut_q(g: CrateGeom) -> None:
    """Eliminate vertical and horizontal cut_round bearing gaps in wall frames."""
    if g.pallet_only or g.cut_q <= 0:
        return
    q = g.cut_q
    _snap_axis_to_cut_q(
        g.rs_z, g.rs_f, g.rs_s, g.side_v, g.side_v, g.side_u,
        g.wall_sl, g.wall_ss, g.side_over or not g.has_walls, q, is_v_axis=True,
    )
    _snap_axis_to_cut_q(
        g.re_z, g.re_f, g.re_s, g.end_v, g.end_v, g.end_u,
        g.wall_sl, g.wall_ss, g.end_over or not g.has_walls, q,
        avoid_seams=g.side_v[1:-1] if g.has_walls else None,
        avoid_dist=g.m_f,
        is_v_axis=True,
    )
    if g.studs_through:
        _snap_axis_to_cut_q(
            g.vs_x, g.vs_f, g.vs_s, g.side_u, g.side_v, g.side_u,
            g.wall_sl, g.wall_ss, g.side_over or not g.has_walls, q, is_v_axis=False,
        )
        # Keep end vertical interior bays aligned to cut_q while respecting clamped corner posts
        ey_a, ey_b = _floor_span(g.bo, g.bo + g.w, q)
        ve_work = list(g.ve_y)
        ve_work[0] = max(ve_work[0], ey_a)
        ve_work[-1] = min(ve_work[-1], ey_b - g.ve_f[-1])
        _snap_axis_to_cut_q(
            ve_work, g.ve_f, g.ve_s, g.end_u, g.end_v, g.end_u,
            g.wall_sl, g.wall_ss, g.end_over or not g.has_walls, q, is_v_axis=False,
        )
        for i in range(1, g.n_ve - 1):
            g.ve_y[i] = ve_work[i]


def _plan_all_seams(g: CrateGeom, catalog: StockCatalog, smart: bool = False) -> None:
    g.side_over = False
    g.end_over = False
    g.lid_over = False
    if g.has_walls:
        stocked, g.wall_sl, g.wall_ss = sheet_size(g.wall_mat, catalog)
        if not stocked:
            g.add_note(f"No active {g.wall_mat} sheet on Stock Sheets: wall panels checked against 96 x 48")
        ca = [g.vs_x[i] + g.vs_f[i] / 2.0 for i in range(1, g.n_vs - 1)]
        cb = [g.rs_z[i] + g.rs_f[i] / 2.0 for i in range(1, g.n_rs - 1)]
        ok, g.side_u, g.side_v, orient_ok = _plan_panel(
            0.0, g.od_l, g.h_skid, g.z_wall_top, g.wall_sl, g.wall_ss, ca, cb, g.wall_orient_side
        )
        if ok and not orient_ok:
            direction = "strong axis horizontal" if g.wall_orient_side == "H" else "strong axis vertical"
            g.add_warn(
                f"Rule 1: side wall sheets cannot be laid with the {direction} the span check assumed - check the wall bays"
            )
        if not ok:
            g.side_over = True
            g.add_warn(
                f"Side wall panel {num_txt(g.h_side)} x {num_txt(g.od_l)} is larger than the "
                f"{num_txt(g.wall_ss)} x {num_txt(g.wall_sl)} {g.wall_mat} sheet and no seam layout lands on the frame: "
                "lower max vertical stud spacing / max horizontal rail spacing (panel flagged OVER STOCK SIZE)"
            )
        for u_seam in g.side_u[1:-1]:
            for i in range(1, g.n_vs - 1):
                if abs(g.vs_x[i] + g.vs_f[i] / 2.0 - u_seam) < 1e-6:
                    g.vs_f[i] = g.seam_f
                    g.vs_x[i] = u_seam - g.seam_f / 2.0
                    g.vs_s[i] = True
        for v_seam in g.side_v[1:-1]:
            for i in range(1, g.n_rs - 1):
                if abs(g.rs_z[i] + g.rs_f[i] / 2.0 - v_seam) < 1e-6:
                    g.rs_f[i] = g.seam_f
                    g.rs_z[i] = v_seam - g.seam_f / 2.0
                    g.rs_s[i] = True

        ca = [g.ve_y[i] + g.ve_f[i] / 2.0 for i in range(1, g.n_ve - 1)]
        cb = [g.re_z[i] + g.re_f[i] / 2.0 for i in range(1, g.n_re - 1)]
        ew0, ew1 = g.bo, g.bo + g.w
        if g.cut_q > 0:
            fw = floor_q(g.w, g.cut_q)
            ew0 = g.bo + (g.w - fw) / 2.0
            ew1 = ew0 + fw
        ok, g.end_u, g.end_v, orient_ok = _plan_panel(
            ew0, ew1, g.h_skid + g.t_str, g.z_wall_top, g.wall_sl, g.wall_ss, ca, cb, g.wall_orient_end
        )
        if ok and not orient_ok:
            direction = "strong axis horizontal" if g.wall_orient_end == "H" else "strong axis vertical"
            g.add_warn(
                f"Rule 1: end wall sheets cannot be laid with the {direction} the span check assumed - check the wall bays"
            )
        if not ok:
            g.end_over = True
            g.add_warn(
                f"End wall panel {num_txt(g.w)} x {num_txt(g.h_end)} is larger than the "
                f"{num_txt(g.wall_ss)} x {num_txt(g.wall_sl)} {g.wall_mat} sheet and no seam layout lands on the frame: "
                "lower max vertical stud spacing / max horizontal rail spacing (panel flagged OVER STOCK SIZE)"
            )
        for u_seam in g.end_u[1:-1]:
            for i in range(1, g.n_ve - 1):
                if abs(g.ve_y[i] + g.ve_f[i] / 2.0 - u_seam) < 1e-6:
                    g.ve_f[i] = g.seam_f
                    g.ve_y[i] = u_seam - g.seam_f / 2.0
                    g.ve_s[i] = True
        for v_seam in g.end_v[1:-1]:
            for i in range(1, g.n_re - 1):
                if abs(g.re_z[i] + g.re_f[i] / 2.0 - v_seam) < 1e-6:
                    g.re_f[i] = g.seam_f
                    g.re_z[i] = v_seam - g.seam_f / 2.0
                    g.re_s[i] = True

        if g.cut_q > 0:
            _mfg_wall(
                g, g.vs_x, g.vs_f, 0.0, g.od_l, 0.0, g.rs_z, g.rs_f, g.h_skid, g.z_wall_top,
                g.side_u, g.side_v, g.wall_sl, g.wall_ss, g.side_over, "side wall",
            )
            _mfg_wall(
                g, g.ve_y, g.ve_f, g.bo, g.bo + g.w, ew0, g.re_z, g.re_f, g.h_skid + g.t_str, g.z_wall_top,
                g.end_u, g.end_v, g.wall_sl, g.wall_ss, g.end_over, "end wall",
            )

        if smart:
            _auto_stagger_corner_seams(g)

        zs = [
            f"{num_txt(sv)}/{num_txt(ev)}"
            for sv in g.side_v[1:-1]
            for ev in g.end_v[1:-1]
            if abs(sv - ev) < g.m_f - EPS
        ]
        if zs:
            g.add_warn(
                f"Side and end wall horizontal panel seams line up at the corners (z {', '.join(zs)} "
                f"in, closer than {num_txt(g.m_f)} in): rules say they must not - adjust max horizontal rail spacing"
            )

    if g.has_lid:
        stocked, g.lid_sl, g.lid_ss = sheet_size(g.lid_mat, catalog)
        if not stocked:
            g.add_note(f"No active {g.lid_mat} sheet on Stock Sheets: lid panel checked against 96 x 48")
        ca = [g.lx_x[i] + g.lx_f[i] / 2.0 for i in range(1, g.n_lx - 1)]
        cb = [g.ll_y[i] + g.ll_f[i] / 2.0 for i in range(1, g.n_ll - 1)]
        ok, g.lid_u, g.lid_v, _ = _plan_panel(0.0, g.od_l, 0.0, g.od_w, g.lid_sl, g.lid_ss, ca, cb)
        if not ok:
            g.lid_over = True
            g.add_warn(
                f"Lid panel {num_txt(g.od_l)} x {num_txt(g.od_w)} is larger than the "
                f"{num_txt(g.lid_ss)} x {num_txt(g.lid_sl)} {g.lid_mat} sheet and no seam layout lands on the cleats: "
                "lower max lid cleat spacing (panel flagged OVER STOCK SIZE)"
            )
        for u_seam in g.lid_u[1:-1]:
            for i in range(1, g.n_lx - 1):
                if abs(g.lx_x[i] + g.lx_f[i] / 2.0 - u_seam) < 1e-6:
                    g.lx_f[i] = g.lid_seam_f
                    g.lx_x[i] = u_seam - g.lid_seam_f / 2.0
                    g.lx_s[i] = True
        for v_seam in g.lid_v[1:-1]:
            for i in range(1, g.n_ll - 1):
                if abs(g.ll_y[i] + g.ll_f[i] / 2.0 - v_seam) < 1e-6:
                    g.ll_f[i] = g.lid_seam_f
                    g.ll_y[i] = v_seam - g.lid_seam_f / 2.0
                    g.ll_s[i] = True
        if g.cut_q > 0:
            _mfg_wall(
                g, g.lx_x, g.lx_f, 0.0, g.od_l, 0.0, g.ll_y, g.ll_f, 0.0, g.od_w,
                g.lid_u, g.lid_v, g.lid_sl, g.lid_ss, g.lid_over, "lid",
            )


def _plan_runners(g: CrateGeom) -> None:
    cand: list[tuple[float, bool]] = [(RUNNER_W / 2.0, False)]
    if g.runner_mid > 0 and g.od_w > g.runner_mid + EPS:
        cand.append((g.od_w / 2.0, True))
    cand.append((g.od_w - RUNNER_W / 2.0, False))

    blocks: list[tuple[float, float]] = []
    if g.four_way:
        blocks = [
            (0.0, g.open_c[0] - g.notch_w / 2.0),
            (g.open_c[0] + g.notch_w / 2.0, g.open_c[1] - g.notch_w / 2.0),
            (g.open_c[1] + g.notch_w / 2.0, g.od_w),
        ]

    g.run_y = []
    ys: list[str] = []
    for k, (y, is_mid) in enumerate(cand):
        if g.four_way:
            clash = True
            for lo, hi in blocks:
                if y - RUNNER_W / 2.0 >= lo - EPS and y + RUNNER_W / 2.0 <= hi + EPS:
                    clash = False
                    break
            if clash:
                blk = 1 if is_mid else (0 if k == 0 else 2)
                lo, hi = blocks[blk]
                if hi - lo >= RUNNER_W - EPS:
                    y = (lo + hi) / 2.0
                else:
                    g.add_warn(
                        f"Runner at y {num_txt(cand[k][0])} in would cross a 4-way fork opening and the solid block "
                        f"there is only {num_txt(hi - lo)} in: runner left out - check NotchWidth (AH58)"
                    )
                    continue
        g.run_y.append(y)
        ys.append(num_txt(y))

    if not g.run_y:
        g.add_note(
            f"Runners skipped: 4-way fork openings leave no solid block >= {num_txt(RUNNER_W)} in "
            f"(outside height unchanged at {num_txt(g.h_skid)} in base)"
        )
        return

    mid_note = ""
    if len(cand) < 3:
        why = f"middle runner over {num_txt(g.runner_mid)} in" if g.runner_mid > 0 else "RunnerMidOver blank"
        mid_note = f" (no middle runner: skids {num_txt(g.od_w)} in long, {why})"
    g.add_note(
        f"Runners: {len(g.run_y)} x {RUNNER_PROF} ({num_txt(RUNNER_T)} x {num_txt(RUNNER_W)}) under the skids "
        f"along the length at y {', '.join(ys)} in; forks enter above them - fork opening height unchanged at "
        f"{num_txt(g.h_skid)} in, outside height +{num_txt(RUNNER_T)} in{mid_note}"
    )


def _check_fork_and_tier(g: CrateGeom, config: ShopConfig, res: RuleResult) -> None:
    g.fork_text = f"Fork opening: {num_txt(g.fork_gap)} W \u00d7 {num1(g.h_skid)} H, long faces"
    if g.four_way:
        g.fork_text += f"; end openings 2 @ {num_txt(g.notch_w)} \u00d7 {num1(g.open_d)}"

    if g.fork_gap_set and g.fork_gap < g.fork_gap_min - EPS:
        g.add_fail(
            f"skids crowd fork entry: {g.n_skid} skids at max skid spacing {num_txt(g.p_skid)} in leave "
            f"{num_txt(g.fork_gap)} in fork gaps, below the least gap between skids {num_txt(g.fork_gap_min)} in "
            "(AH37) - no skid is dropped: raise max skid spacing, choose another skid, or engineer it"
        )
    if g.n_skid > 3:
        g.add_note(
            f"{g.n_skid - 1} fork gaps of {num_txt(g.fork_gap)} in: for a balanced lift about the centre "
            f"use a symmetric pair (gap k and gap {g.n_skid}-k)"
        )
    if config.design_rules_on:
        evaluate_rule2(g, config, res)
    else:
        # Pack 5 / Rev AC still checks ForkHMin if explicitly overridden!
        if g.fork_h_set and g.h_skid < g.fork_h_min - 0.001:
            g.add_warn(
                f"Fork-entry height {num_txt(g.h_skid)} in ({g.skid_build} skid) is below the minimum "
                f"fork-entry height {num_txt(g.fork_h_min)} in"
            )
        if g.four_way and g.fork_h_set and g.open_d < g.fork_h_min - 0.001:
            g.add_warn(
                f"4-way end-entry openings are {num_txt(g.open_d)} in high, below fork_h_min {num_txt(g.fork_h_min)} in"
            )

    if g.four_way:
        eb = g.open_c[0] - g.notch_w / 2.0
        mb = g.open_c[1] - g.open_c[0] - g.notch_w
        if eb < MIN_BLOCK - EPS or mb < MIN_BLOCK - EPS:
            g.add_warn(
                f"4-way skid blocks: end blocks {num_txt(eb)} in, middle block {num_txt(mb)} in - under "
                f"{num_txt(MIN_BLOCK)} in: narrow bearing, check NotchWidth (AH58)"
            )
        if g.skid_solid:
            if g.h_skid - g.notch_d < MIN_ABOVE_NOTCH - EPS:
                g.add_warn(
                    f"4-way notches leave {num_txt(g.h_skid - g.notch_d)} in of the {g.skid_build} skid "
                    f"above each notch (under {num_txt(MIN_ABOVE_NOTCH)} in): choose a taller skid or a shallower NotchDepth (AH59)"
                )
            g.add_note(
                f"4-way: each {g.skid_build} skid notched 2 @ {num_txt(g.notch_w)} x {num_txt(g.notch_d)} "
                f"on its underside, centred at {num_txt(g.open_c[0])} and {num_txt(g.open_c[1])} in"
            )
        else:
            g.add_note(
                f"4-way: the bottom ply of each skid is cut into 3 pieces leaving 2 openings {num_txt(g.notch_w)} x "
                f"{num_txt(g.ply_t)} centred at {num_txt(g.open_c[0])} and {num_txt(g.open_c[1])} in "
                "(NotchDepth is for solid skids)"
            )

    wa = config.tier_wa if (config.tier_wa and config.tier_wa > 0) else 0.0
    wb = config.tier_wb if (config.tier_wb and config.tier_wb > 0) else 0.0
    wc = config.tier_wc if (config.tier_wc and config.tier_wc > 0) else 0.0
    tb = config.tier_tb if (config.tier_tb and config.tier_tb > 0) else 0.0
    tc = config.tier_tc if (config.tier_tc and config.tier_tc > 0) else 0.0

    if not g.weight_set:
        g.tier = "A"
    elif wa <= 0:
        g.tier = "A (not checked)"
        if config.design_rules_on:
            g.add_note(
                f"Product weight {num_txt(g.weight)} lb: tier limits (AH50) are blank - "
                "tier A (reference) construction assumed, tiers not checked"
            )
        else:
            g.add_warn(
                f"Product weight {num_txt(g.weight)} lb is entered but the tier A max weight (AH50) is blank: "
                "tier A (reference) construction assumed, not checked - enter the tier limits"
            )
    elif g.weight <= wa + EPS:
        g.tier = "A"
    else:
        g.add_warn(
            f"Product weight {num_txt(g.weight)} lb is over tier A max weight {num_txt(wa)} lb (tier A, the reference construction)"
        )
        if wc > 0 and g.weight > wc + EPS:
            g.tier = "over C"
            g.add_fail(
                f"product weight {num_txt(g.weight)} lb is over tier C max weight {num_txt(wc)} lb: "
                "exceeds house style, engineer it"
            )
        elif wb > 0 and g.weight <= wb + EPS:
            g.tier = "B"
            if not (g.h_skid >= TIER_B_SKID - EPS or (g.skid_solid and g.s_f >= TIER_B_SKID - EPS)):
                g.add_warn(
                    f"Tier B needs a skid at least {num_txt(TIER_B_SKID)} in high or a solid skid at least "
                    f"{num_txt(TIER_B_SKID)} in wide (2x6 stacked flat x3, 4x4, 4x6, 6x6): change Skid (AF64)"
                )
            if tb <= 0:
                g.add_warn("Tier B sheathing thickness (AH53) is blank - sheathing not checked")
            elif (g.has_walls and g.ts < tb - EPS) or (g.has_lid and g.tl < tb - EPS):
                g.add_warn(f"Tier B needs sheathing at least {num_txt(tb)} in thick: choose a thicker wall / lid material (N4 / N5)")
            g.add_note(
                "Tier B with no stringers: confirm skid pitch handles deck span"
                if g.no_stringers
                else "Tier B: confirm a tighter max stringer spacing (AH39)"
            )
        elif wc > 0:
            g.tier = "C"
            if g.skid_prof not in ("4x6", "6x6"):
                g.add_warn("Tier C needs a 4x6 or 6x6 skid: change Skid (AF64)")
            if g.no_stringers:
                g.add_warn(
                    "Tier C heavy load with no stringers: consider adding on-edge stringers or tightening skid pitch"
                )
            elif not g.str_on_edge and g.t_str < g.st_f - EPS:
                g.add_warn("Tier C needs stringers on edge: set Stringer orientation (AF68) to on edge")
            if tc <= 0:
                g.add_warn("Tier C sheathing thickness (AH54) is blank - sheathing not checked")
            elif (g.has_walls and g.ts < tc - EPS) or (g.has_lid and g.tl < tc - EPS):
                g.add_warn(f"Tier C needs sheathing at least {num_txt(tc)} in thick: choose a thicker wall / lid material (N4 / N5)")
        else:
            g.tier = "over A"
            g.add_warn("Tier B / tier C max weights (AH51 / AH52) are blank: no heavier construction selected - enter the tier limits")

    if g.no_stringers:
        if g.deck_ply:
            g.add_note("Plywood deck directly on skids (no stringers)")
        else:
            g.add_note("Deck directly on skids (no stringers): deck boards run along X across skids")
        if not g.pallet_only and g.s_f < g.bo + 0.5 - EPS:
            g.add_warn(
                f"End skids ({num_txt(g.s_f)} in wide) are narrower than wall frame + sheathing ({num_txt(g.bo)} in): "
                "deck boards along X will miss the outer skids - use wider skids (4x4, 2x6 flat, 4x6) or add stringers"
            )
    if g.skid_build == "2x6 on edge":
        g.add_warn(f"2x6 on edge skids bear on {num_txt(g.s_f)} in only: tipping risk - brace them or choose another skid (AF64)")
    if g.str_on_edge and g.deck_ply and g.t_str > MAX_UNBRACED_STR + EPS:
        g.add_warn(
            f"On-edge {g.str_prof} stringers ({num_txt(g.t_str)} in tall) under a solid plywood deck "
            "are tall and unbraced: add blocking or choose flat stringers"
        )
    if g.str_on_edge and not g.pallet_only:
        g.add_note(
            f"End walls sit on the on-edge stringers: open gap {num_txt(g.t_str)} in high below each end wall between the stringers"
        )
    if g.diag_forced:
        g.add_note(f"Walls (N4) are (none): open {g.frame_prof} frames with diagonals in every bay")
    if config.smart_wall_framing and not g.pallet_only:
        if g.t_frame > EPS and g.h_side / g.t_frame > 50.0 + EPS:
            g.add_warn(
                f"Wall slenderness H/t = {g.h_side / g.t_frame:.1f} "
                f"({num_txt(g.h_side)} in / {num_txt(g.t_frame)} in {g.frame_opt}) exceeds NDS limit 50: "
                "consider 2x4 on edge wall frame for tall crates"
            )
        if g.frame_opt == "2x4 flat" and g.h_end < 14.0 - EPS:
            g.add_note(
                f"Shallow crate (end wall {num_txt(g.h_end)} in): "
                "consider 2x3 flat or 1x4 flat Wall Frame to avoid short vertical stubs"
            )


def compute_house_geom(job: JobSpec, config: ShopConfig, catalog: StockCatalog) -> tuple[CrateGeom, RuleResult]:
    g = CrateGeom()
    res = RuleResult()

    prod_l = float(job.product_length_in)
    prod_w = float(job.product_width_in)
    prod_h = float(job.product_height_in)
    _opt_float = lambda v, d: d if (v is None or (isinstance(v, str) and not v.strip())) else float(v)
    gap = max(0.0, _opt_float(job.air_gap_in, 0.0))
    g.top_gap = max(0.0, _opt_float(job.top_gap_in, gap))
    g.bot_gap = max(0.0, _opt_float(job.bottom_cushion_gap_in, 0.0))
    g.pallet_only = prod_h <= 0

    if job.allow_lay_down and not g.pallet_only:
        before = f"{num_txt(prod_l)}x{num_txt(prod_w)}x{num_txt(prod_h)}"
        reoriented = False
        if prod_l < prod_h and prod_l <= prod_w:
            prod_l, prod_h = prod_h, prod_l
            reoriented = True
        elif prod_w < prod_h:
            prod_w, prod_h = prod_h, prod_w
            reoriented = True
        if reoriented:
            after = f"{num_txt(prod_l)}x{num_txt(prod_w)}x{num_txt(prod_h)}"
            g.reorient_msg = f"{before} reoriented to {after} - part lies on side"

    g.prod_l, g.prod_w, g.prod_h, g.gap = prod_l, prod_w, prod_h, gap
    _load_house_inputs(g, job, config, catalog)

    if g.p_skid <= 0 or g.s_str <= 0 or g.s_vert <= 0 or g.h_rail <= 0 or g.s_lid <= 0 or g.s_lid_short <= 0 or g.g_min < 0:
        g.add_fail("house-style span limits (HOUSE STYLE INPUTS) are missing or not positive")
        return g, res

    c_l = g.prod_l + 2.0 * g.gap
    c_w = g.prod_w + 2.0 * g.gap
    g.swapped = c_w > c_l + EPS
    g.l, g.w = (c_w, c_l) if g.swapped else (c_l, c_w)
    g.h = 0.0 if g.pallet_only else (g.prod_h + g.top_gap + g.bot_gap)
    g.has_walls = bool(g.wall_mat) and not g.pallet_only
    g.has_lid = bool(g.lid_mat) and not g.pallet_only
    g.ts = sheath_thick(g.wall_mat) if g.has_walls else 0.0
    g.tl = sheath_thick(g.lid_mat) if g.has_lid else 0.0
    if g.frame_opt.strip().lower() == "auto":
        if g.pallet_only:
            apply_wall_frame(g, "2x4 flat")
        else:
            jd_est = lum_w(JOIST_PROF) if (g.stack and g.has_lid) else 0.0
            lh_est = lum_w("2x4") if (config.smart_wall_framing and g.stack and g.has_lid) else 0.0
            h_side_est = g.t_str + g.t_deck + g.h + lh_est + jd_est
            h_end_est = g.t_deck + g.h + lh_est + jd_est
            if h_side_est > 75.0 + EPS:
                chosen, reason = "2x4 on edge", "tall wall > 75 in, avoids H/t > 50 slenderness"
            elif g.stack and g.weight_set and g.weight >= 3000.0 and h_side_est > 48.0 + EPS:
                chosen, reason = "2x4 on edge", "heavy stackable crate > 48 in tall"
            elif h_end_est < 6.0 - EPS and h_end_est >= 4.0 - EPS:
                chosen, reason = "2x4 on edge", "very shallow wall height"
            elif h_end_est < 8.0 - EPS and h_end_est >= 6.0 - EPS:
                chosen, reason = "2x3 flat", "shallow wall height"
            elif (
                g.has_walls
                and not g.stack
                and not g.diag
                and max(g.l, g.w) <= 36.0 + EPS
                and g.h <= 24.0 + EPS
                and h_end_est >= 8.0 - EPS
                and (not g.weight_set or g.weight <= 250.0 + EPS)
            ):
                chosen, reason = "1x4 flat", "compact light crate"
            else:
                chosen, reason = "2x4 flat", "standard crate"
            apply_wall_frame(g, chosen)
            g.add_note(f"Wall frame (Auto): selected {chosen} ({reason})")
    g.bo = 0.0 if g.pallet_only else (g.t_frame + g.ts)

    if g.cut_q > 0:
        _round_clear_to_cuts(g, config.smart_wall_framing)
    g.od_l = g.l + 2.0 * g.bo
    g.od_w = g.w + 2.0 * g.bo

    if config.efficiency_on:
        load_size_choose(g, job, config)

    g.z_deck = g.h_skid + g.t_str + g.t_deck
    g.z_clear_top = g.z_deck + g.h
    g.joist_d = lum_w(JOIST_PROF) if (g.stack and g.has_lid) else 0.0
    g.ledger_prof = "2x4" if (config.smart_wall_framing and g.stack and g.has_lid) else ""
    g.ledger_h = lum_w(g.ledger_prof) if g.ledger_prof else 0.0
    if g.pallet_only:
        g.z_wall_top = g.z_deck
        g.od_h = g.z_deck
    else:
        g.z_wall_top = g.z_clear_top + g.ledger_h + g.joist_d
        g.od_h = g.z_wall_top + (g.tl + g.t_cleat if g.has_lid else 0.0)
    g.h_side = g.z_wall_top - g.h_skid
    g.h_end = g.z_wall_top - g.h_skid - g.t_str
    if g.runners:
        g.od_h += RUNNER_T
    g.diag_forced = not g.pallet_only and not g.has_walls

    if g.swapped:
        g.add_note(
            f"Clear width {num_txt(c_w)} is more than clear length {num_txt(c_l)}: "
            "built with the long side along X (stringers along the long side, skids across the short side)"
        )
    if not g.no_stringers and g.w < 3.0 * g.st_f - EPS:
        g.add_fail(
            f"clear short side {num_txt(g.w)} in is below {num_txt(3.0 * g.st_f)} in: "
            f"three {g.str_prof} stringers do not fit"
        )
    if g.od_l < 3.0 * g.s_f - EPS:
        g.add_fail(
            f"outside length {num_txt(g.od_l)} in is below {num_txt(3.0 * g.s_f)} in: "
            f"three {g.skid_prof} skids do not fit"
        )
    if not g.pallet_only and g.h_end < 2.0 * g.m_f + 1.0 - EPS:
        hint = ""
        if g.m_f > 1.5 + EPS:
            if g.h_end >= 6.0 - EPS and g.m_f > 2.5 + EPS:
                hint = " - try 2x3 flat or 2x4 on edge wall frame"
            elif g.h_end >= 4.0 - EPS:
                hint = " - try 2x4 on edge wall frame"
        g.add_fail(
            f"clear height {num_txt(g.h)} in is too low for the wall frame "
            f"(end wall {num_txt(g.h_end)} in tall, needs {num_txt(2.0 * g.m_f + 1.0)} in for two {g.frame_prof} rails and a vertical){hint}"
        )
    if not g.pallet_only and g.w < 2.0 * g.m_f + 1.0 - EPS:
        g.add_fail(
            f"clear short side {num_txt(g.w)} in is below {num_txt(2.0 * g.m_f + 1.0)} in for two {g.frame_prof} end verticals"
        )
    if g.has_lid and g.od_w < 2.0 * g.m_l + 1.0 - EPS:
        g.add_fail(
            f"outside width {num_txt(g.od_w)} in is below {num_txt(2.0 * g.m_l + 1.0)} in for two {g.lid_prof} lid cleats"
        )
    if g.p_skid <= g.s_f + EPS:
        g.add_fail(
            f"max skid spacing {num_txt(g.p_skid)} in must exceed skid face width {num_txt(g.s_f)} in"
        )
    if not g.no_stringers and g.s_str <= g.st_f + EPS:
        g.add_fail(
            f"max stringer spacing {num_txt(g.s_str)} in must exceed stringer face width {num_txt(g.st_f)} in"
        )
    if g.four_way:
        if g.od_w < 2.0 * g.notch_w + 3.0 * MIN_BLOCK - EPS:
            g.add_fail(
                f"crate too narrow for 4-way notches: outside width {num_txt(g.od_w)} in is below "
                f"2 x NotchWidth {num_txt(g.notch_w)} + 3 x {num_txt(MIN_BLOCK)} = "
                f"{num_txt(2.0 * g.notch_w + 3.0 * MIN_BLOCK)} in - use 2-way fork entry (AF80)"
            )
        if g.skid_solid and g.notch_d >= g.h_skid - EPS:
            g.add_fail(
                f"4-way NotchDepth {num_txt(g.notch_d)} in (AH59) cuts through the {num_txt(g.h_skid)} in {g.skid_build} skid"
            )
    if g.fails:
        return g, res

    panel_span, rule1_off, orig_limits = apply_panel_span_cap(g, config)

    g.n_skid = max(3, ceil_t((g.od_l - g.s_f) / g.p_skid) + 1)
    g.n_str = 0 if g.no_stringers else max(3, ceil_t((g.w - g.st_f) / g.s_str) + 1)
    deck_span_dim = g.w if g.no_stringers else g.l
    g.n_deck = 0 if g.deck_ply else floor_t((deck_span_dim + g.g_min) / (g.d_f + g.g_min))
    if g.ls_on:
        load_size_apply_counts(g)
    if not g.pallet_only:
        if config.smart_wall_framing and g.stack:
            sv_lim = min(g.s_vert, 30.0)
        elif config.smart_wall_framing and g.h_side > 48.0 + EPS:
            sv_lim = min(g.s_vert, 36.0)
        else:
            sv_lim = g.s_vert
        n_vs0 = n_even(g.od_l, g.s_vert, g.m_f)
        n_ve0 = n_even(g.w, g.s_vert, g.m_f)
        g.n_vs = n_even(g.od_l, sv_lim, g.m_f)
        g.n_rs = n_even(g.h_side, g.h_rail, g.m_f)
        g.n_ve = n_even(g.w, sv_lim, g.m_f)
        g.n_re = n_even(g.h_end, g.h_rail, g.m_f)
        if config.smart_wall_framing and g.stack and (g.n_vs > n_vs0 or g.n_ve > n_ve0):
            g.add_note(f"Stackable lid: wall stud spacing capped at {num_txt(sv_lim)} in")
        elif config.smart_wall_framing and not g.stack and g.h_side > 48.0 + EPS and (g.n_vs > n_vs0 or g.n_ve > n_ve0):
            g.add_note(f"Tall wall (> 48 in): wall stud spacing capped at {num_txt(sv_lim)} in")
        style = (config.wall_frame_style or "auto").strip().lower()
        will_st = bool(config.smart_wall_framing and style != "rails_through")
        apply_wall_span_rule(
            g, panel_span, rule1_off, catalog, smart=config.smart_wall_framing, use_studs_through=will_st
        )
        refine_diag_bays(g, catalog, smart=config.smart_wall_framing)
        g.studs_through = will_st and (g.n_rs >= 3 or g.n_re >= 3)
        if g.studs_through:
            g.add_note("Wall framing: continuous vertical studs between top and bottom rails; mid-rails cut between studs")
        g.corner_double = bool(config.smart_wall_framing and g.seam_double and g.od_l >= 4.0 * g.m_f + 4.0)
        g.end_corner_double = bool(g.corner_double and g.w >= 4.0 * g.m_f + 4.0)
    if g.has_lid:
        g.n_ll = n_even(g.od_w, g.s_lid_short, g.m_l)
        g.n_lx = n_even(g.od_l, g.s_lid, g.m_l)
        if config.lid_short_span_only and g.n_ll > 2 and g.n_lx >= 2:
            bay_x = (g.od_l - g.n_lx * g.m_l) / (g.n_lx - 1)
            stocked, _, lid_ss = sheet_size(g.lid_mat, catalog)
            if bay_x <= g.s_lid_short + EPS and g.od_w <= (lid_ss if stocked else 48.0) + EPS:
                g.n_ll = 2
    if (
        g.n_skid > 60
        or g.n_str > 60
        or g.n_deck > 199
        or g.n_vs > 60
        or g.n_rs > 60
        or g.n_ve > 60
        or g.n_re > 60
        or g.n_ll > 60
        or g.n_lx > 60
    ):
        g.add_fail(
            f"crate needs more members than the generator holds (skids {g.n_skid}, stringers {g.n_str}, "
            f"deck {g.n_deck}, verticals {g.n_vs}) - check the span limits"
        )
        return g, res
    if not g.deck_ply and g.n_deck < 2:
        axis_lbl = "clear width" if g.no_stringers else "clear length"
        g.add_fail(f"{axis_lbl} {num_txt(g.w if g.no_stringers else g.l)} in holds fewer than 2 deck boards")
        return g, res

    g.fork_gap = (g.od_l - g.n_skid * g.s_f) / (g.n_skid - 1)
    g.skid_x = [i * (g.s_f + g.fork_gap) for i in range(g.n_skid)]
    g.str_y = [] if g.no_stringers else [g.bo + i * (g.w - g.st_f) / (g.n_str - 1) for i in range(g.n_str)]

    if g.deck_ply:
        g.deck_gap = 0.0
        g.deck_x0 = g.bo
        if g.pallet_only:
            g.deck_y0, g.deck_len = 0.0, g.w
        else:
            g.deck_y0, g.deck_len = g.bo + g.deck_fit / 2.0, g.w - g.deck_fit
    elif g.no_stringers:
        g.deck_gap = (g.w - g.n_deck * g.d_f) / (g.n_deck - 1)
        g.deck_y = [g.bo + i * (g.d_f + g.deck_gap) for i in range(g.n_deck)]
        g.deck_x = []
        g.deck_y0 = g.bo
        if g.pallet_only:
            g.deck_x0, g.deck_len = 0.0, g.l
        else:
            g.deck_x0, g.deck_len = g.bo + g.deck_fit / 2.0, g.l - g.deck_fit
    else:
        g.deck_gap = (g.l - g.n_deck * g.d_f) / (g.n_deck - 1)
        g.deck_x = [g.bo + i * (g.d_f + g.deck_gap) for i in range(g.n_deck)]
        g.deck_y = []
        g.deck_x0 = g.bo
        if g.pallet_only:
            g.deck_y0, g.deck_len = 0.0, g.w
        else:
            g.deck_y0, g.deck_len = g.bo + g.deck_fit / 2.0, g.w - g.deck_fit

    if config.efficiency_on and not g.deck_ply:
        snap_deck_length(g, job, config, catalog)
    if g.deck_ply:
        _plan_deck_ply(g, catalog)
    else:
        _plan_deck_filler(g)

    if g.four_way:
        g.open_c = [g.od_w / 4.0, 3.0 * g.od_w / 4.0]
        g.open_d = g.notch_d if g.skid_solid else g.ply_t

    if not g.pallet_only:
        g.vs_x = [i * (g.od_l - g.m_f) / (g.n_vs - 1) for i in range(g.n_vs)]
        g.vs_f = [g.m_f] * g.n_vs
        if g.corner_double:
            g.vs_f[0] = 2.0 * g.m_f
            g.vs_f[-1] = 2.0 * g.m_f
            _even_out(g.vs_x, g.vs_f, 0.0, g.od_l)
        g.vs_s = [False] * g.n_vs
        g.rs_z = [g.h_skid + i * (g.h_side - g.m_f) / (g.n_rs - 1) for i in range(g.n_rs)]
        g.rs_f = [g.m_f] * g.n_rs
        g.rs_s = [False] * g.n_rs
        g.ve_y = [g.bo + i * (g.w - g.m_f) / (g.n_ve - 1) for i in range(g.n_ve)]
        g.ve_f = [g.m_f] * g.n_ve
        if g.end_corner_double:
            g.ve_f[0] = 2.0 * g.m_f
            g.ve_f[-1] = 2.0 * g.m_f
            _even_out(g.ve_y, g.ve_f, g.bo, g.bo + g.w)
        g.ve_s = [False] * g.n_ve
        g.re_z = [g.h_skid + g.t_str + i * (g.h_end - g.m_f) / (g.n_re - 1) for i in range(g.n_re)]
        g.re_f = [g.m_f] * g.n_re
        g.re_s = [False] * g.n_re

    if g.has_lid:
        g.ll_y = [i * (g.od_w - g.m_l) / (g.n_ll - 1) for i in range(g.n_ll)]
        g.ll_f = [g.m_l] * g.n_ll
        g.ll_s = [False] * g.n_ll
        g.lx_x = [i * (g.od_l - g.m_l) / (g.n_lx - 1) for i in range(g.n_lx)]
        g.lx_f = [g.m_l] * g.n_lx
        g.lx_s = [False] * g.n_lx
        _plan_lid_joists(g)
    elif g.stack and not g.pallet_only:
        g.add_note("Stackable lid is on but the lid material is (none): no lid joists")

    _plan_all_seams(g, catalog, smart=config.smart_wall_framing)
    if config.smart_wall_framing:
        _snap_frame_to_cut_q(g)
    if g.runners:
        _plan_runners(g)
        if not g.run_y:
            g.runners = False
            g.od_h -= RUNNER_T
    _check_fork_and_tier(g, config, res)
    if config.design_rules_on:
        evaluate_rule1(g, panel_span, rule1_off, orig_limits, res)
    return g, res


def _floor_mem_cut(m: Member, cut_q: float) -> None:
    L = m.cut_in
    nL = floor_q(L, cut_q)
    if nL <= 0 or L - nL < 1e-6:
        return
    d = (L - nL) / 2.0 / L
    dx, dy, dz = (m.x2 - m.x1) * d, (m.y2 - m.y1) * d, (m.z2 - m.z1) * d
    m.x1 += dx
    m.x2 -= dx
    m.y1 += dy
    m.y2 -= dy
    m.z1 += dz
    m.z2 -= dz
    m.cut_in = nL


def _floor_span(a: float, b: float, cut_q: float) -> tuple[float, float]:
    L = abs(b - a)
    nL = floor_q(L, cut_q)
    if nL <= 0 or L - nL < 1e-6:
        return a, b
    c = (a + b) / 2.0
    sg = 1.0 if b >= a else -1.0
    return c - sg * nL / 2.0, c + sg * nL / 2.0


def _floor_panel(p: Panel, cut_q: float) -> None:
    if p.thick_axis == "Y":
        p.x1, p.x2 = _floor_span(p.x1, p.x2, cut_q)
        p.z1, p.z2 = _floor_span(p.z1, p.z2, cut_q)
    elif p.thick_axis == "X":
        p.y1, p.y2 = _floor_span(p.y1, p.y2, cut_q)
        p.z1, p.z2 = _floor_span(p.z1, p.z2, cut_q)
    else:
        p.x1, p.x2 = _floor_span(p.x1, p.x2, cut_q)
        p.y1, p.y2 = _floor_span(p.y1, p.y2, cut_q)
    nw = floor_q(p.w_in, cut_q)
    nh = floor_q(p.h_in, cut_q)
    if nw > 0:
        p.w_in = nw
    if nh > 0:
        p.h_in = nh


def _piece_note(over: bool, nu: int, nv: int, seam_on: str) -> str:
    if over:
        return "OVER STOCK SIZE - needs seam"
    if nu * nv > 1:
        return f"seamed: {nu * nv} pieces, seams on {seam_on}"
    return ""


def build_house_members(g: CrateGeom, config: ShopConfig) -> tuple[list[Member], list[Panel], list[Notch]]:
    members: list[Member] = []
    panels: list[Panel] = []
    notches: list[Notch] = []
    cut_q = g.cut_q

    def add_mem(
        key: str,
        group: str,
        desc: str,
        prof: str,
        x1: float,
        y1: float,
        z1: float,
        x2: float,
        y2: float,
        z2: float,
        face: float,
        thick: float,
        axis: str,
        mode: str,
        scabs: int,
        lift_len: float = 0.0,
        sup: str = "",
    ) -> None:
        cut_in = math.sqrt((x2 - x1) ** 2 + (y2 - y1) ** 2 + (z2 - z1) ** 2)
        m = Member(
            key=key,
            group=group,
            desc=desc,
            profile=prof,
            x1=x1,
            y1=y1,
            z1=z1,
            x2=x2,
            y2=y2,
            z2=z2,
            cut_in=cut_in,
            face_in=face,
            thick_in=thick,
            thick_axis=axis,
            mode=mode,
            scabs=scabs,
            lift_len=lift_len,
            sup=sup,
        )
        if cut_q > 0 and m.cut_in > EPS:
            if config.smart_wall_framing and group == "Diag":
                m.cut_in = ceil_q(m.cut_in, cut_q)
            else:
                _floor_mem_cut(m, cut_q)
        members.append(m)

    def add_pnl(
        group: str,
        desc: str,
        mat: str,
        w: float,
        h: float,
        x1: float,
        y1: float,
        z1: float,
        x2: float,
        y2: float,
        z2: float,
        t: float,
        axis: str,
        note: str,
    ) -> None:
        p = Panel(
            group=group,
            desc=desc,
            material=mat,
            w_in=w,
            h_in=h,
            x1=x1,
            y1=y1,
            z1=z1,
            x2=x2,
            y2=y2,
            z2=z2,
            thick_in=t,
            thick_axis=axis,
            note=note,
        )
        if cut_q > 0:
            _floor_panel(p, cut_q)
        panels.append(p)

    # Skids
    if g.four_way:
        y_a = g.open_c[0] - g.notch_w / 2.0
        y_b = g.open_c[0] + g.notch_w / 2.0
        y_c = g.open_c[1] - g.notch_w / 2.0
        y_d = g.open_c[1] + g.notch_w / 2.0
    else:
        y_a = y_b = y_c = y_d = 0.0

    n_full = g.n_ply - 1 if (g.four_way and not g.skid_solid) else g.n_ply
    for i in range(g.n_skid):
        x = g.skid_x[i] + g.s_f / 2.0
        if g.skid_solid:
            z = g.ply_t / 2.0
            if g.four_way:
                add_mem(
                    "SkidNotched",
                    "Skid",
                    f"Skid (notched 2 @ {num_txt(g.notch_w)} x {num_txt(g.notch_d)})",
                    g.skid_prof,
                    x, 0.0, z, x, g.od_w, z, g.s_f, g.ply_t, "Z", "SCAB2", 2,
                )
                notches.append(Notch(x, y_a, y_b, g.notch_d / 2.0, g.s_f, g.notch_d, g.skid_prof))
                notches.append(Notch(x, y_c, y_d, g.notch_d / 2.0, g.s_f, g.notch_d, g.skid_prof))
            else:
                add_mem("Skid", "Skid", "Skid", g.skid_prof, x, 0.0, z, x, g.od_w, z, g.s_f, g.ply_t, "Z", "SCAB2", 2)
        else:
            for p in range(1, g.n_ply + 1):
                z = (p - 0.5) * g.ply_t
                if p == 1 and g.four_way:
                    add_mem("SkidPlyEnd", "Skid", "Skid bottom ply end block (4-way)", g.skid_prof, x, 0.0, z, x, y_a, z, g.s_f, g.ply_t, "Z", "SCAB2", 2)
                    add_mem("SkidPlyMid", "Skid", "Skid bottom ply middle block (4-way)", g.skid_prof, x, y_b, z, x, y_c, z, g.s_f, g.ply_t, "Z", "SCAB2", 2)
                    add_mem("SkidPlyEnd", "Skid", "Skid bottom ply end block (4-way)", g.skid_prof, x, y_d, z, x, g.od_w, z, g.s_f, g.ply_t, "Z", "SCAB2", 2)
                elif n_full > 1:
                    add_mem("SkidPly", "Skid", "Skid ply", g.skid_prof, x, 0.0, z, x, g.od_w, z, g.s_f, g.ply_t, "Z", "PLY", 0)
                else:
                    add_mem("SkidPly", "Skid", "Skid ply", g.skid_prof, x, 0.0, z, x, g.od_w, z, g.s_f, g.ply_t, "Z", "SCAB2", 2)

    # Stringers
    if not g.no_stringers and g.n_str > 0:
        z = g.h_skid + g.t_str / 2.0
        for i in range(g.n_str):
            y = g.str_y[i] + g.st_f / 2.0
            add_mem("Stringer", "Stringer", "Stringer", g.str_prof, 0.0, y, z, g.od_l, y, z, g.st_f, g.t_str, "Z", "OVER", 0, 0.0, "SKID")

    # Deck
    if g.deck_ply:
        if g.no_stringers:
            if g.blk_y and g.h_skid >= 1.5 - EPS:
                z = g.h_skid - 0.75
                for by in g.blk_y:
                    for i in range(g.n_skid - 1):
                        x_lo = g.skid_x[i] + g.s_f
                        x_hi = g.skid_x[i + 1]
                        if x_hi - x_lo > 0.5:
                            add_mem(
                                "DeckBlock", "DeckBlock", "Deck blocking under sheet seam", "2x4",
                                x_lo, by, z, x_hi, by, z, 3.5, 1.5, "Z", "SCAB", 2,
                            )
        else:
            z = g.h_skid + g.t_str / 2.0
            for bx in g.blk_x:
                for i in range(g.n_str - 1):
                    add_mem(
                        "DeckBlock", "DeckBlock", "Deck blocking under sheet seam", g.str_prof,
                        bx, g.str_y[i] + g.st_f, z, bx, g.str_y[i + 1], z, g.st_f, g.t_str, "Z", "SCAB", 2,
                    )
    elif g.no_stringers:
        z = g.h_skid + g.t_deck / 2.0
        for dy in g.deck_y:
            y = dy + g.d_f / 2.0
            add_mem("Deck", "Deck", "Deck board", g.deck_prof, g.deck_x0, y, z, g.deck_x0 + g.deck_len, y, z, g.d_f, g.t_deck, "Z", "OVER", 0, 0.0, "SKID_DECK")
        if g.has_filler:
            y = g.filler_x + g.filler_w / 2.0
            add_mem(
                "DeckFiller", "DeckFiller", f"Deck filler ripped to {num_txt(g.filler_w)} in", g.deck_prof,
                g.deck_x0, y, z, g.deck_x0 + g.deck_len, y, z, g.filler_w, g.t_deck, "Z", "OVER", 0, 0.0, "SKID_DECK",
            )
    else:
        z = g.h_skid + g.t_str + g.t_deck / 2.0
        for i in range(g.n_deck):
            x = g.deck_x[i] + g.d_f / 2.0
            add_mem("Deck", "Deck", "Deck board", g.deck_prof, x, g.deck_y0, z, x, g.deck_y0 + g.deck_len, z, g.d_f, g.t_deck, "Z", "OVER", 0, 0.0, "STR")
        if g.has_filler:
            x = g.filler_x + g.filler_w / 2.0
            add_mem(
                "DeckFiller", "DeckFiller", f"Deck filler ripped to {num_txt(g.filler_w)} in", g.deck_prof,
                x, g.deck_y0, z, x, g.deck_y0 + g.deck_len, z, g.filler_w, g.t_deck, "Z", "OVER", 0, 0.0, "STR",
            )

    def frame_prof_of(is_seam: bool) -> str:
        return g.seam_prof if (is_seam and not g.seam_double) else g.frame_prof

    def seam_tag(is_seam: bool) -> str:
        if not is_seam:
            return ""
        return " doubled at panel seam" if g.seam_double else " at panel seam"

    def frame_lines(is_double: bool, pos: float, f: float) -> tuple[list[float], float]:
        if is_double:
            return [pos + g.m_f / 2.0, pos + 1.5 * g.m_f], g.m_f
        return [pos + f / 2.0], f

    if not g.pallet_only:
        sc = 1 if g.has_walls else 2
        skipped_diag: list[tuple[float, float]] = []
        min_diag_h = max(6.0, g.m_f + 1.0)
        # Side walls
        for s in (1, 2):
            y_wall = g.t_frame / 2.0 if s == 1 else (g.od_w - g.t_frame / 2.0)
            rail_indices = (0, g.n_rs - 1) if g.studs_through else range(g.n_rs)
            for j in rail_indices:
                if j == 0 or j == g.n_rs - 1:
                    z = g.rs_z[j] + g.rs_f[j] / 2.0
                    add_mem("SideRail", "SideRail", "Side rail", g.frame_prof, 0.0, y_wall, z, g.od_l, y_wall, z, g.m_f, g.t_frame, "Y", "SCAB", sc, g.od_l)
                else:
                    prof = frame_prof_of(g.rs_s[j])
                    cs, f = frame_lines(g.rs_s[j] and g.seam_double, g.rs_z[j], g.rs_f[j])
                    for ck in cs:
                        add_mem("SideMidRail", "SideRail", "Side mid rail" + seam_tag(g.rs_s[j]), prof, 0.0, y_wall, ck, g.od_l, y_wall, ck, f, g.t_frame, "Y", "SCAB", sc, g.od_l)

            for i in range(g.n_vs):
                is_corner = g.corner_double and i in (0, g.n_vs - 1)
                is_dbl = is_corner or (g.vs_s[i] and g.seam_double)
                cs, f = frame_lines(is_dbl, g.vs_x[i], g.vs_f[i])
                prof = g.frame_prof if is_corner else frame_prof_of(g.vs_s[i])
                v_desc = "Side corner vertical (doubled)" if is_corner else ("Side vertical" + seam_tag(g.vs_s[i]))
                if g.studs_through:
                    z_bot = g.rs_z[0] + g.rs_f[0]
                    z_top = g.rs_z[-1]
                    for ck in cs:
                        add_mem("SideVert", "SideVert", v_desc, prof, ck, y_wall, z_bot, ck, y_wall, z_top, f, g.t_frame, "Y", "SCAB", sc)
                else:
                    for j in range(g.n_rs - 1):
                        for ck in cs:
                            add_mem(
                                "SideVert", "SideVert", v_desc, prof,
                                ck, y_wall, g.rs_z[j] + g.rs_f[j], ck, y_wall, g.rs_z[j + 1], f, g.t_frame, "Y", "SCAB", sc,
                            )

            if g.studs_through and g.n_rs > 2:
                for j in range(1, g.n_rs - 1):
                    prof = frame_prof_of(g.rs_s[j])
                    cs, f = frame_lines(g.rs_s[j] and g.seam_double, g.rs_z[j], g.rs_f[j])
                    for i in range(g.n_vs - 1):
                        x_lo = g.vs_x[i] + g.vs_f[i]
                        x_hi = g.vs_x[i + 1]
                        if x_hi - x_lo <= EPS:
                            continue
                        for ck in cs:
                            add_mem("SideMidRail", "SideRail", "Side mid rail" + seam_tag(g.rs_s[j]), prof, x_lo, y_wall, ck, x_hi, y_wall, ck, f, g.t_frame, "Y", "SCAB", sc)

            if g.diag or g.diag_forced:
                for i in range(g.n_vs - 1):
                    for j in range(g.n_rs - 1):
                        if ((i + 1) + (j + 1)) % 2 == 0:
                            z1, z2 = g.rs_z[j] + g.rs_f[j], g.rs_z[j + 1]
                        else:
                            z1, z2 = g.rs_z[j + 1], g.rs_z[j] + g.rs_f[j]
                        x_lo = g.vs_x[i] + g.vs_f[i]
                        x_hi = g.vs_x[i + 1]
                        dw = x_hi - x_lo
                        dh = abs(z2 - z1)
                        if config.smart_wall_framing and (
                            dh < min_diag_h - EPS
                            or dw <= EPS
                            or math.degrees(math.atan2(dh, dw)) < 20.0 - EPS
                        ):
                            skipped_diag.append((dh, math.degrees(math.atan2(dh, max(dw, EPS)))))
                            continue
                        add_mem("SideDiag", "Diag", "Side diagonal (angle-cut to bay)", g.frame_prof, x_lo, y_wall, z1, x_hi, y_wall, z2, g.m_f, g.t_frame, "Y", "SCAB", sc)

        # End walls
        for s in (1, 2):
            xc = g.t_frame / 2.0 if s == 1 else (g.od_l - g.t_frame / 2.0)
            rail_indices = (0, g.n_re - 1) if g.studs_through else range(g.n_re)
            for j in rail_indices:
                if j == 0 or j == g.n_re - 1:
                    z = g.re_z[j] + g.re_f[j] / 2.0
                    add_mem("EndRail", "EndRail", "End rail", g.frame_prof, xc, g.bo, z, xc, g.bo + g.w, z, g.m_f, g.t_frame, "X", "SCAB", sc)
                else:
                    prof = frame_prof_of(g.re_s[j])
                    cs, f = frame_lines(g.re_s[j] and g.seam_double, g.re_z[j], g.re_f[j])
                    for ck in cs:
                        add_mem("EndMidRail", "EndRail", "End mid rail" + seam_tag(g.re_s[j]), prof, xc, g.bo, ck, xc, g.bo + g.w, ck, f, g.t_frame, "X", "SCAB", sc)

            ey_a, ey_b = g.bo, g.bo + g.w
            if cut_q > 0:
                ey_a, ey_b = _floor_span(ey_a, ey_b, cut_q)
            ve_lo: list[float] = []
            ve_hi: list[float] = []
            for i in range(g.n_ve):
                is_end_corner = g.end_corner_double and i in (0, g.n_ve - 1)
                is_dbl = is_end_corner or (g.ve_s[i] and g.seam_double)
                tot_f = 2.0 * g.m_f if is_dbl else g.ve_f[i]
                pos = max(ey_a, min(ey_b - tot_f, g.ve_y[i]))
                clamped_cs, f = frame_lines(is_dbl, pos, g.ve_f[i])
                prof = g.frame_prof if is_end_corner else frame_prof_of(g.ve_s[i])
                ev_desc = "End corner vertical (doubled)" if is_end_corner else ("End vertical" + seam_tag(g.ve_s[i]))
                ve_lo.append(min(cc - f / 2.0 for cc in clamped_cs))
                ve_hi.append(max(cc + f / 2.0 for cc in clamped_cs))
                if g.studs_through:
                    z_bot = g.re_z[0] + g.re_f[0]
                    z_top = g.re_z[-1]
                    for cc in clamped_cs:
                        add_mem(
                            "EndVert", "EndVert", ev_desc, prof,
                            xc, cc, z_bot, xc, cc, z_top, f, g.t_frame, "X", "SCAB", sc,
                        )
                else:
                    for j in range(g.n_re - 1):
                        for cc in clamped_cs:
                            add_mem(
                                "EndVert", "EndVert", ev_desc, prof,
                                xc, cc, g.re_z[j] + g.re_f[j], xc, cc, g.re_z[j + 1], f, g.t_frame, "X", "SCAB", sc,
                            )

            if g.studs_through and g.n_re > 2:
                for j in range(1, g.n_re - 1):
                    prof = frame_prof_of(g.re_s[j])
                    cs, f = frame_lines(g.re_s[j] and g.seam_double, g.re_z[j], g.re_f[j])
                    for i in range(g.n_ve - 1):
                        y_lo = ve_hi[i]
                        y_hi = ve_lo[i + 1]
                        if y_hi - y_lo <= EPS:
                            continue
                        for ck in cs:
                            add_mem("EndMidRail", "EndRail", "End mid rail" + seam_tag(g.re_s[j]), prof, xc, y_lo, ck, xc, y_hi, ck, f, g.t_frame, "X", "SCAB", sc)

            if g.diag or g.diag_forced:
                for i in range(g.n_ve - 1):
                    for j in range(g.n_re - 1):
                        if ((i + 1) + (j + 1)) % 2 == 0:
                            z1, z2 = g.re_z[j] + g.re_f[j], g.re_z[j + 1]
                        else:
                            z1, z2 = g.re_z[j + 1], g.re_z[j] + g.re_f[j]
                        y_lo = ve_hi[i]
                        y_hi = ve_lo[i + 1]
                        dw = y_hi - y_lo
                        dh = abs(z2 - z1)
                        if config.smart_wall_framing and (
                            dh < min_diag_h - EPS
                            or dw <= EPS
                            or math.degrees(math.atan2(dh, dw)) < 20.0 - EPS
                        ):
                            skipped_diag.append((dh, math.degrees(math.atan2(dh, max(dw, EPS)))))
                            continue
                        add_mem("EndDiag", "Diag", "End diagonal (angle-cut to bay)", g.frame_prof, xc, y_lo, z1, xc, y_hi, z2, g.m_f, g.t_frame, "X", "SCAB", sc)

        if skipped_diag:
            min_h_seen = min(h for h, _ in skipped_diag)
            min_a_seen = min(a for _, a in skipped_diag)
            skip_msg = (
                f"Shallow wall bays (height {num_txt(min_h_seen)} in, angle {min_a_seen:.1f} deg < 20 deg): "
                "diagonal braces omitted - too flat to cut or brace effectively"
            )
            if skip_msg not in g.warnings:
                g.add_warn(skip_msg)

        # Lid
        if g.has_lid:
            z = g.z_wall_top + g.tl + g.t_cleat / 2.0
            for i in range(g.n_ll):
                y = g.ll_y[i] + g.ll_f[i] / 2.0
                add_mem(
                    "LidCleat", "LidCleat", "Lid long cleat" + (" at panel seam" if g.ll_s[i] else ""),
                    g.lid_seam_prof if g.ll_s[i] else g.lid_prof,
                    0.0, y, z, g.od_l, y, z, g.ll_f[i], g.t_cleat, "Z", "SCAB", 1, g.od_l,
                )
            for j in range(g.n_lx):
                x = g.lx_x[j] + g.lx_f[j] / 2.0
                for i in range(g.n_ll - 1):
                    add_mem(
                        "LidCross", "LidCross", "Lid cross cleat" + (" at panel seam" if g.lx_s[j] else ""),
                        g.lid_seam_prof if g.lx_s[j] else g.lid_prof,
                        x, g.ll_y[i] + g.ll_f[i], z, x, g.ll_y[i + 1], z, g.lx_f[j], g.t_cleat, "Z", "SCAB", 1,
                    )
            if g.ledger_h > 0 and g.j_x:
                lt = lum_t(g.ledger_prof)
                z_led = g.z_clear_top + g.ledger_h / 2.0
                for s in (1, 2):
                    y_led = (g.bo + lt / 2.0) if s == 1 else (g.bo + g.w - lt / 2.0)
                    add_mem(
                        "LidLedger", "LidLedger", "Lid joist bearing ledger (on edge)", g.ledger_prof,
                        g.bo, y_led, z_led, g.bo + g.l, y_led, z_led, g.ledger_h, lt, "Y", "SCAB", 1,
                    )
            z = g.z_clear_top + g.ledger_h + g.joist_d / 2.0
            for jx in g.j_x:
                x = jx + g.t_joist / 2.0
                add_mem("LidJoist", "LidJoist", "Lid joist on edge", JOIST_PROF, x, g.bo, z, x, g.bo + g.w, z, g.joist_d, g.t_joist, "X", "SCAB", 2)

    # Panels
    if g.has_walls:
        seam_on = (f"doubled {g.frame_prof}" if g.seam_double else g.seam_prof) + " frame members"
        nu, nv = len(g.side_u) - 1, len(g.side_v) - 1
        nt = _piece_note(g.side_over, nu, nv, seam_on)
        if config.efficiency_on and g.wall_orient_side and not g.side_over:
            dir_txt = "H (horizontal)" if g.wall_orient_side == "H" else "W (vertical)"
            nt = (nt + "; " if nt else "") + f"sheet long side along {dir_txt}"
        d = "Side wall piece" if nu * nv > 1 else "Side wall"
        for s in (1, 2):
            yc = (g.t_frame + g.ts / 2.0) if s == 1 else (g.od_w - g.t_frame - g.ts / 2.0)
            for a in range(1, len(g.side_u)):
                for b in range(1, len(g.side_v)):
                    add_pnl(
                        "PanelSide", d, g.wall_mat,
                        g.side_v[b] - g.side_v[b - 1], g.side_u[a] - g.side_u[a - 1],
                        g.side_u[a - 1], yc, g.side_v[b - 1], g.side_u[a], yc, g.side_v[b], g.ts, "Y", nt,
                    )

        nu, nv = len(g.end_u) - 1, len(g.end_v) - 1
        nt = _piece_note(g.end_over, nu, nv, seam_on)
        if config.efficiency_on and g.wall_orient_end and not g.end_over:
            dir_txt = "W (horizontal)" if g.wall_orient_end == "H" else "H (vertical)"
            nt = (nt + "; " if nt else "") + f"sheet long side along {dir_txt}"
        d = "End wall piece" if nu * nv > 1 else "End wall"
        for s in (1, 2):
            xc = (g.t_frame + g.ts / 2.0) if s == 1 else (g.od_l - g.t_frame - g.ts / 2.0)
            for a in range(1, len(g.end_u)):
                for b in range(1, len(g.end_v)):
                    add_pnl(
                        "PanelEnd", d, g.wall_mat,
                        g.end_u[a] - g.end_u[a - 1], g.end_v[b] - g.end_v[b - 1],
                        xc, g.end_u[a - 1], g.end_v[b - 1], xc, g.end_u[a], g.end_v[b], g.ts, "X", nt,
                    )

    if g.has_lid:
        nu, nv = len(g.lid_u) - 1, len(g.lid_v) - 1
        nt = _piece_note(g.lid_over, nu, nv, f"{g.lid_seam_prof} frame members")
        d = "Lid panel piece" if nu * nv > 1 else "Lid panel"
        z_lid = g.z_wall_top + g.tl / 2.0
        for a in range(1, len(g.lid_u)):
            for b in range(1, len(g.lid_v)):
                add_pnl(
                    "PanelLid", d, g.lid_mat,
                    g.lid_u[a] - g.lid_u[a - 1], g.lid_v[b] - g.lid_v[b - 1],
                    g.lid_u[a - 1], g.lid_v[b - 1], z_lid, g.lid_u[a], g.lid_v[b], z_lid, g.tl, "Z", nt,
                )

    if g.deck_ply:
        nu, nv = len(g.deck_u) - 1, len(g.deck_v) - 1
        sup_lbl = "skids" if g.no_stringers else "stringers"
        nt = _piece_note(g.deck_over, nu, nv, sup_lbl + (" / blocking" if g.n_blk > 0 else ""))
        d = "Deck sheet piece" if nu * nv > 1 else "Deck sheet"
        z_dk = g.z_deck - g.t_deck / 2.0
        for a in range(1, len(g.deck_u)):
            for b in range(1, len(g.deck_v)):
                add_pnl(
                    "PanelDeck", d, g.deck_mat,
                    g.deck_u[a] - g.deck_u[a - 1], g.deck_v[b] - g.deck_v[b - 1],
                    g.deck_u[a - 1], g.deck_v[b - 1], z_dk, g.deck_u[a], g.deck_v[b], z_dk, g.t_deck, "Z", nt,
                )

    # Runners under everything (FinishBase)
    if g.runners and g.run_y:
        for m in members:
            m.z1 += RUNNER_T
            m.z2 += RUNNER_T
        for p in panels:
            p.z1 += RUNNER_T
            p.z2 += RUNNER_T
        for n in notches:
            n.z += RUNNER_T
        z_r = RUNNER_T / 2.0
        for ry in g.run_y:
            add_mem("Runner", "Runner", "Runner", RUNNER_PROF, 0.0, ry, z_r, g.od_l, ry, z_r, RUNNER_W, RUNNER_T, "Z", "OVER", 0, 0.0, "SKID")

    return members, panels, notches
