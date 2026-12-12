"""Load-based member sizing and deck-length snapping ported from LoadSizing.bas."""
from __future__ import annotations

import copy
import math

from .catalog import (
    FIT_EPS,
    apply_skid_build,
    apply_str_choice,
    canon_option,
    ceil_t,
    floor_t,
    num_txt,
    opt_key,
    stock_lens_for,
)
from .models import CrateGeom, JobSpec, ShopConfig, StockCatalog
from .validation import weight_input, weight_needs_attention


def _allow_fb(config: ShopConfig) -> float:
    fb = config.member_fb if (config.member_fb and config.member_fb > 0) else 875.0
    sf = config.safety_factor if (config.safety_factor and config.safety_factor > 0) else 2.0
    return fb / sf


def load_weight(job: JobSpec) -> tuple[bool, float]:
    ok, lb, cls = weight_input(job.product_weight_lb)
    if not ok or lb <= 0 or weight_needs_attention(cls):
        return False, 0.0
    return True, lb


def load_sizing_on(job: JobSpec, config: ShopConfig) -> tuple[bool, float, str]:
    if not config.efficiency_on:
        return False, 0.0, ""
    if (config.load_sizing or "").strip().upper() != "YES":
        return False, 0.0, ""
    ok, lb = load_weight(job)
    if not ok:
        return False, 0.0, ""
    if config.tier_wa and config.tier_wa > 0 and lb > config.tier_wa:
        return False, 0.0, "weight over tier A max - house tiers apply"
    return True, lb, ""


def deck_stress(g: CrateGeom, lb: float, n_str: int, n_deck: int, n_skid: int = 0) -> float:
    if g.deck_ply or n_deck < 2 or g.l <= 0 or g.w <= 0:
        return 0.0
    if g.no_stringers:
        if n_skid < 2:
            return 0.0
        q = lb / (g.l * g.w)
        span = (g.od_l - g.s_f) / (n_skid - 1)
        gap = max(0.0, (g.w - n_deck * g.d_f) / (n_deck - 1))
        trib = g.d_f + gap
        moment = q * trib * (span ** 2) / 8.0
        s_mod = g.d_f * (g.t_deck ** 2) / 6.0
        return (moment / s_mod) if s_mod > 0 else 0.0
    if n_str < 2:
        return 0.0
    q = lb / (g.l * g.w)
    span = (g.w - g.st_f) / (n_str - 1)
    gap = max(0.0, (g.l - n_deck * g.d_f) / (n_deck - 1))
    trib = g.d_f + gap
    moment = q * trib * (span ** 2) / 8.0
    s_mod = g.d_f * (g.t_deck ** 2) / 6.0
    return (moment / s_mod) if s_mod > 0 else 0.0


def str_stress(g: CrateGeom, lb: float, n_skid: int, n_str: int) -> float:
    if g.no_stringers or n_skid < 2 or n_str < 2 or g.l <= 0 or g.w <= 0:
        return 0.0
    q = lb / (g.l * g.w)
    span = (g.od_l - g.s_f) / (n_skid - 1)
    trib = (g.w - g.st_f) / (n_str - 1)
    moment = q * trib * (span ** 2) / 8.0
    s_mod = g.st_f * (g.t_str ** 2) / 6.0
    return (moment / s_mod) if s_mod > 0 else 0.0


def skid_stress(g: CrateGeom, lb: float, n_skid: int) -> float:
    if not g.four_way or n_skid < 2 or g.od_l <= 0 or g.od_w <= 0:
        return 0.0
    pitch = (g.od_l - g.s_f) / (n_skid - 1)
    p = min(lb, lb * pitch / g.od_l)
    wl = p / g.od_w
    moment = wl * (g.od_w ** 2) / 32.0
    if g.skid_solid:
        s_mod = g.s_f * ((g.h_skid - g.notch_d) ** 2) / 6.0
    else:
        s_mod = (g.n_ply - 1) * g.s_f * (g.ply_t ** 2) / 6.0
    return 1e9 if s_mod <= 1e-6 else (moment / s_mod)


def margin_of(g: CrateGeom, config: ShopConfig, lb: float, n_skid: int, n_str: int, n_deck: int) -> tuple[float, str]:
    fa = _allow_fb(config)
    checks = [
        (deck_stress(g, lb, n_str, n_deck, n_skid=n_skid), "deck boards"),
        (str_stress(g, lb, n_skid, n_str), "stringers"),
        (skid_stress(g, lb, n_skid), "skids at the 4-way notches"),
    ]
    worst = 0.0
    gov = ""
    for val, name in checks:
        if val > worst:
            worst = val
            gov = name
    if worst <= 0:
        return 99.0, ""
    return fa / worst, gov


def strength_margin(g: CrateGeom, job: JobSpec, config: ShopConfig) -> tuple[float, str]:
    ok, lb = load_weight(job)
    if not ok:
        return 0.0, ""
    return margin_of(g, config, lb, g.n_skid, g.n_str, g.n_deck)


def _parse_csv(s: str) -> list[str]:
    out: list[str] = []
    seen: set[str] = set()
    for part in (s or "").replace(";", ",").split(","):
        it = part.strip()
        if it and opt_key(it) not in seen:
            seen.add(opt_key(it))
            out.append(it)
    return out


def _build_skid_candidates(g: CrateGeom, job: JobSpec, config: ShopConfig) -> list[str]:
    if not job.opt_skid.strip() and not job.skid_build_legacy.strip():
        out: list[str] = []
        seen: set[str] = set()
        for raw in _parse_csv(config.auto_skid_list):
            canon = canon_option("opt_skid", raw)
            if canon and opt_key(canon) not in seen:
                seen.add(opt_key(canon))
                out.append(canon)
        if out:
            return out
    return [g.skid_build]


def _build_str_candidates(g: CrateGeom, job: JobSpec, config: ShopConfig) -> list[tuple[str, bool]]:
    if job.opt_str_prof.strip().lower() in ("(none)", "none"):
        return [("(none)", False)]
    if not job.opt_str_prof.strip() and not job.opt_str_orient.strip():
        out: list[tuple[str, bool]] = []
        for raw in _parse_csv(config.auto_str_list):
            p = raw.split(" ")[0]
            canon = canon_option("opt_strprof", p)
            if canon:
                out.append((canon, "on edge" in raw.lower()))
        if out:
            return out
    return [(g.str_prof, g.str_on_edge)]


def _member_volume(g: CrateGeom, n_sk: int, n_st: int, n_dk: int) -> float:
    deck_len = g.l if g.no_stringers else g.w
    str_vol = 0.0 if g.no_stringers else (n_st * g.od_l * g.st_f * g.t_str)
    return (
        n_sk * g.od_w * g.n_ply * g.ply_t * g.s_f
        + str_vol
        + n_dk * deck_len * g.d_f * g.t_deck
    )


def load_size_choose(g: CrateGeom, job: JobSpec, config: ShopConfig) -> None:
    g.ls_on = False
    g.ls_n_skid = 0
    g.ls_n_str = 0
    g.ls_n_deck = 0
    g.ls_margin = 0.0
    g.ls_gov = ""
    on, lb, why = load_sizing_on(job, config)
    if not on:
        if why:
            g.add_note(f"Load sizing off: {why}")
        return

    fb = config.member_fb if (config.member_fb and config.member_fb > 0) else 875.0
    sf = config.safety_factor if (config.safety_factor and config.safety_factor > 0) else 2.0
    skids = _build_skid_candidates(g, job, config)
    strs = _build_str_candidates(g, job, config)

    hs = copy.copy(g)
    n_sk_h = max(3, ceil_t((g.od_l - g.s_f) / g.p_skid) + 1)
    n_st_h = 0 if g.no_stringers else max(3, ceil_t((g.w - g.st_f) / g.s_str) + 1)
    deck_span_h = g.w if g.no_stringers else g.l
    n_dk_h = 0 if g.deck_ply else floor_t((deck_span_h + g.g_min) / (g.d_f + g.g_min))
    m_h, gov_h = margin_of(hs, config, lb, n_sk_h, n_st_h, n_dk_h)
    v_house = _member_volume(hs, n_sk_h, n_st_h, n_dk_h)

    span_max = config.skid_span_max or 0.0
    fork_h = config.fork_h_min or 0.0
    gap_min = config.fork_gap_min or 0.0
    tine = (config.fork_tine_w or 0.0) + (config.fork_tine_clear or 0.0)
    g_load = config.deck_gap_load_max if (config.deck_gap_load_max and config.deck_gap_load_max > 0) else g.g_min
    if g.g_max_set and g.g_max < g_load:
        g_load = g.g_max
    rise_max = max(0.0, config.load_size_max_rise) if config.load_size_max_rise is not None else -1.0
    near_lim = config.near_limit if (config.near_limit and config.near_limit > 0) else 1.15

    have_best = False
    best_v = 9e99
    best_pcs = 9999
    best_m = 0.0
    best_tuple = ("", "", False, 0, 0, 0, "")

    for sb in skids:
        for sp, se in strs:
            t = copy.copy(g)
            apply_skid_build(t, sb)
            apply_str_choice(t, sp, se)
            if rise_max >= 0 and (t.h_skid + t.t_str) > (hs.h_skid + hs.t_str) + rise_max + 0.001:
                continue
            if fork_h > 0 and t.h_skid < fork_h - 0.001:
                continue
            if t.four_way and t.skid_solid and t.notch_d > t.h_skid - 2.0 + 0.001:
                continue
            if t.four_way and not t.skid_solid and t.n_ply < 2:
                continue
            if not t.no_stringers and t.w < 3.0 * t.st_f:
                continue

            n_sk_max = max(3, ceil_t((t.od_l - t.s_f) / t.p_skid) + 1)
            st_candidates = [0] if t.no_stringers else range(3, max(3, ceil_t((t.w - t.st_f) / t.s_str) + 1) + 1)
            deck_span_t = t.w if t.no_stringers else t.l
            if t.deck_ply:
                n_dk_max = n_dk_min = 0
            else:
                n_dk_max = floor_t((deck_span_t + t.g_min) / (t.d_f + t.g_min))
                n_dk_min = max(2, ceil_t((deck_span_t + g_load) / (t.d_f + g_load)))
                if n_dk_min > n_dk_max:
                    n_dk_min = n_dk_max

            for n_st in st_candidates:
                for n_sk in range(2, n_sk_max + 1):
                    clear = (t.od_l - n_sk * t.s_f) / (n_sk - 1)
                    if clear < 0.5:
                        continue
                    if span_max > 0 and clear > span_max + 0.001:
                        continue
                    if gap_min > 0 and clear < gap_min - 0.001:
                        continue
                    if tine > 0 and n_sk == 2 and clear < 2.0 * tine - 0.001:
                        continue
                    if tine > 0 and clear < tine - 0.001:
                        continue
                    if margin_of(t, config, lb, n_sk, n_st, 0)[0] < 1.0:
                        continue

                    n_dk = 0
                    if not t.deck_ply:
                        found_dk = False
                        for cand_dk in range(n_dk_min, n_dk_max + 1):
                            if margin_of(t, config, lb, n_sk, n_st, cand_dk)[0] >= 1.0:
                                n_dk = cand_dk
                                found_dk = True
                                break
                        if not found_dk:
                            continue

                    m, gv = margin_of(t, config, lb, n_sk, n_st, n_dk)
                    v = _member_volume(t, n_sk, n_st, n_dk)
                    pcs = n_sk + n_st + n_dk
                    if (
                        not have_best
                        or v < best_v - 0.001
                        or (abs(v - best_v) <= 0.001 and pcs < best_pcs)
                        or (abs(v - best_v) <= 0.001 and pcs == best_pcs and m > best_m + 1e-6)
                    ):
                        have_best = True
                        best_v = v
                        best_pcs = pcs
                        best_m = m
                        best_tuple = (sb, sp, se, n_sk, n_st, n_dk, gv)
                    break

    if not have_best:
        g.add_warn(
            f"Load sizing: no listed skid / stringer option carries {num_txt(lb)} lb at safety factor "
            f"{sf:g} - house style kept, engineer it"
        )
        g.ls_margin = m_h
        g.ls_gov = gov_h
        final_m, final_gov = m_h, gov_h
    elif m_h >= 1.0 and best_v >= v_house - 0.5:
        g.add_note(
            f"Load sizing: house style is the lightest option that carries {num_txt(lb)} lb "
            f"(strength margin {m_h:.2f})"
        )
        g.ls_margin = m_h
        g.ls_gov = gov_h
        final_m, final_gov = m_h, gov_h
    else:
        sb, sp, se, best_n_sk, best_n_st, best_n_dk, best_gov = best_tuple
        apply_skid_build(g, sb)
        apply_str_choice(g, sp, se)
        g.ls_on = True
        g.ls_n_skid = best_n_sk
        g.ls_n_str = best_n_st
        g.ls_n_deck = best_n_dk
        g.ls_margin = best_m
        g.ls_gov = best_gov
        str_part = "no stringers (deck on skids)" if g.no_stringers else f"{best_n_st} x {sp}{' on edge' if se else ' flat'} stringers"
        msg = (
            f"Load sizing ({num_txt(lb)} lb, safety factor {sf:g}, {fb:g} psi - shop defaults, confirm): "
            f"{best_n_sk} x {sb} skids, {str_part}"
        )
        if not g.deck_ply and best_n_dk > 0:
            msg += f", {best_n_dk} deck boards"
        msg += f"; strength margin {best_m:.2f} ({best_gov})"
        if m_h < 1.0:
            msg += f" - house style was below the limit (margin {m_h:.2f})"
        g.add_note(msg)
        final_m, final_gov = best_m, best_gov

    if 0 < final_m < near_lim:
        g.add_warn(
            f"Load sizing: {final_gov} near the limit (strength margin {final_m:.2f} at safety factor {sf:g})"
        )


def load_size_apply_counts(g: CrateGeom) -> None:
    if g.ls_n_skid >= 2:
        g.n_skid = g.ls_n_skid
    if g.no_stringers:
        g.n_str = 0
    elif g.ls_n_str >= 3:
        g.n_str = g.ls_n_str
    if not g.deck_ply and g.ls_n_deck >= 2:
        g.n_deck = g.ls_n_deck


def _parse_allow_lens(s: str) -> list[float]:
    if not (s or "").strip() or s.strip().lower() == "off":
        return []
    out: list[float] = []
    for part in s.replace(";", ",").replace(" ", ",").split(","):
        part = part.strip()
        if not part:
            continue
        try:
            v = float(part)
            if v > 0 and not any(abs(v - x) < FIT_EPS for x in out):
                out.append(v)
        except ValueError:
            pass
    return sorted(out)


def _deck_alloc(cut_l: float, n_deck: int, lens: list[float], kerf: float) -> float:
    best = 9e99
    for L in lens:
        if L + FIT_EPS >= cut_l:
            cnt = floor_t((L + kerf) / (cut_l + kerf)) if (cut_l + kerf) > 0 else 1
            if cnt > 0:
                boards = ceil_t(n_deck / cnt)
                alloc = boards * L
                if alloc < best:
                    best = alloc
    return best


def snap_deck_length(g: CrateGeom, job: JobSpec, config: ShopConfig, catalog: StockCatalog) -> None:
    g.snap_cut = 0.0
    if not config.efficiency_on or g.deck_ply or g.n_deck < 1:
        return
    tol = config.snap_tol
    if tol is None or tol <= 0:
        return
    stp = g.cut_q if g.cut_q > 0 else 0.0625
    kerf = max(0.0, float(job.kerf_in or 0.0))
    allow = _parse_allow_lens(config.nest_stock_lens)
    lens = stock_lens_for(g.deck_prof, catalog, allow or None)
    if not lens:
        return
    base = g.deck_len
    best_alloc = _deck_alloc(base, g.n_deck, lens, kerf)
    d = stp
    while d <= tol + 1e-6:
        new_alloc = _deck_alloc(base - d, g.n_deck, lens, kerf)
        if new_alloc < best_alloc - 0.001:
            g.deck_len = base - d
            if g.no_stringers:
                g.deck_x0 = g.deck_x0 + d / 2.0
            else:
                g.deck_y0 = g.deck_y0 + d / 2.0
            g.snap_cut = d
            g.add_note(
                f"Deck boards cut {num_txt(d)} in short ({num_txt(d / 2.0)} in clear each side, "
                f"inside size unchanged) so more fit per stock board (SnapTol {num_txt(tol)})"
            )
            return
        d += stp
