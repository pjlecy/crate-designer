"""1D cut-from-stock lumber nesting ported from StockNest.bas."""
from __future__ import annotations

from .catalog import FIT_EPS, lumber_price, norm_key
from .models import BoardPlan, LumberBomLine, LumberNestResult, ShopConfig, StockCatalog

COST_EPS = 0.005
KNAPSACK_NODE_CAP = 20000


def nominal_bf(prof: str, len_in: float) -> float:
    p = norm_key(prof)
    if "x" not in p:
        return 0.0
    parts = p.split("x", 1)
    try:
        a = float(parts[0])
        b = float(parts[1])
        if a > 0 and b > 0:
            return a * b * len_in / 144.0
    except ValueError:
        pass
    return 0.0


def parse_len_list(s: str) -> list[float]:
    if not (s or "").strip():
        return []
    raw = s.strip().replace(";", ",").replace(" ", ",")
    out: list[float] = []
    for part in raw.split(","):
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


def board_used(cuts: list[float], kerf: float) -> float:
    valid = [c for c in cuts if c > 0]
    if not valid:
        return 0.0
    return sum(valid) + (len(valid) - 1) * kerf


def _run_next_fit_single(L: float, cuts_desc: list[float], kerf: float) -> list[tuple[float, list[float]]]:
    boards: list[list[float]] = []
    rem = 0.0
    for c in cuts_desc:
        if boards and c + kerf <= rem + FIT_EPS:
            boards[-1].append(c)
            rem -= c + kerf
        else:
            boards.append([c])
            rem = L - c
    return [(L, pcs) for pcs in boards]


def _run_next_fit_mixed(lens: list[float], cuts_desc: list[float], kerf: float) -> list[tuple[float, list[float]]]:
    boards: list[tuple[float, list[float]]] = []
    rem = 0.0
    for c in cuts_desc:
        if boards and c + kerf <= rem + FIT_EPS:
            boards[-1][1].append(c)
            rem -= c + kerf
        else:
            fitting = [L for L in lens if L + FIT_EPS >= c]
            if not fitting:
                continue
            L = min(fitting)
            boards.append((L, [c]))
            rem = L - c
    return boards


def nest_rev_ac(cuts: list[float], lens: list[float], kerf: float) -> list[tuple[float, list[float]]]:
    """Replica of Rev AC next-fit decreasing (single-best vs mixed)."""
    if not cuts or not lens:
        return []
    max_l = max(lens)
    s = sorted([c for c in cuts if 0 < c <= max_l + FIT_EPS], reverse=True)
    if not s:
        return []
    max_s = s[0]

    best_n = 9999
    best_a = 9e99
    best_l = 0.0
    for L in lens:
        if L + FIT_EPS >= max_s:
            cand = _run_next_fit_single(L, s, kerf)
            nb = len(cand)
            a = nb * L
            if nb < best_n or (nb == best_n and a < best_a - FIT_EPS) or (nb == best_n and abs(a - best_a) <= FIT_EPS and L < best_l):
                best_n = nb
                best_a = a
                best_l = L

    mixed = _run_next_fit_mixed(lens, s, kerf)
    m_n = len(mixed)
    m_a = sum(b[0] for b in mixed)
    if m_n > 0 and (best_n >= 9999 or m_n < best_n or (m_n == best_n and m_a < best_a - FIT_EPS)):
        return mixed
    if best_n < 9999:
        return _run_next_fit_single(best_l, s, kerf)
    return []


def _build_ffd(cuts_desc: list[float], L: float, kerf: float) -> list[tuple[float, list[float]]]:
    boards: list[list[float]] = []
    rems: list[float] = []
    for c in cuts_desc:
        placed = False
        for idx in range(len(boards)):
            if c + kerf <= rems[idx] + FIT_EPS:
                boards[idx].append(c)
                rems[idx] -= c + kerf
                placed = True
                break
        if not placed:
            boards.append([c])
            rems.append(L - c)
    return [(L, pcs) for pcs in boards]


def _remaining_upper(sizes: list[float], cnt: list[int], idx: int, kerf: float, room: float, has_prev: bool) -> float:
    if room <= 0:
        return 0.0
    pieces = sum(cnt[idx:])
    if pieces <= 0:
        return 0.0
    sum_len = sum(cnt[i] * sizes[i] for i in range(idx, len(sizes)))
    kerfs = pieces if has_prev else (pieces - 1)
    max_add = sum_len + kerfs * kerf
    return max_add if max_add <= room + FIT_EPS else room


def _dfs_knapsack(rem_pcs: list[float], must_p: float, L: float, kerf: float) -> tuple[float, list[float]] | None:
    # Group into descending unique sizes
    groups: list[tuple[float, int]] = []
    for p in rem_pcs:
        placed = False
        for i, (sz, c) in enumerate(groups):
            if abs(sz - p) < FIT_EPS:
                groups[i] = (sz, c + 1)
                placed = True
                break
        if not placed:
            groups.append((p, 1))
    groups.sort(key=lambda x: x[0], reverse=True)
    sizes = [g[0] for g in groups]
    cnt = [g[1] for g in groups]
    n_sz = len(sizes)

    must_idx = -1
    for i, sz in enumerate(sizes):
        if abs(sz - must_p) < FIT_EPS:
            must_idx = i
            break
    if must_idx < 0:
        return None

    best_used = 0.0
    best_pick: list[int] | None = None
    pick = [0] * n_sz
    nodes = 0

    def recur(idx: int, used: float, k: int) -> None:
        nonlocal best_used, best_pick, nodes
        if nodes >= KNAPSACK_NODE_CAP:
            return
        if idx >= n_sz:
            if used > best_used + FIT_EPS:
                best_used = used
                best_pick = list(pick)
            return
        bound = used + _remaining_upper(sizes, cnt, idx, kerf, L - used, k > 0)
        if bound <= best_used + FIT_EPS:
            return
        for take in range(cnt[idx] + 1):
            nodes += 1
            if nodes >= KNAPSACK_NODE_CAP:
                return
            if take == 0:
                new_used = used
            else:
                new_used = used + (kerf if k > 0 else 0.0) + take * sizes[idx] + (take - 1) * kerf
            if new_used > L + FIT_EPS:
                break
            pick[idx] = take
            recur(idx + 1, new_used, k + take)

    for take in range(1, cnt[must_idx] + 1):
        start_used = take * sizes[must_idx] + (take - 1) * kerf
        if start_used > L + FIT_EPS:
            break
        for i in range(n_sz):
            pick[i] = 0
        pick[must_idx] = take
        recur(must_idx + 1, start_used, take)

    if best_pick is None or best_used <= 0:
        return None
    out_cuts: list[float] = []
    for sz, c in zip(sizes, best_pick):
        out_cuts.extend([sz] * c)
    return best_used, out_cuts


def _build_knapsack(cuts_desc: list[float], lens: list[float], costs: list[float], kerf: float) -> list[tuple[float, list[float]]]:
    rem = sorted(cuts_desc, reverse=True)
    plan: list[tuple[float, list[float]]] = []
    while rem:
        p = rem[0]
        best_l = 0.0
        best_score = 9e99
        best_used = 0.0
        best_cuts: list[float] = []
        for L, cost in zip(lens, costs):
            if L + FIT_EPS >= p:
                res = _dfs_knapsack(rem, p, L, kerf)
                if res is not None:
                    t_used, t_cuts = res
                    score = cost / t_used
                    if best_l == 0.0 or score < best_score - FIT_EPS or (abs(score - best_score) <= FIT_EPS and t_used > best_used + FIT_EPS):
                        best_l = L
                        best_score = score
                        best_used = t_used
                        best_cuts = t_cuts
        if best_l <= 0:
            return []
        plan.append((best_l, best_cuts))
        for v in best_cuts:
            for idx, r_val in enumerate(rem):
                if abs(r_val - v) < FIT_EPS:
                    rem.pop(idx)
                    break
        rem.sort(reverse=True)
    return plan


def _apply_downsize(
    plan: list[tuple[float, list[float]]], lens: list[float], costs: list[float], kerf: float
) -> list[tuple[float, list[float]]]:
    out: list[tuple[float, list[float]]] = []
    for orig_l, pcs in plan:
        used = board_used(pcs, kerf)
        best_j = -1
        best_cost = 0.0
        for j, (L, cost) in enumerate(zip(lens, costs)):
            if used <= L + FIT_EPS:
                if best_j < 0 or cost < best_cost - FIT_EPS or (abs(cost - best_cost) <= FIT_EPS and L < lens[best_j]):
                    best_j = j
                    best_cost = cost
        out.append((lens[best_j] if best_j >= 0 else orig_l, list(pcs)))
    return out


def _plan_metrics(plan: list[tuple[float, list[float]]], lens: list[float], costs: list[float]) -> tuple[float, float, int]:
    tot_cost = 0.0
    tot_alloc = 0.0
    for b_len, _ in plan:
        tot_alloc += b_len
        for L, cost in zip(lens, costs):
            if abs(L - b_len) < FIT_EPS:
                tot_cost += cost
                break
    return tot_cost, tot_alloc, len(plan)


def _plan_better(p_m: tuple[float, float, int], best_m: tuple[float, float, int] | None) -> bool:
    if best_m is None:
        return True
    if p_m[0] < best_m[0] - COST_EPS:
        return True
    if p_m[0] > best_m[0] + COST_EPS:
        return False
    if p_m[1] < best_m[1] - FIT_EPS:
        return True
    if p_m[1] > best_m[1] + FIT_EPS:
        return False
    return p_m[2] < best_m[2]


def nest_best(
    cuts: list[float], lens: list[float], costs: list[float], kerf: float
) -> list[tuple[float, list[float]]]:
    """Cost-optimal 1D stock nest comparing FFD, DFS knapsack, and Rev AC next-fit."""
    if not cuts or not lens:
        return []
    max_l = max(lens)
    s = sorted([c for c in cuts if 0 < c <= max_l + FIT_EPS], reverse=True)
    if not s:
        return []
    max_s = s[0]

    candidates: list[list[tuple[float, list[float]]]] = []
    for L in lens:
        if L + FIT_EPS >= max_s:
            cand = _build_ffd(s, L, kerf)
            if cand:
                candidates.append(cand)
    knap = _build_knapsack(s, lens, costs, kerf)
    if knap:
        candidates.append(knap)
    ac = nest_rev_ac(s, lens, kerf)
    if ac:
        candidates.append(ac)

    best_plan: list[tuple[float, list[float]]] | None = None
    best_m: tuple[float, float, int] | None = None
    for cand in candidates:
        down = _apply_downsize(cand, lens, costs, kerf)
        m = _plan_metrics(down, lens, costs)
        if _plan_better(m, best_m):
            best_m = m
            best_plan = down

    if not best_plan:
        return []
    # Sort cuts descending within each board, then boards descending by length then used_in
    sorted_plan = [(b_len, sorted(pcs, reverse=True)) for b_len, pcs in best_plan]
    sorted_plan.sort(key=lambda b: (b[0], board_used(b[1], kerf)), reverse=True)
    return sorted_plan


def plan_lumber_stock(
    lumber_bom: list[LumberBomLine], catalog: StockCatalog, config: ShopConfig, kerf: float
) -> dict[str, LumberNestResult]:
    use_best = config.efficiency_on and (config.nest_stock_lens or "").strip().lower() != "off"
    allow_lens = parse_len_list(config.nest_stock_lens) if use_best else []

    by_prof: dict[str, list[LumberBomLine]] = {}
    for line in lumber_bom:
        if line.profile and line.cut_in > 0 and line.qty > 0:
            by_prof.setdefault(line.profile, []).append(line)

    results: dict[str, LumberNestResult] = {}
    for prof in sorted(by_prof):
        lines = by_prof[prof]
        all_cuts: list[float] = []
        for ln in lines:
            all_cuts.extend([ln.cut_in] * ln.qty)

        # Candidate stock lengths deduplicated by length, keeping lowest positive unit_cost
        lens: list[float] = []
        raw_costs: list[float] = []
        max_rate = 0.0
        has_priced = False
        for row in catalog.lumber:
            if norm_key(row.profile) == norm_key(prof) and row.active and row.length_in > 0:
                if allow_lens and not any(abs(a - row.length_in) < 0.01 for a in allow_lens):
                    continue
                p = float(row.unit_cost) if (row.unit_cost is not None and row.unit_cost > 0) else 0.0
                existing_idx = next((idx for idx, existing in enumerate(lens) if abs(existing - row.length_in) < FIT_EPS), -1)
                if existing_idx >= 0:
                    if p > 0 and (raw_costs[existing_idx] <= 0 or p < raw_costs[existing_idx]):
                        raw_costs[existing_idx] = p
                else:
                    lens.append(row.length_in)
                    raw_costs.append(p)
        for L, p in zip(lens, raw_costs):
            if p > 0:
                max_rate = max(max_rate, p / L)
                has_priced = True

        # TBD penalty 3x dearest rate
        eff_costs: list[float] = []
        for L, c in zip(lens, raw_costs):
            if c > 0:
                eff_costs.append(c)
            else:
                eff_costs.append(L * max_rate * 3.0 if has_priced else L)

        max_len = max(lens) if lens else 0.0
        fitting_cuts = [c for c in all_cuts if c <= max_len + FIT_EPS] if max_len > 0 else []
        exceeds = [(ln.desc, ln.cut_in, ln.qty) for ln in lines if max_len <= 0 or ln.cut_in > max_len + FIT_EPS]

        if fitting_cuts and lens:
            if use_best:
                plan = nest_best(fitting_cuts, lens, eff_costs, kerf)
                method = "best"
            else:
                plan = nest_rev_ac(fitting_cuts, lens, kerf)
                method = "rev_ac"
        else:
            plan = []
            method = "best" if use_best else "rev_ac"

        boards: list[BoardPlan] = []
        tot_alloc = tot_used = tot_bf = tot_cost = 0.0
        tbd_cnt = 0
        for b_len, pcs in plan:
            used = board_used(pcs, kerf)
            rem = max(0.0, b_len - used)
            price = lumber_price(prof, b_len, catalog)
            if price > 0:
                tot_cost += price
                uc: float | None = price
            else:
                tbd_cnt += 1
                uc = None
            tot_alloc += b_len
            tot_used += used
            tot_bf += nominal_bf(prof, b_len)
            boards.append(
                BoardPlan(
                    profile=prof,
                    stock_len_in=b_len,
                    cuts=pcs,
                    used_in=round(used, 4),
                    remnant_in=round(rem, 4),
                    unit_cost=uc,
                )
            )

        rem_tot = max(0.0, tot_alloc - tot_used)
        waste = (rem_tot / tot_alloc) if tot_alloc > 0 else 0.0
        uniq_lens = {round(b.stock_len_in, 4) for b in boards}
        if not boards:
            pref = ""
        elif len(uniq_lens) == 1:
            v = next(iter(uniq_lens))
            pref = f"{int(round(v))}" if abs(v - round(v)) < FIT_EPS else f"{v:g}"
        else:
            pref = "Mixed"

        results[prof] = LumberNestResult(
            profile=prof,
            boards=boards,
            exceeds_cuts=exceeds,
            total_boards=len(boards),
            allocated_in=round(tot_alloc, 4),
            used_in=round(tot_used, 4),
            remnant_in=round(rem_tot, 4),
            waste_pct=waste,
            pref_stock=pref,
            board_feet=round(tot_bf, 2),
            priced_cost=round(tot_cost, 2),
            tbd_boards=tbd_cnt,
            method=method,
        )
    return results
