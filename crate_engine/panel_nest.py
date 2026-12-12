"""2D panel sheet nesting (grid, shelf, MaxRects + strong-axis locks) ported from PanelTools.bas."""
from __future__ import annotations

import math

from .catalog import canonical_sheet, sheet_price
from .models import PanelBomLine, PanelNestResult, SheetCut, SheetPlan, ShopConfig, StockCatalog


def grid_pcs(sw: float, sh: float, w: float, h: float, kerf: float) -> int:
    if w <= 0 or h <= 0 or sw <= 0 or sh <= 0:
        return 0
    a = int((sw + kerf) / (w + kerf) + 1e-9)
    b = int((sh + kerf) / (h + kerf) + 1e-9)
    c = int((sw + kerf) / (h + kerf) + 1e-9)
    d = int((sh + kerf) / (w + kerf) + 1e-9)
    return max(a * b, c * d)


def _piece_lock(note: str, efficiency_on: bool) -> int:
    if not efficiency_on:
        return 0
    nl = (note or "").lower()
    if "sheet long side along w" in nl:
        return 1
    if "sheet long side along h" in nl:
        return 2
    return 0


def _lock_allows(lk: int, rotated: bool, sw: float, sh: float) -> bool:
    if lk == 0 or abs(sw - sh) < 0.001:
        return True
    if lk == 1:
        return rotated if sh > sw else (not rotated)
    if lk == 2:
        return (not rotated) if sh > sw else rotated
    return True


def _nest_sheets_shelf(
    pieces: list[tuple[float, float, str, int, int]],
    sw: float,
    sh: float,
    kerf: float,
    use_grid: bool,
    mat: str,
    locks_on: bool,
) -> list[SheetPlan]:
    n = len(pieces)
    if n <= 0:
        return []
    if use_grid:
        w0, h0 = pieces[0][0], pieces[0][1]
        a = int((sw + kerf) / (w0 + kerf) + 1e-9)
        b = int((sh + kerf) / (h0 + kerf) + 1e-9)
        c = int((sw + kerf) / (h0 + kerf) + 1e-9)
        d = int((sh + kerf) / (w0 + kerf) + 1e-9)
        if c * d > a * b:
            ow, oh, nc, nr = h0, w0, c, d
        else:
            ow, oh, nc, nr = w0, h0, a, b
        if nc * nr <= 0:
            return []
        out: list[SheetPlan] = []
        placed = 0
        s_no = 0
        while placed < n:
            s_no += 1
            cuts: list[SheetCut] = []
            used = 0.0
            for j in range(nr):
                for i in range(nc):
                    if placed >= n:
                        break
                    _, _, desc, bom_line, _ = pieces[placed]
                    placed += 1
                    used += ow * oh
                    cuts.append(SheetCut(mat, desc, ow, oh, bom_line, i * (ow + kerf), j * (oh + kerf)))
                if placed >= n:
                    break
            out.append(SheetPlan(mat, s_no, sw, sh, cuts, used, max(0.0, sw * sh - used)))
        return out

    left = [True] * n
    placed = 0
    guard = 0
    s_no = 0
    out_sheets: list[SheetPlan] = []
    while placed < n and guard < n + 5:
        guard += 1
        s_no += 1
        free_h = sh
        used = 0.0
        progress = False
        cuts = []
        while placed < n:
            best = -1
            best_h = -1.0
            best_w = 0.0
            ow = oh = 0.0
            for i, (pw, ph, _, _, lk) in enumerate(pieces):
                if not left[i]:
                    continue
                if pw <= sw + 0.0001 and ph <= free_h + 0.0001 and (not locks_on or _lock_allows(lk, False, sw, sh)):
                    if ph > best_h + 1e-7 or (abs(ph - best_h) < 1e-7 and pw > best_w):
                        best, best_h, best_w, ow, oh = i, ph, pw, pw, ph
                if ph <= sw + 0.0001 and pw <= free_h + 0.0001 and (not locks_on or _lock_allows(lk, True, sw, sh)):
                    if pw > best_h + 1e-7 or (abs(pw - best_h) < 1e-7 and ph > best_w):
                        best, best_h, best_w, ow, oh = i, pw, ph, ph, pw
            if best < 0:
                break
            shelf_h = best_h
            y_pos = sh - free_h
            left[best] = False
            placed += 1
            progress = True
            used += ow * oh
            cuts.append(SheetCut(mat, pieces[best][2], ow, oh, pieces[best][3], 0.0, y_pos))
            x_pos = ow + kerf
            free_w = sw - x_pos
            while True:
                best2 = -1
                best_w2 = 0.0
                ow2 = oh2 = 0.0
                for i, (pw, ph, _, _, lk) in enumerate(pieces):
                    if not left[i]:
                        continue
                    if pw <= free_w + 0.0001 and ph <= shelf_h + 0.0001 and (not locks_on or _lock_allows(lk, False, sw, sh)):
                        if pw > best_w2:
                            best2, best_w2, ow2, oh2 = i, pw, pw, ph
                    if ph <= free_w + 0.0001 and pw <= shelf_h + 0.0001 and (not locks_on or _lock_allows(lk, True, sw, sh)):
                        if ph > best_w2:
                            best2, best_w2, ow2, oh2 = i, ph, ph, pw
                if best2 < 0:
                    break
                left[best2] = False
                placed += 1
                used += ow2 * oh2
                cuts.append(SheetCut(mat, pieces[best2][2], ow2, oh2, pieces[best2][3], x_pos, y_pos))
                x_pos += ow2 + kerf
                free_w = sw - x_pos
            free_h = free_h - shelf_h - kerf
            if free_h < 0.01:
                break
        out_sheets.append(SheetPlan(mat, s_no, sw, sh, cuts, used, max(0.0, sw * sh - used)))
        if not progress:
            break
    return out_sheets


def _nest_max_rects(
    pieces: list[tuple[float, float, str, int, int]],
    sw: float,
    sh: float,
    kerf: float,
    mat: str,
    locks_on: bool,
) -> list[SheetPlan]:
    n = len(pieces)
    if n <= 0:
        return []
    for pw, ph, _, _, lk in pieces:
        ok0 = pw <= sw + 0.0001 and ph <= sh + 0.0001 and (not locks_on or _lock_allows(lk, False, sw, sh))
        ok1 = ph <= sw + 0.0001 and pw <= sh + 0.0001 and (not locks_on or _lock_allows(lk, True, sw, sh))
        if not (ok0 or ok1):
            return []

    placed = [False] * n
    placed_cnt = 0
    sheets: list[SheetPlan] = []
    s_no = 0
    while placed_cnt < n:
        s_no += 1
        at_start = placed_cnt
        free_rects: list[tuple[float, float, float, float]] = [(0.0, 0.0, sw, sh)]
        used = 0.0
        cuts: list[SheetCut] = []

        while True:
            best_i = -1
            best_j = -1
            best_rot = False
            best_short = 1e30
            best_long = 1e30
            best_area = -1.0

            for i, (pw, ph, _, _, lk) in enumerate(pieces):
                if placed[i]:
                    continue
                for rot in (False, True):
                    if locks_on and not _lock_allows(lk, rot, sw, sh):
                        continue
                    pw2, ph2 = (ph, pw) if rot else (pw, ph)
                    for j, (fx, fy, fw, fh) in enumerate(free_rects):
                        if pw2 <= fw + 0.0001 and ph2 <= fh + 0.0001:
                            s_left = min(fw - pw2, fh - ph2)
                            l_left = max(fw - pw2, fh - ph2)
                            area = pw * ph
                            if (
                                best_i < 0
                                or s_left < best_short - 1e-7
                                or (abs(s_left - best_short) < 1e-7 and l_left < best_long - 1e-7)
                                or (abs(s_left - best_short) < 1e-7 and abs(l_left - best_long) < 1e-7 and area > best_area + 1e-7)
                            ):
                                best_i, best_j, best_rot = i, j, rot
                                best_short, best_long, best_area = s_left, l_left, area

            if best_i < 0:
                break
            pw, ph, desc, bom_line, _ = pieces[best_i]
            placed_w, placed_h = (ph, pw) if best_rot else (pw, ph)
            place_x, place_y = free_rects[best_j][0], free_rects[best_j][1]
            placed[best_i] = True
            placed_cnt += 1
            used += placed_w * placed_h
            cuts.append(SheetCut(mat, desc, placed_w, placed_h, bom_line, place_x, place_y))

            ox, oy = place_x, place_y
            ex_x0 = max(0.0, ox - kerf)
            ex_y0 = max(0.0, oy - kerf)
            ex_x1 = min(sw, ox + placed_w + kerf)
            ex_y1 = min(sh, oy + placed_h + kerf)

            new_rects: list[tuple[float, float, float, float]] = []
            for rx, ry, rw, rh in free_rects:
                if rx + rw <= ex_x0 + 0.0001 or ex_x1 <= rx + 0.0001 or ry + rh <= ex_y0 + 0.0001 or ex_y1 <= ry + 0.0001:
                    new_rects.append((rx, ry, rw, rh))
                else:
                    if ex_x0 > rx + 0.01:
                        new_rects.append((rx, ry, ex_x0 - rx, rh))
                    if rx + rw > ex_x1 + 0.01:
                        new_rects.append((ex_x1, ry, rx + rw - ex_x1, rh))
                    if ex_y0 > ry + 0.01:
                        new_rects.append((rx, ry, rw, ex_y0 - ry))
                    if ry + rh > ex_y1 + 0.01:
                        new_rects.append((rx, ex_y1, rw, ry + rh - ex_y1))

            filtered = [r for r in new_rects if r[2] >= 0.01 and r[3] >= 0.01]
            pruned: list[tuple[float, float, float, float]] = []
            for k, (x1, y1, w1, h1) in enumerate(filtered):
                contained = False
                for j, (x2, y2, w2, h2) in enumerate(filtered):
                    if j == k:
                        continue
                    if x1 >= x2 - 0.0001 and y1 >= y2 - 0.0001 and x1 + w1 <= x2 + w2 + 0.0001 and y1 + h1 <= y2 + h2 + 0.0001:
                        same = abs(x1 - x2) < 0.0001 and abs(y1 - y2) < 0.0001 and abs(w1 - w2) < 0.0001 and abs(h1 - h2) < 0.0001
                        if not same or j < k:
                            contained = True
                            break
                if not contained and len(pruned) < 400:
                    pruned.append((x1, y1, w1, h1))
            free_rects = pruned

        sheets.append(SheetPlan(mat, s_no, sw, sh, cuts, used, max(0.0, sw * sh - used)))
        if placed_cnt == at_start:
            return []
    return sheets


def plan_panel_sheets(
    panel_bom: list[PanelBomLine], catalog: StockCatalog, config: ShopConfig, kerf: float
) -> dict[str, PanelNestResult]:
    by_mat: dict[str, list[tuple[int, PanelBomLine]]] = {}
    for idx, line in enumerate(panel_bom, start=1):
        if line.material and line.w_in > 0 and line.h_in > 0 and line.qty > 0:
            cm = canonical_sheet(line.material)
            by_mat.setdefault(cm, []).append((idx, line))

    results: dict[str, PanelNestResult] = {}
    for mat, indexed_lines in by_mat.items():
        pieces: list[tuple[float, float, str, int, int]] = []
        area = 0.0
        uni = True
        w0 = h0 = 0.0
        has_lock = False
        for bom_line, ln in indexed_lines:
            lk = _piece_lock(ln.note, config.efficiency_on)
            if lk > 0:
                has_lock = True
            for _ in range(min(ln.qty, 2000)):
                if not pieces:
                    w0, h0 = ln.w_in, ln.h_in
                elif not (
                    (abs(ln.w_in - w0) < 0.001 and abs(ln.h_in - h0) < 0.001)
                    or (abs(ln.w_in - h0) < 0.001 and abs(ln.h_in - w0) < 0.001)
                ):
                    uni = False
                pieces.append((ln.w_in, ln.h_in, ln.desc, bom_line, lk))
            area += ln.w_in * ln.h_in * min(ln.qty, 2000)

        if not pieces:
            continue

        best_res: PanelNestResult | None = None
        best_price = 0.0
        lock_relaxed = False
        for pass_no in (1, 2):
            if pass_no == 2:
                if best_res is not None or not has_lock:
                    break
                locks_on = False
                lock_relaxed = True
            else:
                locks_on = has_lock

            seen_sizes: list[tuple[float, float]] = []
            for row in catalog.sheets:
                if canonical_sheet(row.material).lower() != mat.lower() or not row.active:
                    continue
                sw, sh = row.width_in, row.height_in
                if sw <= 0 or sh <= 0:
                    continue
                if any(
                    (abs(ew - sw) < 0.01 and abs(eh - sh) < 0.01)
                    or (abs(ew - sh) < 0.01 and abs(eh - sw) < 0.01)
                    for ew, eh in seen_sizes
                ):
                    continue
                seen_sizes.append((sw, sh))

                fits = True
                for pw, ph, _, _, lk in pieces:
                    ok0 = pw <= sw + 0.0001 and ph <= sh + 0.0001 and (not locks_on or _lock_allows(lk, False, sw, sh))
                    ok1 = ph <= sw + 0.0001 and pw <= sh + 0.0001 and (not locks_on or _lock_allows(lk, True, sw, sh))
                    if not (ok0 or ok1):
                        fits = False
                        break
                if not fits:
                    continue

                shelf_plans = _nest_sheets_shelf(pieces, sw, sh, kerf, False, mat, locks_on)
                n_sheets = len(shelf_plans)
                chosen_plans = shelf_plans
                pcs_val: int | str = "mixed"
                method = "shelf"

                if uni and not locks_on:
                    gp = grid_pcs(sw, sh, w0, h0, kerf)
                    if gp > 0:
                        g_cnt = int((len(pieces) + gp - 1) // gp)
                        if g_cnt < n_sheets:
                            chosen_plans = _nest_sheets_shelf(pieces, sw, sh, kerf, True, mat, False)
                            n_sheets = len(chosen_plans)
                            pcs_val = gp
                            method = "grid"

                if config.efficiency_on:
                    mr_plans = _nest_max_rects(pieces, sw, sh, kerf, mat, locks_on)
                    if mr_plans and len(mr_plans) < n_sheets:
                        chosen_plans = mr_plans
                        n_sheets = len(mr_plans)
                        pcs_val = "mixed"
                        method = "maxrects"

                if n_sheets <= 0:
                    continue
                alloc = n_sheets * sw * sh
                price = sheet_price(mat, sw, sh, catalog)

                take = False
                if best_res is None:
                    take = True
                elif config.efficiency_on:
                    if price > 0 and best_price > 0:
                        cand_cost = n_sheets * price
                        best_cost = best_res.sheets_count * best_price
                        if cand_cost < best_cost - 0.005:
                            take = True
                        elif abs(cand_cost - best_cost) <= 0.005:
                            take = (n_sheets < best_res.sheets_count) or (
                                n_sheets == best_res.sheets_count and alloc < best_res.allocated_in2 - 0.01
                            )
                    elif price > 0 and best_price <= 0 and n_sheets == best_res.sheets_count:
                        take = True
                    elif (price > 0) == (best_price > 0) or n_sheets != best_res.sheets_count:
                        take = (n_sheets < best_res.sheets_count) or (
                            n_sheets == best_res.sheets_count and alloc < best_res.allocated_in2 - 0.01
                        )
                else:
                    take = (n_sheets < best_res.sheets_count) or (
                        n_sheets == best_res.sheets_count and alloc < best_res.allocated_in2
                    )

                if take:
                    for sp in chosen_plans:
                        sp.unit_cost = price if price > 0 else None
                    rem = max(0.0, alloc - area)
                    best_price = price
                    best_res = PanelNestResult(
                        material=mat,
                        pref_sheet=f"{sw:g}x{sh:g}",
                        pcs_per_sheet=pcs_val,
                        sheets_count=n_sheets,
                        allocated_in2=alloc,
                        used_in2=area,
                        remnant_in2=rem,
                        waste_pct=(rem / alloc) if alloc > 0 else 0.0,
                        sheets=chosen_plans,
                        method=method,
                        lock_relaxed=lock_relaxed,
                    )
            if best_res is not None:
                break

        if best_res is not None:
            results[mat] = best_res
        else:
            results[mat] = PanelNestResult(
                material=mat,
                unplaced_cuts=[(ln.desc, ln.w_in, ln.h_in, ln.qty) for _, ln in indexed_lines],
            )
    return results
