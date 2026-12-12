"""Splice planning, BOM grouping/merging, and hardware BOM ported from Splices.bas & HouseStyle.bas."""
from __future__ import annotations

import math

from .catalog import (
    MAX_STOCK_LEN,
    allowed_stock_lengths,
    canonical_sheet,
    ceil_t,
    is_ply_alias,
    max_stock_len,
    num_txt,
    panel_thick,
    prof_face,
    splice_limit,
    splice_pieces,
)
from .models import (
    CrateGeom,
    HardwareLine,
    LumberBomLine,
    Member,
    Panel,
    PanelBomLine,
    RuleResult,
    ShopConfig,
    StockCatalog,
)
from .rules import evaluate_cut_rules


def _gusset_material(t: float, catalog: StockCatalog) -> str:
    alt = ""
    for row in catalog.sheets:
        nm = row.material.strip()
        if not nm or not row.active or is_ply_alias(nm):
            continue
        if abs(panel_thick(nm) - t) < 0.02:
            cn = canonical_sheet(nm)
            if cn.lower().startswith("plywood"):
                return cn
            if not alt:
                alt = cn
    return alt


def _find_joint(
    lo: float,
    hi: float,
    center: float,
    klo: list[float],
    khi: list[float],
    avoid: float,
    min_dist: float,
    m_g: float,
) -> float | None:
    if m_g <= 0:
        m_g = 8.0
    u = -math.floor(-lo * m_g - 1e-6) / m_g
    best_d = 1e99
    best: float | None = None
    while u <= hi + 1e-6:
        ok = True
        for a, b in zip(klo, khi):
            if a + 1e-6 < u < b - 1e-6:
                ok = False
                break
        if ok and avoid >= 0:
            ok = abs(u - avoid) >= min_dist - 1e-6
        if ok and abs(u - center) < best_d - 1e-6:
            best_d = abs(u - center)
            best = u
        u += 1.0 / m_g
    return best


def _rail_parity(key: str, members: list[Member]) -> str:
    out: list[str] = []
    for i, mi in enumerate(members):
        if mi.line_key == key:
            if mi.group not in ("SideRail", "EndRail"):
                return ""
            wi = mi.y1 if mi.group == "SideRail" else mi.x1
            rank = 1
            for k, mk in enumerate(members):
                if k != i and mk.group == mi.group:
                    wk = mk.y1 if mk.group == "SideRail" else mk.x1
                    if abs(wk - wi) < 0.01 and mk.z1 < mi.z1 - 0.01:
                        rank += 1
            out.append("a" if rank % 2 == 1 else "b")
    return "".join(out)


def _sheathing_nail_count(g: CrateGeom, members: list[Member], sp: float) -> int:
    if sp <= 0:
        return 0
    n = 0
    has_ply_deck = bool((g.deck_mat or "").strip())
    has_stringers = any(m.group == "Stringer" for m in members)
    for m in members:
        if m.group in ("SideRail", "SideVert", "EndRail", "EndVert") and g.has_walls:
            n += ceil_t(m.cut_in / sp) + 1
        elif m.group in ("LidCleat", "LidCross", "LidJoist") and g.has_lid:
            n += ceil_t(m.cut_in / sp) + 1
        elif m.group == "Stringer" and has_ply_deck:
            n += ceil_t(m.cut_in / sp) + 1
    if has_ply_deck and not has_stringers and g.n_skid > 0 and g.deck_len > 0:
        # Plywood deck directly on skids: count fasteners along each skid's deck contact length (not per ply).
        n += g.n_skid * (ceil_t(g.deck_len / sp) + 1)
    return n


class _SplicePlanner:
    def __init__(self, config: ShopConfig, catalog: StockCatalog) -> None:
        self.config = config
        self.catalog = catalog
        self.out_lumber: list[LumberBomLine] = []
        self.out_panels: list[PanelBomLine] = []
        self.joints: dict[str, tuple[float, str]] = {}
        self.splice_total = 0
        self.joint_total = 0
        self.warnings: list[str] = []
        self._sp_no = 0

        self.scab_f = config.scab_len_factor or 0.0
        self.scab_set = config.scab_len_factor is not None and self.scab_f > 0
        self.gus_t = config.gusset_thick or 0.0
        self.gus_set = config.gusset_thick is not None and self.gus_t > 0
        self.gus_mat = _gusset_material(self.gus_t, catalog) if self.gus_set else ""
        self.lift = config.lift_points or 0.0
        self.lift_set = config.lift_points is not None and self.lift > 0
        self.ko = config.splice_keep_out if config.splice_keep_out is not None else -1.0
        self.ko_set = config.splice_keep_out is not None and self.ko >= 0
        self.stag = config.splice_stagger if config.splice_stagger is not None else -1.0
        self.stag_set = config.splice_stagger is not None and self.stag >= 0
        cq = config.cut_round
        self.m_g = (1.0 / cq) if (cq is not None and 0.125 - 1e-6 <= cq <= 2.0) else 8.0
        self.allow_lens = allowed_stock_lengths(config)

    def _new_id(self) -> str:
        self._sp_no += 1
        return f"SP{self._sp_no}"

    def out_l(self, base: str, desc: str, prof: str, cut: float, qty: int, note: str, plain: bool = False) -> None:
        if qty <= 0:
            return
        for row in self.out_lumber:
            if row.desc == desc and row.profile == prof and abs(row.cut_in - cut) < 0.00005 and row.note == note:
                row.qty += qty
                return
        self.out_lumber.append(LumberBomLine(base=base, desc=desc, profile=prof, cut_in=cut, qty=qty, note=note, plain=plain))

    def out_panel(self, desc: str, mat: str, w: float, h: float, qty: int, note: str) -> None:
        if qty <= 0:
            return
        mat = canonical_sheet(mat)
        for row in self.out_panels:
            if row.desc == desc and row.material == mat and abs(row.w_in - w) < 0.00005 and abs(row.h_in - h) < 0.00005 and row.note == note:
                row.qty += qty
                return
        self.out_panels.append(PanelBomLine(desc=desc, material=mat, w_in=w, h_in=h, qty=qty, note=note))

    def merge_out_lines(self) -> None:
        i = 0
        while i < len(self.out_lumber):
            li = self.out_lumber[i]
            if li.plain:
                j = i + 1
                while j < len(self.out_lumber):
                    lj = self.out_lumber[j]
                    if lj.plain and lj.profile == li.profile and abs(lj.cut_in - li.cut_in) < 0.0005:
                        b = lj.base
                        if b:
                            b = b[0].lower() + b[1:]
                        li.base = f"{li.base} + {b}"
                        li.desc = f"{li.base} {li.profile}"
                        li.qty += lj.qty
                        self.out_lumber.pop(j)
                    else:
                        j += 1
            i += 1

    def plan_line(
        self,
        key: str,
        base: str,
        prof: str,
        cut: float,
        qty: int,
        mode: str,
        scabs: int,
        sup: list[float],
        sup_name: str,
        lift_len: float,
        n_ply: int,
        mergeable: bool = True,
        parity: str = "",
        seam_ko: list[float] | None = None,
        group: str = "",
    ) -> None:
        if qty <= 0 or not prof:
            return
        desc = f"{base} {prof}"
        ls = splice_limit(prof, self.catalog, nest_stock_lens=self.allow_lens)
        if cut <= ls + 0.0001:
            self.out_l(base, desc, prof, cut, qty, "", mergeable)
            return

        missing: list[str] = []
        if mode in ("SCAB", "SCAB2") and not self.scab_set:
            missing.append("Scab length factor (AH16)")
        if not self.ko_set:
            missing.append("Splice keep-out distance (AH20)")
        if (qty > 1 or mode == "PLY") and not self.stag_set:
            missing.append("Splice stagger (AH21)")
        if missing:
            n = splice_pieces(prof, cut, self.catalog, nest_stock_lens=self.allow_lens)
            self.out_l(base, f"{desc} (splice: {n} pcs each)", prof, round(cut / n, 4), qty * n, "splice not designed")
            self.warnings.append(
                f"{desc} ({prof}) is {num_txt(cut)} in, longer than the {num_txt(ls)} in stock length - "
                f"needs a splice (cut list uses {n} pieces of {num_txt(round(cut / n, 4))} in) - "
                f"splice detail not designed: enter {', '.join(missing)}"
            )
            return

        if cut > 2.0 * ls + 0.0001:
            self.out_l(base, f"{desc} [needs longer stock]", prof, cut, qty, "over 2 x stock: one joint cannot cover it")
            self.warnings.append(
                f"{desc} is {num_txt(cut)} in: needs longer stock - one joint per member covers at most 2 x {num_txt(ls)} in"
            )
            return

        if mode == "PLY":
            self._plan_ply(key, base, prof, cut, qty, ls, n_ply)
        elif mode == "OVER":
            self._plan_over(key, base, prof, cut, qty, ls, sup, sup_name)
        else:
            self._plan_scab(
                key, base, prof, cut, qty, ls, 2 if mode == "SCAB2" else scabs, mode == "SCAB2",
                lift_len, parity, seam_ko=seam_ko, group=group,
            )

    def _plan_ply(self, key: str, base: str, prof: str, cut: float, qty: int, ls: float, n_ply: int) -> None:
        if n_ply < 2:
            n_ply = 2
        desc = f"{base} {prof}"
        lo = max(cut - ls, self.ko)
        hi = min(ls, cut - self.ko)
        m_g = self.m_g or 8.0
        u = [0.0] * n_ply
        found = False
        for step_n in range(int(round(cut * m_g)) + 1):
            dirs = (-1,) if step_n == 0 else (-1, 1)
            for s in dirs:
                u0 = round((cut / 2.0) * m_g) / m_g + s * step_n / m_g
                ok = True
                for p in range(n_ply):
                    u[p] = round((u0 + ((p + 1) - (n_ply + 1) / 2.0) * self.stag) * m_g) / m_g
                    if u[p] < lo - 1e-6 or u[p] > hi + 1e-6:
                        ok = False
                for p in range(n_ply - 1):
                    for q in range(p + 1, n_ply):
                        if abs(u[p] - u[q]) < self.stag - 0.0625 - 1e-6:
                            ok = False
                if ok:
                    found = True
                    break
            if found:
                break

        if not found:
            self.out_l(base, f"{desc} [needs longer stock]", prof, cut, qty, "no legal ply joints")
            self.warnings.append(
                f"{desc} is {num_txt(cut)} in, longer than the {num_txt(ls)} in stock: "
                f"no staggered ply joints fit within {num_txt(self.ko)} in of the ends with "
                f"{num_txt(self.stag)} in stagger - needs longer stock"
            )
            return

        n_sk = int(-math.floor(-qty / n_ply))
        cnt = [0] * n_ply
        for i in range(1, qty + 1):
            p = (i - 1) % n_ply
            self.joints[f"{key}#{i}"] = (u[p], self._new_id())
            cnt[p] += 1
            self.joint_total += 1
        for p in range(n_ply):
            note = f"ply joint @ {num_txt(u[p])} in, staggered {num_txt(self.stag)} in"
            self.out_l(base, f"{desc} ply {p + 1} pc 1/2 (spliced)", prof, u[p], cnt[p], note)
            self.out_l(base, f"{desc} ply {p + 1} pc 2/2 (spliced)", prof, cut - u[p], cnt[p], note)
        u_txt = " / ".join(num_txt(x) for x in u)
        self.warnings.append(
            f"{desc} is {num_txt(cut)} in, longer than the {num_txt(ls)} in stock - {n_sk} skid(s) "
            f"with one butt joint per ply at {u_txt} in (staggered {num_txt(self.stag)} in; "
            "the other plies bridge each joint, no scab)"
        )

    def _plan_over(
        self, key: str, base: str, prof: str, cut: float, qty: int, ls: float, sup: list[float], sup_name: str
    ) -> None:
        desc = f"{base} {prof}"
        lo = max(cut - ls, self.ko)
        hi = min(ls, cut - self.ko)
        m_g = self.m_g or 8.0
        snapped = [math.floor(s * m_g + 0.5 - 1e-6) / m_g for s in sup]

        a: float | None = None
        for sk in snapped:
            if lo - 1e-6 <= sk <= hi + 1e-6:
                if a is None or abs(sk - cut / 2.0) < abs(a - cut / 2.0) - 1e-6:
                    a = sk
        b: float | None = None
        if a is not None and qty > 1:
            for sk in snapped:
                if lo - 1e-6 <= sk <= hi + 1e-6 and abs(sk - a) >= self.stag - 1e-6:
                    if b is None or abs(sk - cut / 2.0) < abs(b - cut / 2.0) - 1e-6:
                        b = sk

        ids_a: list[str] = []
        ids_b: list[str] = []
        n_a = n_b = n_f = 0
        for i in range(1, qty + 1):
            if i % 2 == 1 and a is not None:
                sid = self._new_id()
                self.joints[f"{key}#{i}"] = (a, sid)
                ids_a.append(sid)
                n_a += 1
            elif i % 2 == 0 and b is not None:
                sid = self._new_id()
                self.joints[f"{key}#{i}"] = (b, sid)
                ids_b.append(sid)
                n_b += 1
            else:
                n_f += 1

        self.joint_total += n_a + n_b
        if n_a > 0 and a is not None:
            note_a = f"{','.join(ids_a)} joint over {sup_name} @ {num_txt(a)} in"
            self.out_l(base, f"{desc} pc 1/2 (spliced)", prof, a, n_a, note_a)
            self.out_l(base, f"{desc} pc 2/2 (spliced)", prof, cut - a, n_a, note_a)
        if n_b > 0 and b is not None:
            note_b = f"{','.join(ids_b)} joint over {sup_name} @ {num_txt(b)} in"
            self.out_l(base, f"{desc} pc 1/2 (spliced)", prof, b, n_b, note_b)
            self.out_l(base, f"{desc} pc 2/2 (spliced)", prof, cut - b, n_b, note_b)
        if n_a + n_b > 0 and a is not None:
            j_pos = num_txt(a) + (f" / {num_txt(b)}" if n_b > 0 and b is not None else "")
            id_txt = ",".join(ids_a + ids_b)
            self.warnings.append(
                f"{desc} is {num_txt(cut)} in, longer than the {num_txt(ls)} in stock - spliced: {n_a + n_b} "
                f"member(s), one butt joint each centred over a {sup_name} at {j_pos} in ({id_txt}), no scab"
            )
        if n_f > 0:
            self.out_l(base, f"{desc} [needs longer stock]", prof, cut, n_f, f"no legal joint over a {sup_name}")
            stag_txt = f" and {num_txt(self.stag)} in from the neighbour's joint" if qty > 1 else ""
            self.warnings.append(
                f"{desc} is {num_txt(cut)} in: {n_f} of {qty} member(s) needs longer stock - no {sup_name} "
                f"centre within {num_txt(self.ko)} in of the ends{stag_txt}"
            )

    def _plan_scab(
        self,
        key: str,
        base: str,
        prof: str,
        cut: float,
        qty: int,
        ls: float,
        scabs: int,
        heavy: bool,
        lift_len: float,
        parity: str,
        seam_ko: list[float] | None = None,
        group: str = "",
    ) -> None:
        desc = f"{base} {prof}"
        depth = prof_face(prof)
        solid = heavy or not self.gus_set or not self.gus_mat
        m_g = self.m_g or 8.0
        scab = round(self.scab_f * depth * m_g) / m_g
        lo = max(cut - ls, self.ko, scab / 2.0)
        hi = min(ls, cut - self.ko, cut - scab / 2.0)

        klo_base: list[float] = []
        khi_base: list[float] = []
        if lift_len > 0 and self.lift_set:
            klo_base = [self.lift - self.ko, lift_len - self.lift - self.ko]
            khi_base = [self.lift + self.ko, lift_len - self.lift + self.ko]

        need_b = qty > 1 or ("b" in parity)
        ko_radii: list[float] = []
        if seam_ko:
            r_full = max(scab / 2.0, 6.0)
            ko_radii.append(r_full)
            if r_full > 6.0 + 1e-6:
                ko_radii.append(6.0)
        ko_radii.append(0.0)

        a: float | None = None
        b: float | None = None
        klo: list[float] = list(klo_base)
        khi: list[float] = list(khi_base)
        for radius in ko_radii:
            cur_klo = list(klo_base)
            cur_khi = list(khi_base)
            if radius > 0 and seam_ko:
                for sx in seam_ko:
                    cur_klo.append(sx - radius)
                    cur_khi.append(sx + radius)
            cand_a = _find_joint(lo, hi, cut / 2.0, cur_klo, cur_khi, -1.0, 0.0, m_g)
            cand_b: float | None = None
            if cand_a is not None and need_b:
                cand_b = _find_joint(lo, hi, cut / 2.0, cur_klo, cur_khi, cand_a, self.stag, m_g)
            if cand_a is not None and (not need_b or cand_b is not None):
                a, b, klo, khi = cand_a, cand_b, cur_klo, cur_khi
                break
        else:
            klo, khi = list(klo_base), list(khi_base)
            a = _find_joint(lo, hi, cut / 2.0, klo, khi, -1.0, 0.0, m_g)
            if a is not None and need_b:
                b = _find_joint(lo, hi, cut / 2.0, klo, khi, a, self.stag, m_g)

        ids_a: list[str] = []
        ids_b: list[str] = []
        n_a = n_b = n_f = 0
        for i in range(1, qty + 1):
            use_b = (parity[i - 1] == "b") if len(parity) >= i else (i % 2 == 0)
            if not use_b and a is not None:
                sid = self._new_id()
                self.joints[f"{key}#{i}"] = (a, sid)
                ids_a.append(sid)
                n_a += 1
            elif use_b and b is not None:
                sid = self._new_id()
                self.joints[f"{key}#{i}"] = (b, sid)
                ids_b.append(sid)
                n_b += 1
            else:
                n_f += 1

        if n_a > 0 and a is not None:
            note_a = f"{','.join(ids_a)} joint @ {num_txt(a)} in"
            self.out_l(base, f"{desc} pc 1/2 (spliced)", prof, a, n_a, note_a)
            self.out_l(base, f"{desc} pc 2/2 (spliced)", prof, cut - a, n_a, note_a)
        if n_b > 0 and b is not None:
            note_b = f"{','.join(ids_b)} joint @ {num_txt(b)} in"
            self.out_l(base, f"{desc} pc 1/2 (spliced)", prof, b, n_b, note_b)
            self.out_l(base, f"{desc} pc 2/2 (spliced)", prof, cut - b, n_b, note_b)

        if n_a + n_b > 0 and ((n_a > 0 and a is not None) or (n_b > 0 and b is not None)):
            all_ids = ",".join(ids_a + ids_b)
            if scabs >= 2:
                faces = "both faces"
            elif group in ("SideRail", "EndRail", "SideVert", "EndVert", "LidCleat", "LidCross"):
                faces = "outer face (sheathing on the inner face)"
            else:
                faces = "single face"
            if solid:
                self.out_l("Splice scab", f"Splice scab {prof} ({base})", prof, scab, scabs * (n_a + n_b), f"{faces}, centred on joint {all_ids}")
            else:
                self.out_panel(f"Splice gusset ({base})", self.gus_mat, scab, depth, scabs * (n_a + n_b), f"{faces}, centred on joint {all_ids}")
            self.splice_total += n_a + n_b
            self.joint_total += n_a + n_b
            pos_parts: list[str] = []
            if n_a > 0 and a is not None:
                pos_parts.append(num_txt(a))
            if n_b > 0 and b is not None:
                pos_parts.append(num_txt(b))
            j_pos = " / ".join(pos_parts)
            mat_txt = f"solid {prof} scabs" if solid else f"{self.gus_mat} gussets"
            od_note = (
                " (adds outer scab thickness outside frame OD)"
                if self.config.smart_wall_framing and group in ("SideRail", "EndRail") and scabs == 1
                else ""
            )
            self.warnings.append(
                f"{desc} is {num_txt(cut)} in, longer than the {num_txt(ls)} in stock - spliced: {n_a + n_b} "
                f"member(s), one butt joint each at {j_pos} in ({all_ids}), {mat_txt} {num_txt(scab)} in long on the {faces}{od_note}"
            )
        if n_f > 0:
            self.out_l(base, f"{desc} [needs longer stock]", prof, cut, n_f, "no legal splice")
            lift_txt = "clear of the lift / tie-down points and " if klo else ""
            stag_txt = f" with {num_txt(self.stag)} in stagger" if qty > 1 else ""
            self.warnings.append(
                f"{desc} is {num_txt(cut)} in: {n_f} of {qty} member(s) needs longer stock - "
                f"no joint spot {lift_txt}within the keep-out ({num_txt(self.ko)} in){stag_txt}"
            )


def plan_house_bom(
    g: CrateGeom,
    members: list[Member],
    panels: list[Panel],
    config: ShopConfig,
    catalog: StockCatalog,
    rule_res: RuleResult,
) -> tuple[list[LumberBomLine], list[PanelBomLine], list[HardwareLine], dict[str, tuple[float, str]], int, int, list[str]]:
    planner = _SplicePlanner(config, catalog)
    for p in panels:
        planner.out_panel(p.desc, p.material, p.w_in, p.h_in, 1, p.note)

    order: list[str] = []
    first: dict[str, Member] = {}
    counts: dict[str, int] = {}
    for m in members:
        k = m.line_key
        if k not in counts:
            order.append(k)
            first[k] = m
            counts[k] = 0
        counts[k] += 1

    plies = (g.n_ply - 1) if (g.four_way and not g.skid_solid) else g.n_ply
    for k in order:
        m = first[k]
        sup: list[float] = []
        sup_name = ""
        if m.sup == "SKID":
            sup = [g.skid_x[idx] + g.s_f / 2.0 for idx in range(g.n_skid)]
            sup_name = "skid"
        elif m.sup == "SKID_DECK":
            sup = [g.skid_x[idx] + g.s_f / 2.0 - g.deck_x0 for idx in range(g.n_skid)]
            sup_name = "skid"
        elif m.sup == "STR":
            sup = [g.str_y[idx] + g.st_f / 2.0 - g.deck_y0 for idx in range(g.n_str)]
            sup_name = "stringer"
        mergeable = (m.group != "DeckFiller") and (m.key != "SkidNotched")
        seam_ko: list[float] | None = None
        if config.smart_wall_framing:
            if m.group == "SideRail" and len(g.side_u) > 2:
                seam_ko = list(g.side_u[1:-1])
            elif m.group == "EndRail" and len(g.end_u) > 2:
                seam_ko = [u - g.bo for u in g.end_u[1:-1]]
            elif m.group == "LidCleat" and len(g.lid_u) > 2:
                seam_ko = list(g.lid_u[1:-1])
        planner.plan_line(
            k, m.desc, m.profile, m.cut_in, counts[k], m.mode, m.scabs, sup, sup_name, m.lift_len, plies,
            mergeable=mergeable, parity=_rail_parity(k, members), seam_ko=seam_ko, group=m.group,
        )

    planner.merge_out_lines()
    evaluate_cut_rules(g, planner.out_lumber, members, catalog, rule_res, config=config)

    hw: list[HardwareLine] = []
    f_type = (config.fast_type or "").strip()
    f_sp = config.fast_spacing or 0.0
    has_ply_deck = bool((g.deck_mat or "").strip())
    if ((not g.pallet_only and (g.has_walls or g.has_lid)) or has_ply_deck) and f_type and f_sp > 0:
        what_parts = []
        if not g.pallet_only and g.has_walls:
            what_parts.append("walls")
        if not g.pallet_only and g.has_lid:
            what_parts.append("lid")
        if has_ply_deck:
            what_parts.append("deck")
        hw.append(
            HardwareLine(
                item=f"Fasteners: sheathing to frame ({' + '.join(what_parts)})",
                qty=_sheathing_nail_count(g, members, f_sp),
                note=f"{f_type} @ {num_txt(f_sp)} in along each frame member",
            )
        )
    if planner.splice_total > 0:
        s_type = (config.splice_fast_type or "").strip()
        per_side = config.splice_fast_per_side or 0.0
        item = f"Splice fasteners ({planner.splice_total} splice{'s' if planner.splice_total > 1 else ''})"
        if per_side > 0:
            note = f"{num_txt(per_side)} per side of joint" + (f", {s_type}" if s_type else "")
            hw.append(HardwareLine(item=item, qty=int(per_side) * 2 * planner.splice_total, note=note))
        else:
            note = (f"{s_type} — " if s_type else "") + "set splice fasteners per side in Shop Standards"
            hw.append(HardwareLine(item=item, qty=None, note=note))

    return (
        planner.out_lumber,
        planner.out_panels,
        hw,
        planner.joints,
        planner.splice_total,
        planner.joint_total,
        planner.warnings,
    )
