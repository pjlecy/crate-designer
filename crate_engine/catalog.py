"""Lumber/sheet catalogs, construction option resolution, formatting, and SW colors."""
from __future__ import annotations

import math
from typing import Iterable

from .models import CrateGeom, JobSpec, ShopConfig, StockCatalog

EPS = 1e-9
FIT_EPS = 1e-6
MAX_STOCK_LEN = 144.0

SEAM_PROF = "2x6"
JOIST_PROF = "2x4"
RUNNER_PROF = "1x4"
RUNNER_T = 0.75
RUNNER_W = 3.5

LUMBER_SIZES: dict[str, tuple[float, float]] = {
    "1x4": (0.75, 3.5),
    "1x6": (0.75, 5.5),
    "2x2": (1.5, 1.5),
    "2x3": (1.5, 2.5),
    "2x4": (1.5, 3.5),
    "2x6": (1.5, 5.5),
    "2x8": (1.5, 7.25),
    "4x4": (3.5, 3.5),
    "4x6": (3.5, 5.5),
    "6x6": (5.5, 5.5),
}

PANEL_SIZES: dict[str, float] = {
    "OSB 7/16": 0.4375,
    "Plywood 1/2": 0.5,
    "Plywood 3/4": 0.75,
}

OPTION_LISTS: dict[str, list[str]] = {
    "opt_skid": [
        "2x6 stacked flat x2",
        "2x6 on edge",
        "4x4",
        "4x6 flat",
        "4x6 on edge",
        "6x6",
        "2x6 stacked flat x3",
    ],
    "opt_strprof": ["2x6", "2x4", "2x8", "4x4", "(none)"],
    "opt_strorient": ["flat", "on edge"],
    "opt_deck": ["2x6 boards", "2x4 boards", "2x8 boards", "Plywood 3/4 solid", "Plywood 1/2 solid"],
    "opt_wallsheath": ["OSB 7/16", "Plywood 1/2", "Plywood 3/4", "(none)"],
    "opt_lidsheath": ["OSB 7/16", "Plywood 1/2", "Plywood 3/4", "(none)"],
    "opt_wallframe": ["2x4 flat", "Auto", "2x4 on edge", "2x6 flat", "2x3 flat", "1x4 flat"],
    "opt_lidcleat": ["2x4", "2x6"],
    "opt_forkentry": ["2-way", "4-way"],
    "opt_runners": ["No", "Yes"],
}

OPTION_LABELS: dict[str, str] = {
    "opt_skid": "Skid",
    "opt_strprof": "Stringer size",
    "opt_strorient": "Stringer orientation",
    "opt_deck": "Deck",
    "opt_wallsheath": "Wall sheathing",
    "opt_wallframe": "Wall frame",
    "opt_lidsheath": "Lid sheathing",
    "opt_lidcleat": "Lid cleats",
    "opt_forkentry": "Fork entry",
    "opt_runners": "Runners",
}

OPTION_ADDRS: dict[str, str] = {
    "opt_skid": "AF64",
    "opt_strprof": "AF66",
    "opt_strorient": "AF68",
    "opt_deck": "AF70",
    "opt_wallsheath": "N4",
    "opt_wallframe": "AF74",
    "opt_lidsheath": "N5",
    "opt_lidcleat": "AF78",
    "opt_forkentry": "AF80",
    "opt_runners": "AF82",
}


def ceil_t(x: float) -> int:
    return int(-math.floor(-(x - EPS)))


def floor_t(x: float) -> int:
    return int(math.floor(x + EPS))


def n_even(span: float, s: float, m: float) -> int:
    n = ceil_t((span + s) / (s + m))
    return 2 if n < 2 else n


def ceil_q(x: float, q: float) -> float:
    return q * (-math.floor(-(x / q - 1e-6)))


def floor_q(x: float, q: float) -> float:
    return q * math.floor(x / q + 1e-6)


def num_txt(v: float) -> str:
    """Up to 4 decimals without trailing zeros or point (matches VBA NumTxt)."""
    r = round(v, 4)
    if abs(r) < 1e-9:
        return "0"
    s = f"{r:.4f}".rstrip("0").rstrip(".")
    return "0" if s == "-0" else s


def num1(v: float) -> str:
    if abs(v - round(v, 0)) < EPS:
        return f"{round(v, 0):.1f}"
    return num_txt(v)


def norm_key(s: str) -> str:
    return (s or "").strip().replace("\u00d7", "x").replace(" ", "").lower()


def opt_key(s: str) -> str:
    return (s or "").strip().replace("\u00d7", "x").replace(" ", "").replace("-", "").lower()


def yes_text(s: object) -> bool:
    if isinstance(s, bool):
        return s
    return str(s or "").strip().upper() in ("YES", "Y", "TRUE", "ON", "1")


def lumber_size(prof: str) -> tuple[float, float] | None:
    return LUMBER_SIZES.get(norm_key(prof))


def lum_t(prof: str) -> float:
    sz = lumber_size(prof)
    return sz[0] if sz else 0.0


def lum_w(prof: str) -> float:
    sz = lumber_size(prof)
    return sz[1] if sz else 0.0


def prof_thick(prof: str) -> float:
    sz = lumber_size(prof)
    return sz[0] if sz else 1.5


def prof_face(prof: str) -> float:
    sz = lumber_size(prof)
    return sz[1] if sz else 3.5


def canonical_sheet(mat: str) -> str:
    s = (mat or "").strip()
    u = norm_key(s)
    if u in ("ply1/2", "plywood1/2"):
        return "Plywood 1/2"
    if u in ("ply3/4", "plywood3/4"):
        return "Plywood 3/4"
    return s


def is_ply_alias(mat: str) -> bool:
    return norm_key(mat) in ("ply1/2", "ply3/4")


def panel_thick(mat: str) -> float:
    s = (mat or "").strip()
    if not s:
        return 0.0
    for tok in reversed(s.split()):
        tok = tok.strip()
        if "/" in tok:
            parts = tok.split("/", 1)
            try:
                num_v = float(parts[0])
                den_v = float(parts[1])
                if den_v > 0:
                    return num_v / den_v
            except ValueError:
                pass
        else:
            try:
                val = float(tok)
                if 0 < val < 3:
                    return val
            except ValueError:
                pass
    return 0.75


def sheath_thick(mat: str) -> float:
    cm = canonical_sheet(mat)
    for k, v in PANEL_SIZES.items():
        if k.lower() == cm.lower():
            return v
    return panel_thick(cm)


def norm_skid_build(s: str) -> str:
    u = norm_key(s)
    if not u:
        return ""
    if "4x6" in u:
        return "4x6 flat"
    if u.startswith("3"):
        return "3-ply 2x6"
    if u.startswith("2"):
        return "2-ply 2x6"
    return ""


def skid_from_build(s: str) -> str:
    nb = norm_skid_build(s)
    if nb == "2-ply 2x6":
        return "2x6 stacked flat x2"
    if nb == "3-ply 2x6":
        return "2x6 stacked flat x3"
    if nb == "4x6 flat":
        return "4x6 flat"
    return ""


def canon_option(nm: str, raw: str) -> str:
    items = OPTION_LISTS.get(nm.lower(), [])
    rk = opt_key(raw)
    for it in items:
        if opt_key(it) == rk:
            return it
    return ""


def option_value(g: CrateGeom, nm: str, raw: str) -> str:
    lk = nm.lower()
    items = OPTION_LISTS[lk]
    raw = (raw or "").strip()
    if not raw:
        return items[0]
    rk = opt_key(raw)
    for it in items:
        if opt_key(it) == rk:
            return it
    if lk == "opt_deck" and raw.lower().startswith("ply "):
        rk2 = opt_key("Plywood " + raw[4:])
        for it in items:
            if opt_key(it) == rk2:
                return it
    if lk == "opt_skid" and "ply" in raw.lower():
        mapped = skid_from_build(raw)
        if mapped:
            return mapped
    g.add_warn(
        f'{OPTION_LABELS[lk]} "{raw}" ({OPTION_ADDRS[lk]}) is not a listed option: using the default '
        f'{items[0]} (choose {" / ".join(items)})'
    )
    return items[0]


def stocked_sheet(mat: str, catalog: StockCatalog) -> bool:
    want = canonical_sheet(mat).lower()
    for row in catalog.sheets:
        if canonical_sheet(row.material).lower() == want:
            return True
    return False


def sheath_value(g: CrateGeom, nm: str, raw: str, catalog: StockCatalog) -> str:
    lk = nm.lower()
    items = OPTION_LISTS[lk]
    raw = (raw or "").strip()
    if not raw:
        return items[0]
    u = raw.replace(" ", "").lower()
    if u in ("(none)", "none", "-", "n/a"):
        return ""
    canon = canonical_sheet(raw)
    for it in items:
        if it.replace(" ", "").lower() == "(none)":
            continue
        if opt_key(canonical_sheet(it)) == opt_key(canon) or opt_key(it) == opt_key(raw):
            return canonical_sheet(it)
    if stocked_sheet(canon, catalog):
        return canon
    where = f"Designer Calculator!${OPTION_ADDRS[lk][0]}${OPTION_ADDRS[lk][1:]}"
    g.add_warn(
        f'{OPTION_LABELS[lk]} "{raw}" ({where}) is not a listed option or a stocked sheet: using the default {items[0]}'
    )
    return items[0]


def apply_skid_build(g: CrateGeom, build: str) -> None:
    g.skid_build = build
    g.skid_prof = build.split(" ")[0]
    sz = lumber_size(g.skid_prof)
    t, w = sz if sz else (1.5, 5.5)
    if "stacked" in build:
        g.n_ply = int(float(build[-1]))
        g.ply_t = t
        g.s_f = w
        g.skid_solid = False
    elif "on edge" in build:
        g.n_ply = 1
        g.ply_t = w
        g.s_f = t
        g.skid_solid = True
    else:
        g.n_ply = 1
        g.ply_t = t
        g.s_f = w
        g.skid_solid = True
    g.h_skid = g.n_ply * g.ply_t


def apply_str_choice(g: CrateGeom, prof: str, on_edge: bool) -> None:
    if (prof or "").strip().lower() in ("(none)", "none"):
        g.no_stringers = True
        g.str_prof = "(none)"
        g.str_on_edge = False
        g.st_f = 0.0
        g.t_str = 0.0
        return
    g.no_stringers = False
    g.str_prof = prof
    g.str_on_edge = on_edge
    sz = lumber_size(prof)
    t, w = sz if sz else (1.5, 5.5)
    if on_edge:
        g.st_f = t
        g.t_str = w
    else:
        g.st_f = w
        g.t_str = t


def apply_wall_frame(g: CrateGeom, frame_opt: str) -> None:
    """Apply a concrete wall-frame profile option to geometry dimensions."""
    g.frame_opt = frame_opt
    g.frame_prof = frame_opt.split(" ")[0]
    sz = lumber_size(g.frame_prof)
    t, w = sz if sz else (1.5, 3.5)
    g.seam_double = "on edge" in frame_opt
    if g.seam_double:
        g.t_frame = w
        g.m_f = t
        g.seam_prof = g.frame_prof
        g.seam_f = 2.0 * t
    else:
        g.t_frame = t
        g.m_f = w
        seam_prof = "1x6" if abs(t - 0.75) < 0.05 else SEAM_PROF
        g.seam_prof = seam_prof
        g.seam_f = max(lum_w(seam_prof), g.m_f)


def load_options(g: CrateGeom, job: JobSpec, config: ShopConfig, catalog: StockCatalog) -> None:
    raw_skid = job.opt_skid.strip()
    if not raw_skid and job.skid_build_legacy.strip():
        mapped = skid_from_build(job.skid_build_legacy)
        if mapped:
            raw_skid = mapped
        else:
            raw_skid = job.skid_build_legacy.strip()
    apply_skid_build(g, option_value(g, "opt_Skid", raw_skid))
    str_prof = option_value(g, "opt_StrProf", job.opt_str_prof)
    str_edge = option_value(g, "opt_StrOrient", job.opt_str_orient) == "on edge"
    apply_str_choice(g, str_prof, str_edge)

    g.deck_opt = option_value(g, "opt_Deck", job.opt_deck)
    dl = g.deck_opt.lower()
    g.deck_ply = dl.startswith("plywood ") or dl.startswith("ply ")
    if g.deck_ply:
        g.deck_mat = canonical_sheet(g.deck_opt.replace(" solid", "").replace("PLY ", "Plywood ").strip())
        g.deck_prof = ""
        g.d_f = 0.0
        g.t_deck = sheath_thick(g.deck_mat)
    else:
        g.deck_mat = ""
        g.deck_prof = g.deck_opt.split(" ")[0]
        sz = lumber_size(g.deck_prof)
        t, w = sz if sz else (1.5, 5.5)
        g.d_f = w
        g.t_deck = t

    frame_opt = option_value(g, "opt_WallFrame", job.opt_wall_frame)
    if frame_opt.strip().lower() == "auto":
        apply_wall_frame(g, "2x4 flat")
        g.frame_opt = "Auto"
    else:
        apply_wall_frame(g, frame_opt)

    g.lid_prof = option_value(g, "opt_LidCleat", job.opt_lid_cleat)
    sz = lumber_size(g.lid_prof)
    t, w = sz if sz else (1.5, 3.5)
    g.m_l = w
    g.t_cleat = t
    g.lid_seam_prof = SEAM_PROF
    g.lid_seam_f = max(lum_w(SEAM_PROF), g.m_l)
    g.t_joist = lum_t(JOIST_PROF)

    g.four_way = option_value(g, "opt_ForkEntry", job.opt_fork_entry) == "4-way"
    g.notch_w = config.notch_width if config.notch_width is not None else 0.0
    g.notch_d = config.notch_depth if config.notch_depth is not None else 0.0

    g.wall_mat = sheath_value(g, "opt_WallSheath", job.wall_material, catalog)
    g.lid_mat = sheath_value(g, "opt_LidSheath", job.lid_material, catalog)


def sheet_size(mat: str, catalog: StockCatalog) -> tuple[bool, float, float]:
    """Largest active stock sheet (long, short). Defaults to (96, 48) if not stocked."""
    want = canonical_sheet(mat).lower()
    for exact_only in (True, False):
        best_area = 0.0
        best = None
        for row in catalog.sheets:
            if not row.active:
                continue
            raw = row.material.strip()
            if exact_only:
                if raw.lower() != want:
                    continue
            elif canonical_sheet(raw).lower() != want:
                continue
            a, b = row.width_in, row.height_in
            if a * b > best_area:
                best_area = a * b
                best = (a, b) if a >= b else (b, a)
        if best is not None:
            return True, best[0], best[1]
    return False, 96.0, 48.0


def allowed_stock_lengths(config: ShopConfig | None) -> list[float] | None:
    if config is None or not config.efficiency_on:
        return None
    raw = (config.nest_stock_lens or "").strip()
    if not raw or raw.lower() == "off":
        return None
    out: list[float] = []
    for part in raw.replace(";", ",").replace(" ", ",").split(","):
        part = part.strip()
        if not part:
            continue
        try:
            v = float(part)
            if v > 0 and not any(abs(v - x) < FIT_EPS for x in out):
                out.append(v)
        except ValueError:
            pass
    return sorted(out) or None


def max_stock_len(prof: str, catalog: StockCatalog, nest_stock_lens: Iterable[float] | None = None) -> float:
    p = norm_key(prof)
    allow = set(round(x, 4) for x in nest_stock_lens) if nest_stock_lens else None
    best = 0.0
    for row in catalog.lumber:
        if norm_key(row.profile) == p and row.active and row.length_in > 0:
            if allow is not None and not any(abs(row.length_in - a) < 0.01 for a in allow):
                continue
            if row.length_in > best:
                best = row.length_in
    return best


def splice_limit(prof: str, catalog: StockCatalog, nest_stock_lens: Iterable[float] | None = None) -> float:
    mx = max_stock_len(prof, catalog, nest_stock_lens=nest_stock_lens)
    return mx if mx > 0 else MAX_STOCK_LEN


def splice_pieces(prof: str, cut: float, catalog: StockCatalog, nest_stock_lens: Iterable[float] | None = None) -> int:
    if not prof.strip() or cut <= 0:
        return 1
    mx = splice_limit(prof, catalog, nest_stock_lens=nest_stock_lens)
    if cut > mx + 0.0001:
        return int(-math.floor(-cut / mx))
    return 1


def lumber_price(prof: str, length_in: float, catalog: StockCatalog) -> float:
    p = norm_key(prof)
    best = 0.0
    for row in catalog.lumber:
        if norm_key(row.profile) == p and row.active and abs(row.length_in - length_in) < FIT_EPS:
            if row.unit_cost is not None and row.unit_cost > 0:
                uc = float(row.unit_cost)
                if best == 0.0 or uc < best:
                    best = uc
    return best


def sheet_price(mat: str, sw: float, sh: float, catalog: StockCatalog) -> float:
    want = canonical_sheet(mat).lower()
    best = 0.0
    for row in catalog.sheets:
        if canonical_sheet(row.material).lower() != want or not row.active:
            continue
        bw, bh = row.width_in, row.height_in
        if bw <= 0 or bh <= 0:
            continue
        if (abs(bw - sw) < 0.01 and abs(bh - sh) < 0.01) or (abs(bw - sh) < 0.01 and abs(bh - sw) < 0.01):
            if row.unit_cost is not None and row.unit_cost > 0:
                uc = float(row.unit_cost)
                if best == 0.0 or uc < best:
                    best = uc
    return best


def stock_lens_for(prof: str, catalog: StockCatalog, allow_lens: list[float] | None = None) -> list[float]:
    p = norm_key(prof)
    out: list[float] = []
    for row in catalog.lumber:
        if norm_key(row.profile) == p and row.active and row.length_in > 0:
            if allow_lens:
                if not any(abs(a - row.length_in) < 0.01 for a in allow_lens):
                    continue
            out.append(row.length_in)
    return sorted(set(out))


# --- SolidWorks colours (Manufacture.bas) ---

SW_COLOR_DEFAULTS: dict[str, str] = {
    "Skids": "205,172,122",
    "Stringers": "214,181,131",
    "Deck": "226,196,146",
    "OSB walls": "196,158,104",
    "Wall frames": "222,190,140",
    "Lid": "196,158,104",
    "Braces": "210,176,124",
    "Runners": "200,166,116",
}


def sw_color_row(group: str, mem_key: str) -> str:
    k = (mem_key + "|").split("|")[0]
    if group == "Skid":
        return "Skids"
    if group == "Stringer":
        return "Stringers"
    if group in ("Deck", "DeckFiller", "PanelDeck"):
        return "Deck"
    if group in ("PanelSide", "PanelEnd"):
        return "OSB walls"
    if group in ("SideRail", "EndRail"):
        return "Braces" if k in ("SideMidRail", "EndMidRail") else "Wall frames"
    if group in ("SideVert", "EndVert"):
        return "Wall frames"
    if group in ("Diag", "DeckBlock"):
        return "Braces"
    if group == "PanelLid":
        return "Lid"
    if group in ("LidCleat", "LidCross", "LidJoist", "LidLedger"):
        return "Wall frames"
    if group == "Runner":
        return "Runners"
    return ""


def sw_color_for(group: str, mem_key: str, sw_colors: dict[str, str] | None = None) -> str:
    row_nm = sw_color_row(group, mem_key)
    if not row_nm:
        return ""
    if sw_colors and row_nm in sw_colors:
        raw = sw_colors[row_nm].replace(" ", "").replace(";", ",")
        parts = raw.split(",")
        if len(parts) == 3:
            try:
                vals = [int(float(p)) for p in parts]
                if all(0 <= v <= 255 for v in vals):
                    return ";".join(str(v) for v in vals)
            except ValueError:
                pass
    return SW_COLOR_DEFAULTS.get(row_nm, "").replace(",", ";")
