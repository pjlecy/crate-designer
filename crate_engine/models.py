"""Typed data models for the pure-Python crate engineering engine."""
from __future__ import annotations

import json
from dataclasses import dataclass, field, replace
from importlib import resources
from typing import Any


def _load_data_json(filename: str) -> Any:
    text = resources.files("crate_engine").joinpath("data", filename).read_text(encoding="utf-8")
    return json.loads(text)


@dataclass
class JobSpec:
    """Per-job product dimensions, materials, construction options, and header metadata."""

    product_length_in: float = 56.125
    product_width_in: float = 31.125
    product_height_in: float = 33.0
    air_gap_in: float = 0.0
    top_gap_in: float | None = None
    bottom_cushion_gap_in: float = 0.0
    allow_lay_down: bool = False
    wall_material: str = "OSB 7/16"
    lid_material: str = "OSB 7/16"
    kerf_in: float = 0.125
    product_weight_lb: str | float | None = None

    # Construction options (blank / "" = first catalog entry = house-style default)
    opt_skid: str = ""
    opt_str_prof: str = ""
    opt_str_orient: str = ""
    opt_deck: str = ""
    opt_wall_frame: str = ""
    opt_lid_cleat: str = ""
    opt_fork_entry: str = ""
    opt_runners: str = ""

    # Per-job overrides that historically lived in HOUSE_NAMES or DESIGN_RULE_NAMES
    diagonal_bracing: str = ""
    stackable_lid: str = ""
    skid_build_legacy: str = ""
    do_not_stack: str = ""

    # Job header metadata (for JSON round-trip and shop travelers)
    job_no: str = ""
    customer: str = ""
    product: str = ""
    date: str = ""
    designed_by: str = ""
    import_units: str = "in"


@dataclass
class ShopConfig:
    """Shop-wide limits, design rule thresholds, splice standards, and optimizer settings."""

    # House style limits
    fork_h_min: float | None = 3.0
    fork_gap_min: float | None = None
    p_skid_max: float | None = 27.25
    s_str_max: float | None = 12.8125
    s_vert_max: float | None = 53.0
    h_rail_max: float | None = 29.0
    s_lid_max: float | None = 56.125
    s_lid_short_max: float | None = 28.0
    deck_gap_min: float | None = 0.1
    deck_gap_max: float | None = None
    deck_fit: float = 0.0
    diag_bracing: str = "No"
    stack_lid: str = "No"
    lid_joist_max_sp: float | None = None
    tier_wa: float | None = None
    tier_wb: float | None = None
    tier_wc: float | None = None
    tier_tb: float | None = None
    tier_tc: float | None = None
    fast_type: str = ""
    fast_spacing: float | None = None
    species_grade: str = ""
    notch_width: float | None = 9.0
    notch_depth: float | None = 1.5

    # Splice standards
    scab_len_factor: float | None = None
    gusset_thick: float | None = None
    splice_fast_per_side: float | None = None
    splice_fast_type: str = ""
    splice_keep_out: float | None = None
    splice_stagger: float | None = None
    lift_points: float | None = None

    # Rev Z design rules
    panel_span_max: float | None = 24.0
    fork_tine_w: float | None = 6.0
    fork_tine_clear: float | None = 1.0
    fork_spread_max: float | None = 42.0
    four_way_over: float | None = 72.0
    tip_ratio_max: float | None = 1.5
    lid_fb: float | None = 875.0
    lumber_pcf: float | None = 35.0
    sheath_psf: float | None = 1.4
    do_not_stack: str = ""

    # Rev AB manufacturing
    cut_round: float | None = 0.25
    cut_min_len: float | None = 6.0
    runner_mid_over: float | None = 48.0

    # Rev AD efficiency
    nest_stock_lens: str = "96,120,144,192"
    load_sizing: str = "Yes"
    safety_factor: float | None = 2.0
    member_fb: float | None = 875.0
    near_limit: float | None = 1.15
    deck_gap_load_max: float | None = 2.0
    skid_span_max: float | None = 48.0
    snap_tol: float | None = 0.25
    auto_skid_list: str = "2x6 stacked flat x2,4x4"
    auto_str_list: str = "2x4 flat,2x6 flat,2x6 on edge"
    load_size_max_rise: float | None = 0.5

    # SolidWorks RGB colors ("R,G,B")
    sw_colors: dict[str, str] = field(default_factory=dict)

    # Feature switches (Rev AD efficiency vs Pack 5 / Rev AC baseline)
    efficiency_on: bool = True
    design_rules_on: bool = True
    lid_short_span_only: bool = False
    wall_frame_style: str = "auto"
    smart_wall_framing: bool = True

    @classmethod
    def rev_af_defaults(cls) -> ShopConfig:
        raw = _load_data_json("shop_defaults.json")
        hs = raw["house_style"]
        sp = raw["splices"]
        dr = raw["design_rules"]
        mf = raw["manufacturing"]
        ef = raw["efficiency"]
        return cls(
            fork_h_min=hs["fork_h_min"],
            fork_gap_min=hs["fork_gap_min"],
            p_skid_max=hs["p_skid_max"],
            s_str_max=hs["s_str_max"],
            s_vert_max=hs["s_vert_max"],
            h_rail_max=hs["h_rail_max"],
            s_lid_max=hs["s_lid_max"],
            s_lid_short_max=hs["s_lid_short_max"],
            deck_gap_min=hs["deck_gap_min"],
            deck_gap_max=hs["deck_gap_max"],
            deck_fit=hs["deck_fit"] or 0.0,
            diag_bracing=hs["diag_bracing"],
            stack_lid=hs["stack_lid"],
            lid_joist_max_sp=hs["lid_joist_max_sp"],
            tier_wa=hs["tier_wa"],
            tier_wb=hs["tier_wb"],
            tier_wc=hs["tier_wc"],
            tier_tb=hs["tier_tb"],
            tier_tc=hs["tier_tc"],
            fast_type=hs["fast_type"],
            fast_spacing=hs["fast_spacing"],
            species_grade=hs["species_grade"],
            notch_width=hs["notch_width"],
            notch_depth=hs["notch_depth"],
            scab_len_factor=sp["scab_len_factor"],
            gusset_thick=sp["gusset_thick"],
            splice_fast_per_side=sp["splice_fast_per_side"],
            splice_fast_type=sp["splice_fast_type"],
            splice_keep_out=sp["splice_keep_out"],
            splice_stagger=sp["splice_stagger"],
            lift_points=sp["lift_points"],
            panel_span_max=dr["panel_span_max"],
            fork_tine_w=dr["fork_tine_w"],
            fork_tine_clear=dr["fork_tine_clear"],
            fork_spread_max=dr["fork_spread_max"],
            four_way_over=dr["four_way_over"],
            tip_ratio_max=dr["tip_ratio_max"],
            lid_fb=dr["lid_fb"],
            lumber_pcf=dr["lumber_pcf"],
            sheath_psf=dr["sheath_psf"],
            do_not_stack=dr["do_not_stack"],
            cut_round=mf["cut_round"],
            cut_min_len=mf["cut_min_len"],
            runner_mid_over=mf["runner_mid_over"],
            nest_stock_lens=ef["nest_stock_lens"],
            load_sizing=ef["load_sizing"],
            safety_factor=ef["safety_factor"],
            member_fb=ef["member_fb"],
            near_limit=ef["near_limit"],
            deck_gap_load_max=ef["deck_gap_load_max"],
            skid_span_max=ef["skid_span_max"],
            snap_tol=ef["snap_tol"],
            auto_skid_list=ef["auto_skid_list"],
            auto_str_list=ef["auto_str_list"],
            load_size_max_rise=ef["load_size_max_rise"],
            sw_colors=dict(raw.get("sw_colors", {})),
            efficiency_on=True,
            design_rules_on=True,
            wall_frame_style=str(hs.get("wall_frame_style", "auto")),
            smart_wall_framing=bool(hs.get("smart_wall_framing", True)),
        )

    @classmethod
    def house_style_baseline(cls) -> ShopConfig:
        """Pack 5 / Rev AC baseline configuration matching tests/cases.csv hand calculations."""
        cfg = cls.rev_af_defaults()
        return replace(
            cfg,
            fork_h_min=None,
            panel_span_max=None,
            fork_tine_w=None,
            fork_tine_clear=None,
            fork_spread_max=None,
            cut_round=None,
            cut_min_len=None,
            runner_mid_over=None,
            nest_stock_lens="off",
            load_sizing="No",
            snap_tol=0.0,
            efficiency_on=False,
            design_rules_on=False,
            wall_frame_style="rails_through",
            smart_wall_framing=False,
        )

    def copy(self) -> ShopConfig:
        return replace(self, sw_colors=dict(self.sw_colors))


@dataclass
class LumberStockItem:
    profile: str
    length_in: float
    active: bool = True
    supplier: str = ""
    notes: str = ""
    unit_cost: float | None = None
    grade: str = ""


@dataclass
class SheetStockItem:
    material: str
    width_in: float
    height_in: float
    active: bool = True
    supplier: str = ""
    notes: str = ""
    unit_cost: float | None = None


@dataclass
class StockCatalog:
    lumber: list[LumberStockItem] = field(default_factory=list)
    sheets: list[SheetStockItem] = field(default_factory=list)

    @classmethod
    def rev_af_defaults(cls) -> StockCatalog:
        lum = [LumberStockItem(**row) for row in _load_data_json("stock_lumber.json")]
        sh = [SheetStockItem(**row) for row in _load_data_json("stock_sheets.json")]
        return cls(lumber=lum, sheets=sh)

    @classmethod
    def house_style_baseline(cls) -> StockCatalog:
        """Stock table as in Rev AC (excludes Rev AD 16 ft / 192 in additions)."""
        cat = cls.rev_af_defaults()
        lum = [
            item for item in cat.lumber
            if "rev ad ballpark" not in item.notes.lower() and abs(item.length_in - 192.0) > 0.01
        ]
        return cls(lumber=lum, sheets=list(cat.sheets))


@dataclass
class CrateGeom:
    pallet_only: bool = False
    swapped: bool = False
    reorient_msg: str = ""
    prod_l: float = 0.0
    prod_w: float = 0.0
    prod_h: float = 0.0
    gap: float = 0.0
    top_gap: float = 0.0
    bot_gap: float = 0.0
    l: float = 0.0
    w: float = 0.0
    h: float = 0.0
    has_walls: bool = True
    has_lid: bool = True
    wall_mat: str = ""
    lid_mat: str = ""
    ts: float = 0.0
    tl: float = 0.0
    bo: float = 0.0
    od_l: float = 0.0
    od_w: float = 0.0
    od_h: float = 0.0

    skid_build: str = "2x6 stacked flat x2"
    skid_prof: str = "2x6"
    skid_solid: bool = False
    n_ply: int = 2
    ply_t: float = 1.5
    s_f: float = 5.5
    h_skid: float = 3.0

    str_prof: str = "2x6"
    str_on_edge: bool = False
    st_f: float = 5.5
    t_str: float = 1.5

    deck_opt: str = "2x6 boards"
    deck_ply: bool = False
    deck_prof: str = "2x6"
    deck_mat: str = ""
    d_f: float = 5.5
    t_deck: float = 1.5

    frame_opt: str = "2x4 flat"
    frame_prof: str = "2x4"
    t_frame: float = 1.5
    m_f: float = 3.5
    seam_prof: str = "2x6"
    seam_f: float = 5.5
    seam_double: bool = False

    lid_prof: str = "2x4"
    m_l: float = 3.5
    t_cleat: float = 1.5
    lid_seam_prof: str = "2x6"
    lid_seam_f: float = 5.5
    t_joist: float = 1.5

    four_way: bool = False
    notch_w: float = 9.0
    notch_d: float = 1.5
    open_c: list[float] = field(default_factory=lambda: [0.0, 0.0])
    open_d: float = 0.0
    fork_text: str = ""

    z_deck: float = 0.0
    z_clear_top: float = 0.0
    z_wall_top: float = 0.0
    h_side: float = 0.0
    h_end: float = 0.0
    joist_d: float = 0.0

    p_skid: float = 27.25
    s_str: float = 12.8125
    s_vert: float = 53.0
    h_rail: float = 29.0
    s_lid: float = 56.125
    s_lid_short: float = 28.0
    g_min: float = 0.1
    g_max: float = 0.0
    g_max_set: bool = False
    deck_fit: float = 0.0
    fork_h_min: float = 0.0
    fork_h_set: bool = False
    fork_gap_min: float = 0.0
    fork_gap_set: bool = False
    diag: bool = False
    diag_forced: bool = False
    stack: bool = False
    joist_sp: float = 0.0
    joist_sp_set: bool = False
    weight: float = 0.0
    weight_cls: str = ""
    weight_set: bool = False
    tier: str = "A"

    n_skid: int = 0
    fork_gap: float = 0.0
    skid_x: list[float] = field(default_factory=list)
    n_str: int = 0
    str_y: list[float] = field(default_factory=list)
    no_stringers: bool = False
    n_deck: int = 0
    deck_gap: float = 0.0
    deck_x: list[float] = field(default_factory=list)
    deck_y: list[float] = field(default_factory=list)
    deck_x0: float = 0.0
    deck_y0: float = 0.0
    deck_len: float = 0.0
    has_filler: bool = False
    filler_w: float = 0.0
    filler_x: float = 0.0
    deck_pieces: int = 0
    deck_over: bool = False
    n_blk: int = 0
    blk_x: list[float] = field(default_factory=list)
    blk_y: list[float] = field(default_factory=list)

    n_vs: int = 0
    vs_x: list[float] = field(default_factory=list)
    vs_f: list[float] = field(default_factory=list)
    vs_s: list[bool] = field(default_factory=list)
    n_rs: int = 0
    rs_z: list[float] = field(default_factory=list)
    rs_f: list[float] = field(default_factory=list)
    rs_s: list[bool] = field(default_factory=list)
    n_ve: int = 0
    ve_y: list[float] = field(default_factory=list)
    ve_f: list[float] = field(default_factory=list)
    ve_s: list[bool] = field(default_factory=list)
    n_re: int = 0
    re_z: list[float] = field(default_factory=list)
    re_f: list[float] = field(default_factory=list)
    re_s: list[bool] = field(default_factory=list)
    n_ll: int = 0
    ll_y: list[float] = field(default_factory=list)
    ll_f: list[float] = field(default_factory=list)
    ll_s: list[bool] = field(default_factory=list)
    n_lx: int = 0
    lx_x: list[float] = field(default_factory=list)
    lx_f: list[float] = field(default_factory=list)
    lx_s: list[bool] = field(default_factory=list)
    n_j: int = 0
    j_x: list[float] = field(default_factory=list)

    wall_sl: float = 96.0
    wall_ss: float = 48.0
    lid_sl: float = 96.0
    lid_ss: float = 48.0
    side_over: bool = False
    end_over: bool = False
    lid_over: bool = False

    # Seam boundaries
    side_u: list[float] = field(default_factory=list)
    side_v: list[float] = field(default_factory=list)
    end_u: list[float] = field(default_factory=list)
    end_v: list[float] = field(default_factory=list)
    lid_u: list[float] = field(default_factory=list)
    lid_v: list[float] = field(default_factory=list)
    deck_u: list[float] = field(default_factory=list)
    deck_v: list[float] = field(default_factory=list)

    wall_orient_side: str = ""
    wall_orient_end: str = ""
    wall_how_side: str = ""
    wall_how_end: str = ""

    warnings: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    fails: list[str] = field(default_factory=list)

    runners: bool = False
    runner_mid: float = 0.0
    run_y: list[float] = field(default_factory=list)
    cut_q: float = 0.0
    cut_min: float = 0.0

    ls_on: bool = False
    ls_n_skid: int = 0
    ls_n_str: int = 0
    ls_n_deck: int = 0
    ls_margin: float = 0.0
    ls_gov: str = ""
    snap_cut: float = 0.0
    studs_through: bool = False
    corner_double: bool = False
    end_corner_double: bool = False
    ledger_h: float = 0.0
    ledger_prof: str = ""

    def add_warn(self, msg: str) -> None:
        if msg:
            self.warnings.append(msg)

    def add_note(self, msg: str) -> None:
        if msg:
            self.notes.append(msg)

    def add_fail(self, msg: str) -> None:
        if msg:
            self.fails.append(msg)


@dataclass
class Member:
    key: str
    group: str
    desc: str
    profile: str
    x1: float
    y1: float
    z1: float
    x2: float
    y2: float
    z2: float
    cut_in: float
    face_in: float
    thick_in: float
    thick_axis: str
    mode: str
    scabs: int
    lift_len: float = 0.0
    sup: str = ""

    @property
    def line_key(self) -> str:
        return f"{self.key}|{self.profile}|{self.cut_in:.4f}|{self.desc}"


@dataclass
class Panel:
    group: str
    desc: str
    material: str
    w_in: float
    h_in: float
    x1: float
    y1: float
    z1: float
    x2: float
    y2: float
    z2: float
    thick_in: float
    thick_axis: str
    note: str = ""


@dataclass
class Notch:
    x: float
    y1: float
    y2: float
    z: float
    face_in: float
    thick_in: float
    profile: str


@dataclass
class LumberBomLine:
    base: str
    desc: str
    profile: str
    cut_in: float
    qty: int
    note: str = ""
    plain: bool = False
    member_ids: list[str] = field(default_factory=list)


@dataclass
class PanelBomLine:
    desc: str
    material: str
    w_in: float
    h_in: float
    qty: int
    note: str = ""
    member_ids: list[str] = field(default_factory=list)


@dataclass
class HardwareLine:
    item: str
    qty: int | None
    note: str = ""


@dataclass
class PlacementRow:
    member_id: str
    group: str
    profile_key: str
    qty_instance: int
    x1: float
    y1: float
    z1: float
    x2: float
    y2: float
    z2: float
    length: float
    description: str
    face_in: float
    thick_in: float
    thick_axis: str
    splice_id: str = ""
    color: str = ""


@dataclass
class RuleResult:
    cleats_stat: str = ""
    cleats_det: str = ""
    fork_stat: str = ""
    fork_det: str = ""
    stack_stat: str = ""
    stack_det: str = ""
    cuts_stat: str = ""
    cuts_det: str = ""
    unique_cuts: int = 0
    weight_line: str = ""


@dataclass
class BoardPlan:
    profile: str
    stock_len_in: float
    cuts: list[float]
    used_in: float
    remnant_in: float
    unit_cost: float | None


@dataclass
class LumberNestResult:
    profile: str
    boards: list[BoardPlan] = field(default_factory=list)
    exceeds_cuts: list[tuple[str, float, int]] = field(default_factory=list)
    total_boards: int = 0
    allocated_in: float = 0.0
    used_in: float = 0.0
    remnant_in: float = 0.0
    waste_pct: float = 0.0
    pref_stock: str = ""
    board_feet: float = 0.0
    priced_cost: float = 0.0
    tbd_boards: int = 0
    method: str = "best"


@dataclass
class SheetCut:
    material: str
    desc: str
    w_in: float
    h_in: float
    bom_line: int
    x_in: float
    y_in: float


@dataclass
class SheetPlan:
    material: str
    sheet_no: int
    sheet_w_in: float
    sheet_h_in: float
    cuts: list[SheetCut] = field(default_factory=list)
    used_area_in2: float = 0.0
    remnant_in2: float = 0.0
    unit_cost: float | None = None


@dataclass
class PanelNestResult:
    material: str
    pref_sheet: str = ""
    pcs_per_sheet: int | str = "mixed"
    sheets_count: int = 0
    allocated_in2: float = 0.0
    used_in2: float = 0.0
    remnant_in2: float = 0.0
    waste_pct: float = 0.0
    sheets: list[SheetPlan] = field(default_factory=list)
    method: str = "shelf"
    lock_relaxed: bool = False
    unplaced_cuts: list[tuple[str, float, float, int]] = field(default_factory=list)


@dataclass
class PurchaseLine:
    kind: str  # "lumber" or "sheet"
    item: str
    size_label: str
    qty: int
    unit_cost: float | None
    extended_cost: float | None
    is_tbd: bool = False


@dataclass
class PurchaseSummary:
    lines: list[PurchaseLine] = field(default_factory=list)
    lumber_cost: float = 0.0
    sheet_cost: float = 0.0
    total_cost: float = 0.0
    total_boards: int = 0
    total_sheets: int = 0
    total_board_feet: float = 0.0
    tbd_items: list[str] = field(default_factory=list)
    tbd_exclusion_note: str = ""
    unplaced_items: list[str] = field(default_factory=list)
    unplaced_note: str = ""


@dataclass
class EfficiencyDelta:
    baseline_ok: bool = False
    baseline_error: str = ""
    base_pieces: int = 0
    design_pieces: int = 0
    base_boards: int = 0
    design_boards: int = 0
    base_bf: float = 0.0
    design_bf: float = 0.0
    base_lumber_waste: float | None = None
    design_lumber_waste: float | None = None
    base_sheets: int = 0
    design_sheets: int = 0
    base_sheet_waste: float | None = None
    design_sheet_waste: float | None = None
    base_cost: float = 0.0
    design_cost: float = 0.0
    base_margin: float = 0.0
    design_margin: float = 0.0
    tbd_total: int = 0
    change_text: str = ""


@dataclass
class CrateDesign:
    job: JobSpec
    config: ShopConfig
    geom: CrateGeom
    input_errors: list[str] = field(default_factory=list)
    failed: bool = False
    members: list[Member] = field(default_factory=list)
    panels: list[Panel] = field(default_factory=list)
    notches: list[Notch] = field(default_factory=list)
    lumber_bom: list[LumberBomLine] = field(default_factory=list)
    panel_bom: list[PanelBomLine] = field(default_factory=list)
    hardware_bom: list[HardwareLine] = field(default_factory=list)
    splice_joints: dict[str, tuple[float, str]] = field(default_factory=dict)
    splice_total: int = 0
    joint_total: int = 0
    splice_warnings: list[str] = field(default_factory=list)
    rules: RuleResult = field(default_factory=RuleResult)
    lumber_nest: dict[str, LumberNestResult] = field(default_factory=dict)
    panel_nest: dict[str, PanelNestResult] = field(default_factory=dict)
    purchase: PurchaseSummary = field(default_factory=PurchaseSummary)
    efficiency: EfficiencyDelta | None = None
    placement_rows: list[PlacementRow] = field(default_factory=list)
    t10_message: str = ""
    t10_level: str = "ok"  # "ok", "warn", "error"
    status_short: str = ""
    strength_margin: float = 0.0
    strength_gov: str = ""
