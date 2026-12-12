"""Efficiency summary comparing current design vs house-style baseline (EffSummary.bas)."""
from __future__ import annotations

from dataclasses import replace

from .catalog import num_txt
from .geometry import build_house_members, compute_house_geom
from .load_sizing import strength_margin
from .models import (
    CrateGeom,
    EfficiencyDelta,
    JobSpec,
    LumberBomLine,
    LumberNestResult,
    PanelBomLine,
    PanelNestResult,
    PurchaseSummary,
    RuleResult,
    ShopConfig,
    StockCatalog,
)
from .panel_nest import plan_panel_sheets
from .splices import plan_house_bom
from .stock_nest import plan_lumber_stock


def compute_efficiency_delta(
    job: JobSpec,
    config: ShopConfig,
    catalog: StockCatalog,
    design_geom: CrateGeom,
    design_lumber_bom: list[LumberBomLine],
    design_panel_bom: list[PanelBomLine],
    design_lumber_nest: dict[str, LumberNestResult],
    design_panel_nest: dict[str, PanelNestResult],
    design_purchase: PurchaseSummary,
    design_margin: float,
) -> EfficiencyDelta:
    base_cfg = replace(config, efficiency_on=False, nest_stock_lens="off")
    base_cat = StockCatalog.house_style_baseline() if catalog is None else StockCatalog(
        lumber=[
            item for item in catalog.lumber
            if "rev ad ballpark" not in item.notes.lower() and abs(item.length_in - 192.0) > 0.01
        ],
        sheets=list(catalog.sheets),
    )

    bg, _ = compute_house_geom(job, base_cfg, base_cat)
    des_pieces = sum(x.qty for x in design_lumber_bom) + sum(x.qty for x in design_panel_bom)
    des_alloc = sum(r.allocated_in for r in design_lumber_nest.values())
    des_used = sum(r.used_in for r in design_lumber_nest.values())
    des_lum_waste = ((des_alloc - des_used) / des_alloc) if des_alloc > 0 else None
    des_s_alloc = sum(r.allocated_in2 for r in design_panel_nest.values())
    des_s_rem = sum(r.remnant_in2 for r in design_panel_nest.values())
    des_s_waste = (des_s_rem / des_s_alloc) if des_s_alloc > 0 else None
    des_tbd = sum(r.tbd_boards for r in design_lumber_nest.values()) + sum(
        1 for r in design_panel_nest.values() for sp in r.sheets if sp.unit_cost is None
    )

    if bg.fails:
        return EfficiencyDelta(
            baseline_ok=False,
            baseline_error=" | ".join(bg.fails),
            design_pieces=des_pieces,
            design_boards=design_purchase.total_boards,
            design_bf=design_purchase.total_board_feet,
            design_lumber_waste=des_lum_waste,
            design_sheets=design_purchase.total_sheets,
            design_sheet_waste=des_s_waste,
            design_cost=design_purchase.total_cost,
            design_margin=design_margin,
            tbd_total=des_tbd,
            change_text="",
        )

    b_mems, b_pnls, _ = build_house_members(bg, base_cfg)
    b_rule = RuleResult()
    b_lum_bom, b_pan_bom, _, _, _, _, _ = plan_house_bom(bg, b_mems, b_pnls, base_cfg, base_cat, b_rule)
    kerf = max(0.0, float(job.kerf_in or 0.0))
    b_lum_nest = plan_lumber_stock(b_lum_bom, base_cat, base_cfg, kerf)
    b_pan_nest = plan_panel_sheets(b_pan_bom, base_cat, base_cfg, kerf)
    from .purchase import build_purchase_summary

    b_purch = build_purchase_summary(b_lum_nest, b_pan_nest, base_cat)
    b_margin, _ = strength_margin(bg, job, base_cfg)

    b_pieces = sum(x.qty for x in b_lum_bom) + sum(x.qty for x in b_pan_bom)
    b_alloc = sum(r.allocated_in for r in b_lum_nest.values())
    b_used = sum(r.used_in for r in b_lum_nest.values())
    b_lum_waste = ((b_alloc - b_used) / b_alloc) if b_alloc > 0 else None
    b_s_alloc = sum(r.allocated_in2 for r in b_pan_nest.values())
    b_s_used = sum(r.used_in2 for r in b_pan_nest.values())
    b_s_waste = ((b_s_alloc - b_s_used) / b_s_alloc) if b_s_alloc > 0 else None

    parts: list[str] = []
    if design_geom.ls_on:
        b_str = "no stringers" if bg.n_str == 0 else f"{bg.n_str} stringers"
        d_str = "no stringers" if design_geom.n_str == 0 else f"{design_geom.n_str} stringers"
        b_desc = f"{bg.n_skid} skids, {b_str}, " + ("plywood deck" if bg.deck_ply else f"{bg.n_deck} deck boards")
        d_deck = "plywood deck" if design_geom.deck_ply else f"{design_geom.n_deck} deck boards"
        parts.append(f"load sizing: {design_geom.n_skid} skids, {d_str}, {d_deck} (house {b_desc})")
    if design_geom.snap_cut > 0:
        parts.append(f"deck boards {num_txt(design_geom.snap_cut)} in shorter")
    if b_purch.total_boards != design_purchase.total_boards:
        parts.append(f"lumber boards {b_purch.total_boards} -> {design_purchase.total_boards}")
    if b_purch.total_sheets != design_purchase.total_sheets:
        parts.append(f"sheets {b_purch.total_sheets} -> {design_purchase.total_sheets}")
    if b_lum_waste is not None and des_lum_waste is not None and abs(b_lum_waste - des_lum_waste) >= 0.0005:
        parts.append(f"lumber waste {b_lum_waste:.1%} -> {des_lum_waste:.1%}")
    if abs(b_purch.total_cost - design_purchase.total_cost) >= 0.005:
        parts.append(f"cost ${b_purch.total_cost:,.2f} -> ${design_purchase.total_cost:,.2f}")

    return EfficiencyDelta(
        baseline_ok=True,
        base_pieces=b_pieces,
        design_pieces=des_pieces,
        base_boards=b_purch.total_boards,
        design_boards=design_purchase.total_boards,
        base_bf=b_purch.total_board_feet,
        design_bf=design_purchase.total_board_feet,
        base_lumber_waste=b_lum_waste,
        design_lumber_waste=des_lum_waste,
        base_sheets=b_purch.total_sheets,
        design_sheets=design_purchase.total_sheets,
        base_sheet_waste=b_s_waste,
        design_sheet_waste=des_s_waste,
        base_cost=b_purch.total_cost,
        design_cost=design_purchase.total_cost,
        base_margin=b_margin,
        design_margin=design_margin,
        tbd_total=des_tbd,
        change_text="; ".join(parts) if parts else "no change from the house style",
    )
