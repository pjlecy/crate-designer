"""Top-level orchestration entry point for crate_engine."""
from __future__ import annotations

from dataclasses import replace
from typing import Any

from .catalog import num_txt
from .efficiency import compute_efficiency_delta
from .geometry import build_house_members, compute_house_geom
from .io_export import build_placement_rows, link_bom_to_placements
from .load_sizing import strength_margin
from .models import CrateDesign, CrateGeom, JobSpec, RuleResult, ShopConfig, StockCatalog
from .panel_nest import plan_panel_sheets
from .purchase import build_purchase_summary
from .rules import finish_design_rules
from .splices import plan_house_bom
from .stock_nest import plan_lumber_stock
from .validation import validate_inputs

_OVERRIDE_TO_CONFIG: dict[str, str] = {
    "ForkHMin": "fork_h_min",
    "ForkGapMin": "fork_gap_min",
    "PSkidMax": "p_skid_max",
    "SStrMax": "s_str_max",
    "SVertMax": "s_vert_max",
    "HRailMax": "h_rail_max",
    "SLidMax": "s_lid_max",
    "SLidShortMax": "s_lid_short_max",
    "DeckGapMin": "deck_gap_min",
    "DeckGapMax": "deck_gap_max",
    "DeckFit": "deck_fit",
    "DiagBracing": "diag_bracing",
    "StackLid": "stack_lid",
    "LidJoistMaxSp": "lid_joist_max_sp",
    "TierWA": "tier_wa",
    "TierWB": "tier_wb",
    "TierWC": "tier_wc",
    "TierTB": "tier_tb",
    "TierTC": "tier_tc",
    "FastType": "fast_type",
    "FastSpacing": "fast_spacing",
    "SpeciesGrade": "species_grade",
    "NotchWidth": "notch_width",
    "NotchDepth": "notch_depth",
    "ScabLenFactor": "scab_len_factor",
    "GussetThick": "gusset_thick",
    "SpliceFastPerSide": "splice_fast_per_side",
    "SpliceFastType": "splice_fast_type",
    "SpliceKeepOut": "splice_keep_out",
    "SpliceStagger": "splice_stagger",
    "LiftPoints": "lift_points",
    "PanelSpanMax": "panel_span_max",
    "ForkTineW": "fork_tine_w",
    "ForkTineClear": "fork_tine_clear",
    "ForkSpreadMax": "fork_spread_max",
    "FourWayOver": "four_way_over",
    "TipRatioMax": "tip_ratio_max",
    "LidFb": "lid_fb",
    "LumberPcf": "lumber_pcf",
    "SheathPsf": "sheath_psf",
    "DoNotStack": "do_not_stack",
    "CutRound": "cut_round",
    "CutMinLen": "cut_min_len",
    "RunnerMidOver": "runner_mid_over",
    "NestStockLens": "nest_stock_lens",
    "LoadSizing": "load_sizing",
    "SafetyFactor": "safety_factor",
    "MemberFb": "member_fb",
    "NearLimit": "near_limit",
    "DeckGapLoadMax": "deck_gap_load_max",
    "SkidSpanMax": "skid_span_max",
    "SnapTol": "snap_tol",
    "AutoSkidList": "auto_skid_list",
    "AutoStrList": "auto_str_list",
    "LoadSizeMaxRise": "load_size_max_rise",
    "WallFrameStyle": "wall_frame_style",
}

_OVERRIDE_TO_JOB: dict[str, str] = {
    "JobWeight": "product_weight_lb",
    "SkidBuild": "skid_build_legacy",
    "opt_Skid": "opt_skid",
    "opt_StrProf": "opt_str_prof",
    "opt_StrOrient": "opt_str_orient",
    "opt_Deck": "opt_deck",
    "opt_WallSheath": "wall_material",
    "N4": "wall_material",
    "opt_WallFrame": "opt_wall_frame",
    "opt_LidSheath": "lid_material",
    "N5": "lid_material",
    "opt_LidCleat": "opt_lid_cleat",
    "opt_ForkEntry": "opt_fork_entry",
    "opt_Runners": "opt_runners",
}

_STR_CFG_FIELDS = {
    "diag_bracing",
    "stack_lid",
    "fast_type",
    "species_grade",
    "splice_fast_type",
    "do_not_stack",
    "nest_stock_lens",
    "load_sizing",
    "auto_skid_list",
    "auto_str_list",
    "wall_frame_style",
}


def apply_test_overrides(
    job: JobSpec, config: ShopConfig, overrides: dict[str, Any]
) -> tuple[JobSpec, ShopConfig]:
    """Apply Excel named-cell / test-override keys to copies of JobSpec and ShopConfig."""
    j = replace(job)
    c = config.copy()
    for k, raw in overrides.items():
        val = "" if raw is None else str(raw).strip()
        if k in _OVERRIDE_TO_JOB:
            setattr(j, _OVERRIDE_TO_JOB[k], val)
        elif k in _OVERRIDE_TO_CONFIG:
            attr = _OVERRIDE_TO_CONFIG[k]
            if attr in _STR_CFG_FIELDS:
                setattr(c, attr, val)
            elif val == "":
                setattr(c, attr, None)
            else:
                setattr(c, attr, float(val))
    return j, c


def design_crate(
    job: JobSpec,
    config: ShopConfig | None = None,
    catalog: StockCatalog | None = None,
    compute_efficiency: bool = True,
) -> CrateDesign:
    cfg = ShopConfig.rev_af_defaults() if config is None else config.copy()
    cat = StockCatalog.rev_af_defaults() if catalog is None else catalog

    input_errors = validate_inputs(job, cfg)
    if input_errors:
        t10 = "INPUT ERROR: " + " | ".join(input_errors)
        return CrateDesign(
            job=job,
            config=cfg,
            geom=CrateGeom(),
            input_errors=input_errors,
            failed=True,
            t10_message=t10,
            t10_level="error",
            status_short=t10,
        )

    geom, rules = compute_house_geom(job, cfg, cat)
    if geom.fails:
        fail_txt = " | ".join(geom.fails)
        t10 = f"DESIGN FAIL: {fail_txt} - nothing generated"
        return CrateDesign(
            job=job,
            config=cfg,
            geom=geom,
            failed=True,
            rules=rules,
            t10_message=t10,
            t10_level="error",
            status_short=f"GENERATE FAILED - {fail_txt}",
        )

    members, panels, notches = build_house_members(geom, cfg)
    lumber_bom, panel_bom, hw_bom, splice_joints, splice_total, joint_total, sp_warns = plan_house_bom(
        geom, members, panels, cfg, cat, rules
    )
    if cfg.design_rules_on:
        finish_design_rules(geom, job, cfg, members, rules)

    kerf = max(0.0, float(job.kerf_in or 0.0))
    lumber_nest = plan_lumber_stock(lumber_bom, cat, cfg, kerf)
    panel_nest = plan_panel_sheets(panel_bom, cat, cfg, kerf)
    purchase = build_purchase_summary(lumber_nest, panel_nest, cat)

    all_warns: list[str] = []
    if geom.reorient_msg:
        all_warns.append(geom.reorient_msg)
    all_warns.extend(geom.warnings)
    all_warns.extend(sp_warns)
    if purchase.tbd_exclusion_note:
        all_warns.append(purchase.tbd_exclusion_note)
    if purchase.unplaced_note:
        all_warns.append(purchase.unplaced_note)

    all_notes = list(geom.notes)
    if not (cfg.fast_type or "").strip() or not (cfg.fast_spacing and cfg.fast_spacing > 0):
        all_notes.append("Fastener type / spacing blank: no sheathing fastener line on the BOM (configure in Shop Standards)")
    if not (cfg.species_grade or "").strip():
        all_notes.append("Lumber species / grade not set")
    else:
        all_notes.append(f"Lumber species / grade: {cfg.species_grade.strip()}")

    notes_str = " | ".join(f"NOTE: {n}" for n in all_notes)
    if not all_warns:
        t10_msg = "Geometry OK - " + (notes_str if notes_str else "no warnings")
        t10_lvl = "ok"
    else:
        t10_msg = "WARNING: " + " | ".join(all_warns) + (f" | {notes_str}" if notes_str else "")
        t10_lvl = "warn"

    margin, gov = strength_margin(geom, job, cfg)
    eff = None
    if compute_efficiency and cfg.efficiency_on:
        eff = compute_efficiency_delta(
            job, cfg, cat, geom, lumber_bom, panel_bom, lumber_nest, panel_nest, purchase, margin
        )

    placement = build_placement_rows(members, panels, notches, splice_joints, cfg)
    link_bom_to_placements(members, panels, splice_joints, placement, lumber_bom, panel_bom)
    status_short = (
        f"OD {num_txt(geom.od_l)}x{num_txt(geom.od_w)}x{num_txt(geom.od_h)}"
        + (" (pallet)" if geom.pallet_only else "")
        + f" | {purchase.total_boards} boards, {purchase.total_sheets} sheets, ${purchase.total_cost:,.2f}"
    )

    return CrateDesign(
        job=job,
        config=cfg,
        geom=geom,
        failed=False,
        members=members,
        panels=panels,
        notches=notches,
        lumber_bom=lumber_bom,
        panel_bom=panel_bom,
        hardware_bom=hw_bom,
        splice_joints=splice_joints,
        splice_total=splice_total,
        joint_total=joint_total,
        splice_warnings=sp_warns,
        rules=rules,
        lumber_nest=lumber_nest,
        panel_nest=panel_nest,
        purchase=purchase,
        efficiency=eff,
        placement_rows=placement,
        t10_message=t10_msg,
        t10_level=t10_lvl,
        status_short=status_short,
        strength_margin=margin,
        strength_gov=gov,
    )
