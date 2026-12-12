"""Input validation ported from UIHelpers.bas ValidateDesignerInputs / ValidateHouseInputs."""
from __future__ import annotations

import math

from .models import JobSpec, ShopConfig


def weight_input(raw: object) -> tuple[bool, float, str]:
    """Parse AE7 weight: positive number or weight class. Returns (valid, lb, class_label)."""
    s = str("" if raw is None else raw).strip()
    if not s:
        return False, 0.0, ""
    u = s.lower().replace(" ", "").replace(",", "").replace("\u2013", "-").replace("\u2014", "-")
    if u.endswith("lbs"):
        u = u[:-3]
    elif u.endswith("lb"):
        u = u[:-2]
    try:
        lb = float(u)
        if math.isfinite(lb) and lb > 0:
            return True, lb, ""
        return False, 0.0, ""
    except ValueError:
        pass
    if u in ("under500", "<500"):
        return True, 500.0, "under 500 lb"
    if u in ("500-1500", "500to1500"):
        return True, 1500.0, "500-1,500 lb"
    if u in ("over1500", ">1500"):
        return True, 1500.0, "over 1,500 lb"
    return False, 0.0, ""


def weight_needs_attention(cls: str) -> bool:
    return cls.lower() == "over 1,500 lb"


def _check_range(
    errors: list[str],
    val: object,
    label: str,
    lo: float,
    hi: float,
    allow_blank: bool,
    lo_inclusive: bool,
    whole_number: bool = False,
    ref_val: str = "",
) -> None:
    if val is None or (isinstance(val, str) and not val.strip()):
        if not allow_blank:
            msg = f"{label} is blank"
            if ref_val:
                msg += f" - enter it (reference value {ref_val}, confirm)"
            errors.append(msg)
        return
    try:
        num = float(val)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        errors.append(f"{label} is not a number")
        return
    if not math.isfinite(num):
        errors.append(f"{label} must be a finite number")
        return
    if whole_number and num != int(num):
        errors.append(f"{label} must be a whole number")
        return
    if (num < lo if lo_inclusive else num <= lo) or num > hi:
        op = "to" if lo_inclusive else "above"
        errors.append(f"{label} must be {op} {lo:g} up to {hi:g}")


def validate_inputs(job: JobSpec, config: ShopConfig) -> list[str]:
    """Validate JobSpec and ShopConfig inputs (matches ValidateDesignerInputs)."""
    errors: list[str] = []
    _check_range(errors, job.product_length_in, "Product length", 0, 480, False, False)
    _check_range(errors, job.product_width_in, "Product width", 0, 480, False, False)
    _check_range(errors, job.product_height_in, "Product height (0 = pallet)", 0, 240, False, True)
    _check_range(errors, job.air_gap_in, "Air gap per side", 0, 24, True, True)
    _check_range(errors, job.top_gap_in, "Top gap", 0, 24, True, True)
    _check_range(errors, job.bottom_cushion_gap_in, "Bottom cushion gap", 0, 24, True, True)
    _check_range(errors, job.kerf_in, "Kerf (D3)", 0, 0.5, False, True)

    ok_w, wt_lb, _ = weight_input(job.product_weight_lb)
    if ok_w:
        if wt_lb <= 0 or wt_lb > 20000:
            errors.append("Product weight must be from 1 to 20000 lb or a listed class")
    elif job.product_weight_lb is not None and str(job.product_weight_lb).strip():
        errors.append("Product weight must be from 1 to 20000 lb or a listed class")

    _check_range(errors, config.scab_len_factor, "Scab length factor", 0, 20, True, False)
    _check_range(errors, config.gusset_thick, "Gusset thickness", 0, 1.5, True, False)
    _check_range(errors, config.splice_fast_per_side, "Splice fasteners per side", 1, 50, True, True, True)
    _check_range(errors, config.splice_keep_out, "Splice keep-out distance", 0, 60, True, True)
    _check_range(errors, config.splice_stagger, "Splice stagger", 0, 120, True, True)
    _check_range(errors, config.lift_points, "Lift / tie-down points", 0, 240, True, False)

    # House style limits
    _check_range(errors, config.p_skid_max, "Max skid spacing", 5.5, 240, False, True, ref_val="27.25")
    _check_range(errors, config.s_str_max, "Max stringer spacing", 5.5, 240, False, True, ref_val="12.8125")
    _check_range(errors, config.s_vert_max, "Max vertical stud spacing", 0, 240, False, False, ref_val="53")
    _check_range(errors, config.h_rail_max, "Max horizontal rail spacing", 0, 240, False, False, ref_val="29")
    _check_range(errors, config.s_lid_max, "Max lid cleat spacing (long)", 0, 240, False, False, ref_val="56.125")
    _check_range(errors, config.s_lid_short_max, "Max lid cleat spacing (short)", 0, 240, False, False, ref_val="28")
    _check_range(errors, config.deck_gap_min, "Minimum deck gap", 0, 5, False, True, ref_val="0.1")
    _check_range(errors, config.deck_fit, "Deck fit clearance", 0, 2, False, True, ref_val="0")
    _check_range(errors, config.deck_gap_max, "Maximum deck gap", 0, 12, True, False)
    _check_range(errors, config.fork_h_min, "Minimum fork-entry height", 0, 24, True, False)
    _check_range(errors, config.fork_gap_min, "Least gap between skids", 0, 240, True, False)
    _check_range(errors, config.lid_joist_max_sp, "Lid joist max spacing", 0, 240, True, False)
    _check_range(errors, config.tier_wa, "Tier A max weight", 0, 100000, True, False)
    _check_range(errors, config.tier_wb, "Tier B max weight", 0, 100000, True, False)
    _check_range(errors, config.tier_wc, "Tier C max weight", 0, 100000, True, False)
    _check_range(errors, config.tier_tb, "Tier B sheathing thickness", 0, 3, True, False)
    _check_range(errors, config.tier_tc, "Tier C sheathing thickness", 0, 3, True, False)
    _check_range(errors, config.fast_spacing, "Fastener spacing", 0, 48, True, False)
    _check_range(errors, config.notch_width, "4-way NotchWidth", 0, 48, False, False, ref_val="9")
    _check_range(errors, config.notch_depth, "4-way NotchDepth", 0, 6, False, False, ref_val="1.5")

    for name, val in (
        ("DiagBracing", job.diagonal_bracing or config.diag_bracing),
        ("StackLid", job.stackable_lid or config.stack_lid),
    ):
        u = (val or "").strip().upper()
        if u not in ("", "YES", "NO"):
            errors.append(f'{name} must be Yes or No, not "{val}"')

    if config.tier_wa and config.tier_wa > 0 and config.tier_wb and config.tier_wb > 0:
        if config.tier_wb < config.tier_wa:
            errors.append("Tier B max weight must not be below Tier A max weight")
    if config.tier_wb and config.tier_wb > 0 and config.tier_wc and config.tier_wc > 0:
        if config.tier_wc < config.tier_wb:
            errors.append("Tier C max weight must not be below Tier B max weight")
    return errors
