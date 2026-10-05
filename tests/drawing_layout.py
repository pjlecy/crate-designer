"""Sheet layout for the Rev AH crate drawing.

The same numbers are constants in sw_macros/ExportCrateWeldment.bas
(DRAW_MARGIN_FRAC, DRAW_ISO_FRAC, DRAW_FACTOR_MAX, DRAW_FACTOR_MIN).
SolidWorks is not involved: this is only where the views sit and how the
scale is chosen so each view fits its box.
"""
from __future__ import annotations

from dataclasses import dataclass

DRAW_MARGIN_FRAC = 0.05
DRAW_ISO_FRAC = 0.85
DRAW_FACTOR_MAX = 20.0
DRAW_FACTOR_MIN = 0.02


@dataclass(frozen=True)
class ViewBox:
    center_x: float
    center_y: float
    width: float
    height: float


def sheet_view_boxes(sheet_w: float, sheet_h: float) -> tuple[ViewBox, ViewBox]:
    """Front (or other ortho) box, then isometric box, in sheet meters.

    Landscape sheets put the ortho view on the left and the isometric on the
    right. Portrait sheets put the ortho view on top.
    """
    if sheet_w <= 0 or sheet_h <= 0:
        raise ValueError("sheet size must be positive")
    margin = DRAW_MARGIN_FRAC * min(sheet_w, sheet_h)
    if sheet_w >= sheet_h:
        col_w = (sheet_w - 3.0 * margin) / 2.0
        box_h = sheet_h - 2.0 * margin
        front = ViewBox(margin + col_w / 2.0, margin + box_h / 2.0, col_w, box_h)
        iso_h = box_h * DRAW_ISO_FRAC
        iso = ViewBox(sheet_w - margin - col_w / 2.0, margin + box_h / 2.0, col_w, iso_h)
        return front, iso
    row_h = (sheet_h - 3.0 * margin) / 2.0
    box_w = sheet_w - 2.0 * margin
    front = ViewBox(margin + box_w / 2.0, sheet_h - margin - row_h / 2.0, box_w, row_h)
    iso_h = row_h * DRAW_ISO_FRAC
    iso = ViewBox(margin + box_w / 2.0, margin + iso_h / 2.0, box_w, iso_h)
    return front, iso


def fitted_scale(
    current_scale: float,
    outline_w: float,
    outline_h: float,
    box_w: float,
    box_h: float,
) -> float | None:
    """New ScaleDecimal so the current outline fits the box. None if it cannot."""
    if min(current_scale, outline_w, outline_h, box_w, box_h) <= 0:
        return None
    factor = min(box_w / outline_w, box_h / outline_h)
    if factor > DRAW_FACTOR_MAX:
        factor = DRAW_FACTOR_MAX
    if factor < DRAW_FACTOR_MIN:
        factor = DRAW_FACTOR_MIN
    return current_scale * factor
