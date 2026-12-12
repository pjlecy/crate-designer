"""Version-agnostic SolidWorks (2020-2026+) COM builder with Rev AG/AH fixes."""
from __future__ import annotations

import logging
import math
import sys
import threading
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Sequence

from ..catalog import num_txt
from ..models import CrateDesign, PlacementRow
from .geometry3d import mitered_diag_polygon, parse_rgb, placement_row_frame
from .spec import FOLDER_ORDER, group_folder_name

_SW_COM_LOCK = threading.Lock()
SW_FOLDER_CONTAINING = 2

INCH_TO_M = 0.0254
M3_TO_IN3 = 1.0 / (INCH_TO_M**3)
NOTCH_OVERSIZE = 0.01
NOTCH_VOL_TOL = 0.01
SWBODYCUT = 15902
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


@dataclass
class SolidWorksResult:
    ok: bool
    status: str  # "OK", "PARTIAL", "FAILED"
    sw_version: str = ""
    part_path: str = ""
    drawing_path: str = ""
    built_count: int = 0
    failed_count: int = 0
    extrude_fallback_count: int = 0
    notch_ok_count: int = 0
    notch_fail_count: int = 0
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    log_path: str = ""


def _pack_doubles(vals: Sequence[float]) -> Any:
    """Pack floats as VT_ARRAY|VT_R8 VARIANT for SW 2024+ late-bound COM calls."""
    floats = [float(v) for v in vals]
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore

        return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, floats)
    except Exception:
        return tuple(floats)


def _byref_long(initial: int = 0) -> Any:
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore

        return win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, initial)
    except Exception:
        return initial


def is_solidworks_available() -> bool:
    """Probe Windows registry for SldWorks.Application without launching SolidWorks."""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"SldWorks.Application\CLSID"):
            return True
    except Exception:
        return False


def _body_box_dims(body: Any) -> tuple[float, float, float] | None:
    try:
        box = body.GetBodyBox()
        if box and len(box) >= 6:
            return (abs(box[3] - box[0]), abs(box[4] - box[1]), abs(box[5] - box[2]))
    except Exception:
        pass
    return None


def _try_box_api(modeler: Any, sx_m: float, sy_m: float, sz_m: float) -> tuple[Any, str]:
    """Cascade CreateBodyFromBox3 -> CreateBodyFromBox2 -> CreateBodyFromBox."""
    tol = max(1e-5, 0.01 * min(sx_m, sy_m, sz_m))
    attempts = (
        ("orig", (sx_m / 2.0, sy_m / 2.0, sz_m / 2.0, 1.0, 0.0, 0.0, sx_m, sy_m, sz_m)),
        ("swapped", (sx_m / 2.0, sy_m / 2.0, sz_m / 2.0, 1.0, 0.0, 0.0, sx_m, sz_m, sy_m)),
    )
    apis = ("CreateBodyFromBox3", "CreateBodyFromBox2", "CreateBodyFromBox")
    for tag, bd in attempts:
        packed = _pack_doubles(bd)
        for api_name in apis:
            fn = getattr(modeler, api_name, None)
            if fn is None:
                continue
            for arg in (packed, bd):
                try:
                    body = fn(arg)
                except Exception:
                    body = None
                if body is None:
                    continue
                dims = _body_box_dims(body)
                if dims is None or (
                    abs(dims[0] - sx_m) <= tol
                    and abs(dims[1] - sy_m) <= tol
                    and abs(dims[2] - sz_m) <= tol
                ):
                    return body, f"{api_name}-{tag}"
    return None, ""


def _create_member_body(modeler: Any, math_util: Any, row: PlacementRow) -> tuple[Any, str]:
    frame = placement_row_frame(row, sw_y_up=True)
    if frame is None:
        return None, "degenerate-frame"
    orig, e1, e2, e3, sz = frame
    sx_m, sy_m, sz_m = sz[0] * INCH_TO_M, sz[1] * INCH_TO_M, sz[2] * INCH_TO_M
    body, api = _try_box_api(modeler, sx_m, sy_m, sz_m)
    if body is None:
        return None, "modeler-null"

    # Rigid transform translating origin box into oriented crate frame
    xf_arr = _pack_doubles([
        e1[0], e1[1], e1[2],
        e2[0], e2[1], e2[2],
        e3[0], e3[1], e3[2],
        orig[0] * INCH_TO_M, orig[1] * INCH_TO_M, orig[2] * INCH_TO_M,
        1.0, 0.0, 0.0, 0.0,
    ])
    try:
        xform = math_util.CreateTransform(xf_arr)
        if xform is None:
            return None, "CreateTransform-null"
        if not body.ApplyTransform(xform):
            return None, "ApplyTransform-false"
    except Exception as exc:
        return None, f"transform-err:{exc}"
    return body, api


def _find_ref_plane(
    part: Any,
    preferred: tuple[str, ...] = ("Front Plane",),
    fallback_index: int = 0,
) -> str | None:
    """Locate a reference plane by localized name, falling back by feature-tree order."""
    for candidate in preferred:
        try:
            if part.Extension.SelectByID2(candidate, "PLANE", 0, 0, 0, False, 0, None, 0):
                part.ClearSelection2(True)
                return candidate
        except Exception:
            pass
    planes: list[str] = []
    try:
        feat = part.FirstFeature()
        while feat is not None:
            if str(getattr(feat, "GetTypeName2", lambda: "")()).lower() == "refplane":
                planes.append(str(feat.Name))
            feat = feat.GetNextFeature()
    except Exception:
        pass
    if 0 <= fallback_index < len(planes):
        return planes[fallback_index]
    return planes[0] if (fallback_index == 0 and planes) else None


def _extrude_sketch_params(start_m: float) -> tuple[int, float, bool]:
    """Use swStartSketchPlane (0) when flush on plane, else swStartOffset (3)."""
    if abs(start_m) <= 1e-7:
        return 0, 0.0, False
    return 3, abs(start_m), start_m < 0.0


def _finish_boss_extrude(fm: Any, depth_m: float, start_m: float) -> tuple[Any, str]:
    t0, off, flip_start = _extrude_sketch_params(start_m)
    feat = None
    api = ""
    if hasattr(fm, "FeatureExtrusion3"):
        feat = fm.FeatureExtrusion3(
            True, False, False, 0, 0, depth_m, 0.0,
            False, False, False, False, 0.0, 0.0,
            False, False, False, False, False, True, True, t0, off, flip_start,
        )
        api = "FeatureExtrusion3"
    if feat is None and hasattr(fm, "FeatureExtrusion2"):
        feat = fm.FeatureExtrusion2(
            True, False, False, 0, 0, depth_m, 0.0,
            False, False, False, False, 0.0, 0.0,
            False, False, False, False, False, True, True, t0, off, flip_start,
        )
        api = "FeatureExtrusion2"
    return (feat, api) if feat is not None else (None, "extrude-null")


def _extrude_diag_fallback(part: Any, row: PlacementRow) -> tuple[Any, str]:
    """Extrude a mitered diagonal brace from its clipped 2D bay polygon on Front/Right Plane."""
    poly = mitered_diag_polygon(row)
    if poly is None:
        return None, "degenerate-diag"
    ax, t_c, clipped = poly
    if row.thick_in <= 0:
        return None, "non-positive-thickness"

    if ax == "Y":
        plane = _find_ref_plane(part, ("Front Plane",), fallback_index=0)
        if not plane:
            return None, "no-front-plane"
        # Side wall: u=X_crate -> X_sw, v=Z_crate -> Y_sw, thickness=Y_crate -> -Z_sw
        start_m = -(t_c + row.thick_in / 2.0) * INCH_TO_M
    else:
        plane = _find_ref_plane(part, ("Right Plane",), fallback_index=2)
        if not plane:
            return None, "no-right-plane"
        # End wall: Right Plane local (X=-Z_sw=+Y_crate=u, Y=+Y_sw=+Z_crate=v), extrude +X_sw=+X_crate
        start_m = (t_c - row.thick_in / 2.0) * INCH_TO_M

    depth_m = row.thick_in * INCH_TO_M
    sm = part.SketchManager
    prev_add_db = getattr(sm, "AddToDB", None)
    prev_disp = getattr(sm, "DisplayWhenAdded", None)
    sketch_open = False
    try:
        try:
            sm.AddToDB = True
            sm.DisplayWhenAdded = False
        except Exception:
            pass
        part.ClearSelection2(True)
        part.Extension.SelectByID2(plane, "PLANE", 0, 0, 0, False, 0, None, 0)
        sm.InsertSketch(True)
        sketch_open = True
        n = len(clipped)
        for i in range(n):
            u0, v0 = clipped[i]
            u1, v1 = clipped[(i + 1) % n]
            sm.CreateLine(u0 * INCH_TO_M, v0 * INCH_TO_M, 0.0, u1 * INCH_TO_M, v1 * INCH_TO_M, 0.0)
        # Keep sketch open & selected for FeatureExtrusion3/2 (which consumes and closes it)
        feat, api = _finish_boss_extrude(part.FeatureManager, depth_m, start_m)
        if feat is not None:
            sketch_open = False
        return feat, api
    except Exception as exc:
        return None, f"diag-extrude-err:{exc}"
    finally:
        if sketch_open:
            try:
                sm.InsertSketch(True)
            except Exception:
                pass
        try:
            if prev_add_db is not None:
                sm.AddToDB = prev_add_db
            if prev_disp is not None:
                sm.DisplayWhenAdded = prev_disp
        except Exception:
            pass


def _extrude_aligned_fallback(part: Any, row: PlacementRow) -> tuple[Any, str]:
    """Rev AG SW 2024 fallback: axis-aligned or mitered-diag multi-body boss extrude."""
    if row.group.strip().lower() == "diag":
        return _extrude_diag_fallback(part, row)

    frame = placement_row_frame(row, sw_y_up=True)
    if frame is None:
        return None, "degenerate-frame"
    orig, e1, e2, e3, sz = frame
    corners = []
    for u in (0.0, sz[0]):
        for v in (0.0, sz[1]):
            for w in (0.0, sz[2]):
                corners.append((
                    (orig[0] + u * e1[0] + v * e2[0] + w * e3[0]) * INCH_TO_M,
                    (orig[1] + u * e1[1] + v * e2[1] + w * e3[1]) * INCH_TO_M,
                    (orig[2] + u * e1[2] + v * e2[2] + w * e3[2]) * INCH_TO_M,
                ))
    xs = [c[0] for c in corners]
    ys = [c[1] for c in corners]
    zs = [c[2] for c in corners]
    # Check axis alignment (non-diag angled members cannot use axis-aligned rectangle extrude)
    vol_box = (max(xs) - min(xs)) * (max(ys) - min(ys)) * (max(zs) - min(zs))
    vol_mem = sz[0] * sz[1] * sz[2] * (INCH_TO_M**3)
    if vol_box <= 0 or abs(vol_box - vol_mem) / vol_mem > 0.02:
        return None, "angled-member-skip"

    x0, x1 = min(xs), max(xs)
    y0, y1 = min(ys), max(ys)
    z0, z1 = min(zs), max(zs)
    dz = z1 - z0
    if dz <= 1e-6:
        return None, "non-positive-depth"

    plane = _find_ref_plane(part, ("Front Plane",), fallback_index=0)
    if not plane:
        return None, "no-front-plane"
    sm = part.SketchManager
    prev_add_db = getattr(sm, "AddToDB", None)
    prev_disp = getattr(sm, "DisplayWhenAdded", None)
    sketch_open = False
    try:
        try:
            sm.AddToDB = True
            sm.DisplayWhenAdded = False
        except Exception:
            pass
        part.ClearSelection2(True)
        part.Extension.SelectByID2(plane, "PLANE", 0, 0, 0, False, 0, None, 0)
        sm.InsertSketch(True)
        sketch_open = True
        sm.CreateCornerRectangle(x0, y0, 0.0, x1, y1, 0.0)
        # Keep sketch open & selected for FeatureExtrusion3/2 (which consumes and closes it)
        feat, api = _finish_boss_extrude(part.FeatureManager, dz, z0)
        if feat is not None:
            sketch_open = False
        return feat, api
    except Exception as exc:
        return None, f"extrude-err:{exc}"
    finally:
        if sketch_open:
            try:
                sm.InsertSketch(True)
            except Exception:
                pass
        try:
            if prev_add_db is not None:
                sm.AddToDB = prev_add_db
            if prev_disp is not None:
                sm.DisplayWhenAdded = prev_disp
        except Exception:
            pass


def _body_volume_in3(body: Any) -> float:
    try:
        mp = body.GetMassProperties(0)
        if mp and len(mp) > 5:
            return abs(float(mp[5])) * M3_TO_IN3
    except Exception:
        pass
    return -1.0


def _trim_diag_to_bay(
    body: Any,
    row: PlacementRow,
    modeler: Any,
    math_util: Any,
    log: logging.Logger,
) -> tuple[Any, bool]:
    """Boolean-trim any protruding diagonal brace corners flush with its framing bay.

    Returns (trimmed_body, trim_ok). trim_ok is False if any required trim cut failed.
    """
    ax = (row.thick_axis or "").strip().upper()[:1]
    if ax not in ("X", "Y") or row.face_in <= 0 or row.thick_in <= 0:
        return body, True
    frame = placement_row_frame(row, sw_y_up=False)
    if frame is None:
        return body, True
    orig, e1, e2, _e3, sz = frame
    us: list[float] = []
    vs: list[float] = []
    for uu in (0.0, sz[0]):
        for vv in (0.0, sz[1]):
            px = orig[0] + uu * e1[0] + vv * e2[0]
            py = orig[1] + uu * e1[1] + vv * e2[1]
            pz = orig[2] + uu * e1[2] + vv * e2[2]
            us.append(px if ax == "Y" else py)
            vs.append(pz)

    u_lo, u_hi = min(row.x1, row.x2), max(row.x1, row.x2)
    if ax == "X":
        u_lo, u_hi = min(row.y1, row.y2), max(row.y1, row.y2)
    v_lo, v_hi = min(row.z1, row.z2), max(row.z1, row.z2)

    pad = max(2.0, row.face_in * 2.0)
    t_mid = row.y1 if ax == "Y" else row.x1
    t_span = row.thick_in + 2.0
    v_span = (v_hi - v_lo) + 2.0 * pad
    u_span = (u_hi - u_lo) + 2.0 * pad
    v_mid = (v_lo + v_hi) / 2.0
    u_mid = (u_lo + u_hi) / 2.0

    trim_specs: list[PlacementRow] = []
    if min(us) < u_lo - 1e-3:
        x_lo, x_hi = u_lo - pad, u_lo
        if ax == "Y":
            trim_specs.append(PlacementRow(
                member_id=f"{row.member_id}_TU0", group="DiagTrim", profile_key="",
                qty_instance=1, x1=x_lo, y1=t_mid, z1=v_mid, x2=x_hi, y2=t_mid, z2=v_mid,
                length=pad, description="", face_in=v_span, thick_in=t_span, thick_axis="Y",
            ))
        else:
            trim_specs.append(PlacementRow(
                member_id=f"{row.member_id}_TU0", group="DiagTrim", profile_key="",
                qty_instance=1, x1=t_mid, y1=x_lo, z1=v_mid, x2=t_mid, y2=x_hi, z2=v_mid,
                length=pad, description="", face_in=v_span, thick_in=t_span, thick_axis="X",
            ))
    if max(us) > u_hi + 1e-3:
        x_lo, x_hi = u_hi, u_hi + pad
        if ax == "Y":
            trim_specs.append(PlacementRow(
                member_id=f"{row.member_id}_TU1", group="DiagTrim", profile_key="",
                qty_instance=1, x1=x_lo, y1=t_mid, z1=v_mid, x2=x_hi, y2=t_mid, z2=v_mid,
                length=pad, description="", face_in=v_span, thick_in=t_span, thick_axis="Y",
            ))
        else:
            trim_specs.append(PlacementRow(
                member_id=f"{row.member_id}_TU1", group="DiagTrim", profile_key="",
                qty_instance=1, x1=t_mid, y1=x_lo, z1=v_mid, x2=t_mid, y2=x_hi, z2=v_mid,
                length=pad, description="", face_in=v_span, thick_in=t_span, thick_axis="X",
            ))
    if min(vs) < v_lo - 1e-3:
        vc = v_lo - pad / 2.0
        if ax == "Y":
            trim_specs.append(PlacementRow(
                member_id=f"{row.member_id}_TV0", group="DiagTrim", profile_key="",
                qty_instance=1, x1=u_mid - u_span / 2.0, y1=t_mid, z1=vc, x2=u_mid + u_span / 2.0, y2=t_mid, z2=vc,
                length=u_span, description="", face_in=pad, thick_in=t_span, thick_axis="Y",
            ))
        else:
            trim_specs.append(PlacementRow(
                member_id=f"{row.member_id}_TV0", group="DiagTrim", profile_key="",
                qty_instance=1, x1=t_mid, y1=u_mid - u_span / 2.0, z1=vc, x2=t_mid, y2=u_mid + u_span / 2.0, z2=vc,
                length=u_span, description="", face_in=pad, thick_in=t_span, thick_axis="X",
            ))
    if max(vs) > v_hi + 1e-3:
        vc = v_hi + pad / 2.0
        if ax == "Y":
            trim_specs.append(PlacementRow(
                member_id=f"{row.member_id}_TV1", group="DiagTrim", profile_key="",
                qty_instance=1, x1=u_mid - u_span / 2.0, y1=t_mid, z1=vc, x2=u_mid + u_span / 2.0, y2=t_mid, z2=vc,
                length=u_span, description="", face_in=pad, thick_in=t_span, thick_axis="Y",
            ))
        else:
            trim_specs.append(PlacementRow(
                member_id=f"{row.member_id}_TV1", group="DiagTrim", profile_key="",
                qty_instance=1, x1=t_mid, y1=u_mid - u_span / 2.0, z1=vc, x2=t_mid, y2=u_mid + u_span / 2.0, z2=vc,
                length=u_span, description="", face_in=pad, thick_in=t_span, thick_axis="X",
            ))

    cur = body
    all_ok = True
    for spec in trim_specs:
        tool, _ = _create_member_body(modeler, math_util, spec)
        if tool is None:
            all_ok = False
            continue
        try:
            res = cur.Operations2(SWBODYCUT, tool, _byref_long(0))
            bodies = list(res) if isinstance(res, (tuple, list)) else ([res] if res is not None else [])
            if len(bodies) == 1 and bodies[0] is not None:
                v_after = _body_volume_in3(bodies[0])
                if v_after < 0 or v_after > 1e-4:
                    cur = bodies[0]
                else:
                    all_ok = False
            else:
                all_ok = False
        except Exception as exc:
            all_ok = False
            log.debug("Diag trim skipped for %s: %s", spec.member_id, exc)
    return cur, all_ok


def _apply_notches_to_body(
    body: Any,
    notch_rows: list[PlacementRow],
    modeler: Any,
    math_util: Any,
    log: logging.Logger,
) -> tuple[Any, int, int]:
    ok_cnt = 0
    fail_cnt = 0
    cur = body
    for nt in notch_rows:
        # Apply Rev Z/AF notch oversize in crate Z/X BEFORE csv_to_sw frame transform
        oversized = PlacementRow(
            member_id=nt.member_id,
            group="NotchTool",
            profile_key=nt.profile_key,
            qty_instance=1,
            x1=nt.x1,
            y1=nt.y1,
            z1=nt.z1 - NOTCH_OVERSIZE / 2.0,
            x2=nt.x2,
            y2=nt.y2,
            z2=nt.z2 - NOTCH_OVERSIZE / 2.0,
            length=nt.length,
            description=nt.description,
            face_in=nt.face_in + 2.0 * NOTCH_OVERSIZE,
            thick_in=nt.thick_in + NOTCH_OVERSIZE,
            thick_axis=nt.thick_axis or "Z",
        )
        tool, _ = _create_member_body(modeler, math_util, oversized)
        if tool is None:
            fail_cnt += 1
            log.error("Notch tool build failed for %s -> %s", nt.member_id, nt.splice_id)
            continue

        vol_before = _body_volume_in3(cur)
        tool_vol = abs(oversized.y2 - oversized.y1) * oversized.face_in * oversized.thick_in
        err_ref = _byref_long(0)
        try:
            res = cur.Operations2(SWBODYCUT, tool, err_ref)
        except Exception as exc:
            log.error("Notch Operations2 raised for %s: %s", nt.member_id, exc)
            fail_cnt += 1
            continue

        bodies = list(res) if isinstance(res, (tuple, list)) else ([res] if res is not None else [])
        if len(bodies) != 1 or bodies[0] is None:
            fail_cnt += 1
            log.error("Notch Boolean returned %d bodies for %s", len(bodies), nt.member_id)
            continue

        vol_after = _body_volume_in3(bodies[0])
        if vol_before >= 0 and vol_after >= 0:
            drop = vol_before - vol_after
            if not (drop > NOTCH_VOL_TOL and drop <= tool_vol + NOTCH_VOL_TOL):
                fail_cnt += 1
                log.error(
                    "Notch volume check failed for %s: drop=%.4f, tool_vol=%.4f",
                    nt.member_id, drop, tool_vol,
                )
                continue

        cur = bodies[0]
        ok_cnt += 1
    return cur, ok_cnt, fail_cnt


def sheet_view_boxes(sheet_w: float, sheet_h: float) -> tuple[ViewBox, ViewBox]:
    """Rev AH drawing sheet layout: front/ortho box + isometric box in sheet meters."""
    if sheet_w <= 0 or sheet_h <= 0:
        raise ValueError("sheet size must be positive")
    margin = DRAW_MARGIN_FRAC * min(sheet_w, sheet_h)
    if sheet_w >= sheet_h:
        col_w = (sheet_w - 3.0 * margin) / 2.0
        box_h = sheet_h - 2.0 * margin
        front = ViewBox(margin + col_w / 2.0, margin + box_h / 2.0, col_w, box_h)
        iso = ViewBox(sheet_w - margin - col_w / 2.0, margin + box_h / 2.0, col_w, box_h * DRAW_ISO_FRAC)
        return front, iso
    row_h = (sheet_h - 3.0 * margin) / 2.0
    box_w = sheet_w - 2.0 * margin
    front = ViewBox(margin + box_w / 2.0, sheet_h - margin - row_h / 2.0, box_w, row_h)
    iso = ViewBox(margin + box_w / 2.0, margin + (row_h * DRAW_ISO_FRAC) / 2.0, box_w, row_h * DRAW_ISO_FRAC)
    return front, iso


def sheet_view_boxes_4(sheet_w: float, sheet_h: float) -> dict[str, ViewBox]:
    """4-quadrant drawing layout (Top / Iso upper row, Front / Right lower row)."""
    if sheet_w <= 0 or sheet_h <= 0:
        raise ValueError("sheet size must be positive")
    margin = DRAW_MARGIN_FRAC * min(sheet_w, sheet_h)
    usable_w = max(0.05, sheet_w - 3.0 * margin)
    usable_h = max(0.05, sheet_h - 3.0 * margin)
    col_w = usable_w / 2.0
    row_h = usable_h / 2.0
    cx_l = margin + col_w / 2.0
    cx_r = margin * 2.0 + 1.5 * col_w
    cy_b = margin + row_h / 2.0
    cy_t = margin * 2.0 + 1.5 * row_h
    return {
        "top": ViewBox(cx_l, cy_t, col_w, row_h),
        "iso": ViewBox(cx_r, cy_t, col_w * DRAW_ISO_FRAC, row_h * DRAW_ISO_FRAC),
        "front": ViewBox(cx_l, cy_b, col_w, row_h),
        "right": ViewBox(cx_r, cy_b, col_w, row_h),
    }


def fitted_scale(
    current_scale: float, outline_w: float, outline_h: float, box_w: float, box_h: float
) -> float | None:
    if min(current_scale, outline_w, outline_h, box_w, box_h) <= 0:
        return None
    factor = max(DRAW_FACTOR_MIN, min(DRAW_FACTOR_MAX, min(box_w / outline_w, box_h / outline_h)))
    return current_scale * factor


def _fit_draw_view(view: Any, box: ViewBox) -> None:
    if view is None:
        return
    try:
        try:
            view.UseSheetScale = 0
        except Exception:
            pass
        view.Position = _pack_doubles([box.center_x, box.center_y])
        ol = view.GetOutline()
        if ol and len(ol) >= 4:
            ow = abs(float(ol[2]) - float(ol[0]))
            oh = abs(float(ol[3]) - float(ol[1]))
            cur_s = float(getattr(view, "ScaleDecimal", 1.0) or 1.0)
            new_s = fitted_scale(cur_s, ow, oh, box.width, box.height)
            if new_s is not None:
                try:
                    view.ScaleDecimal = new_s
                except Exception:
                    view.ScaleRatio = _pack_doubles([new_s, 1.0])
    except Exception:
        pass


def _close_open_doc_if_loaded(sw_app: Any, target: Path, log: logging.Logger) -> None:
    """Close an already-open SolidWorks document matching target path or filename before SaveAs overwrite."""
    close_doc = getattr(sw_app, "CloseDoc", None)
    if close_doc is None:
        return
    closed_titles: set[str] = set()
    get_doc = getattr(sw_app, "GetOpenDocumentByName", None)
    if get_doc is not None:
        try:
            doc = get_doc(str(target))
            if doc is not None:
                title = ""
                try:
                    title = str(doc.GetTitle() or "")
                except Exception:
                    title = ""
                key = title or str(target)
                close_doc(key)
                closed_titles.add(key.lower())
                log.info("Closed previously open SolidWorks document: %s", key)
        except Exception as exc:
            log.debug("Close open doc skipped for %s: %s", target, exc)

    get_docs = getattr(sw_app, "GetDocuments", None)
    if get_docs is not None:
        try:
            target_name_l = target.name.lower()
            target_stem_l = target.stem.lower()
            for doc in get_docs() or ():
                if doc is None:
                    continue
                dpath = ""
                dtitle = ""
                try:
                    dpath = str(doc.GetPathName() or "")
                except Exception:
                    pass
                try:
                    dtitle = str(doc.GetTitle() or "")
                except Exception:
                    pass
                matches_name = (
                    (dpath and Path(dpath).name.lower() == target_name_l)
                    or dtitle.lower() in (target_name_l, target_stem_l)
                )
                key = dtitle or dpath
                if matches_name and key and key.lower() not in closed_titles:
                    close_doc(key)
                    closed_titles.add(key.lower())
                    log.info("Closed same-name SolidWorks document blocking SaveAs: %s", key)
        except Exception as exc:
            log.debug("GetDocuments collision check skipped for %s: %s", target, exc)


def _create_optional_drawing(
    sw_app: Any, part_path: Path, template_path: str | Path | None, log: logging.Logger
) -> tuple[str, list[str]]:
    warns: list[str] = []
    if not template_path:
        return "", warns
    tpl = Path(template_path)
    if not tpl.is_file():
        msg = f"Drawing template not found ({tpl}); skipped .SLDDRW creation."
        log.warning(msg)
        return "", [msg]
    try:
        if tpl.suffix.lower() == ".slddrt":
            default_drw = ""
            try:
                default_drw = str(sw_app.GetUserPreferenceStringValue(10) or "")
            except Exception:
                default_drw = ""
            if not default_drw or not Path(default_drw).is_file():
                msg = "Cannot apply .slddrt sheet format without a default SolidWorks .drwdot template configured."
                log.warning(msg)
                return "", [msg]
            draw_doc = sw_app.NewDocument(default_drw, 0, 0.0, 0.0)
            if draw_doc is None:
                return "", ["SolidWorks NewDocument returned None for default drawing template."]
            sheet = draw_doc.GetCurrentSheet() if hasattr(draw_doc, "GetCurrentSheet") else None
            props = sheet.GetProperties() if sheet and hasattr(sheet, "GetProperties") else None
            sh_w = float(props[5]) if props and len(props) > 6 else 0.4318
            sh_h = float(props[6]) if props and len(props) > 6 else 0.2794
            sh_name = str(sheet.GetName()) if sheet and hasattr(sheet, "GetName") else "Sheet1"
            applied = False
            if hasattr(draw_doc, "SetupSheet6"):
                applied = bool(draw_doc.SetupSheet6(sh_name, 12, 12, 1.0, 1.0, False, str(tpl), sh_w, sh_h, "Default", True))
            elif hasattr(draw_doc, "SetupSheet5"):
                applied = bool(draw_doc.SetupSheet5(sh_name, 12, 12, 1.0, 1.0, False, str(tpl), sh_w, sh_h, "Default", True))
            if not applied:
                warns.append(f"SetupSheet did not confirm sheet format ({tpl.name}); using default sheet.")
        else:
            draw_doc = sw_app.NewDocument(str(tpl), 0, 0.0, 0.0)
            if draw_doc is None:
                return "", ["SolidWorks NewDocument returned None for drawing template."]

        sheet = draw_doc.GetCurrentSheet() if hasattr(draw_doc, "GetCurrentSheet") else None
        props = sheet.GetProperties() if sheet and hasattr(sheet, "GetProperties") else None
        sw_w = float(props[5]) if props and len(props) > 6 else 0.4318
        sw_h = float(props[6]) if props and len(props) > 6 else 0.2794
        boxes = sheet_view_boxes_4(sw_w, sw_h)
        created_views = 0
        for key, model_view in (("front", "*Front"), ("top", "*Top"), ("right", "*Right"), ("iso", "*Isometric")):
            box = boxes[key]
            vw = draw_doc.CreateDrawViewFromModelView3(str(part_path), model_view, box.center_x, box.center_y, 0.0)
            if vw is None:
                warns.append(f"Drawing view '{model_view}' returned None.")
            else:
                _fit_draw_view(vw, box)
                created_views += 1
        if created_views == 0:
            return "", warns + ["SolidWorks drawing view creation returned 0 views; skipped saving blank .SLDDRW."]
        try:
            if hasattr(draw_doc, "ForceRebuild3"):
                draw_doc.ForceRebuild3(False)
        except Exception:
            pass
        drw_path = part_path.with_suffix(".SLDDRW")
        _close_open_doc_if_loaded(sw_app, drw_path, log)
        d_err = _byref_long(0)
        d_warn = _byref_long(0)
        drw_ok = bool(draw_doc.Extension.SaveAs3(str(drw_path), 0, 1, None, None, d_err, d_warn))
        if not drw_ok:
            msg = f"Failed to save SolidWorks drawing to {drw_path} (error={getattr(d_err, 'value', d_err)})."
            log.warning(msg)
            warns.append(msg)
            return "", warns
        return str(drw_path), warns
    except Exception as exc:
        msg = f"Optional drawing creation skipped: {exc}"
        log.warning(msg)
        return "", [msg]


def _setup_logger(log_path: Path) -> logging.Logger:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger(f"crate_sw_{id(log_path)}")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    logger.addHandler(fh)
    return logger


def _connect_sw() -> Any:
    import win32com.client  # type: ignore

    try:
        return win32com.client.GetActiveObject("SldWorks.Application")
    except Exception:
        return win32com.client.Dispatch("SldWorks.Application")


def _stamp_custom_properties(part: Any, design: CrateDesign) -> None:
    try:
        mgr = part.Extension.CustomPropertyManager("")
        geom = design.geom
        props = {
            "JobNo": design.job.job_no or "Unassigned",
            "Customer": design.job.customer or "",
            "Product": design.job.product or "",
            "CrateOD": f"{num_txt(geom.od_l)} x {num_txt(geom.od_w)} x {num_txt(geom.od_h)} in",
            "ProductWeightInfo": f"{design.rules.weight_line}",
            "BoardFeet": f"{design.purchase.total_board_feet:.1f}",
            "Generator": "crate-engine (Python COM)",
        }
        for k, v in props.items():
            if v:
                mgr.Add3(k, 30, str(v), 2)
    except Exception:
        pass


def _make_feature_folder(part: Any, feats: list[Any], folder_name: str, log: logging.Logger) -> bool:
    """Group consecutive SolidWorks features into a named FeatureManager folder."""
    if not feats:
        return False
    fm = getattr(part, "FeatureManager", None)
    insert_fn = getattr(fm, "InsertFeatureTreeFolder2", None) if fm is not None else None
    if insert_fn is None:
        return False
    try:
        part.ClearSelection2(True)
        selected = 0
        for feat in feats:
            sel_fn = getattr(feat, "Select2", None)
            if sel_fn is not None and sel_fn(True, 0):
                selected += 1
        if selected == 0:
            return False
        fold = insert_fn(SW_FOLDER_CONTAINING)
        if fold is None:
            return False
        try:
            fold.Name = folder_name
        except Exception:
            pass
        part.ClearSelection2(True)
        return True
    except Exception as exc:
        log.debug("Feature folder '%s' skipped: %s", folder_name, exc)
        return False


def _update_weldment_cut_list(part: Any, log: logging.Logger) -> None:
    """Enable automatic weldment cut-list grouping and force cut-list update."""
    try:
        feat = part.FirstFeature() if hasattr(part, "FirstFeature") else None
        while feat is not None:
            ftype = ""
            try:
                ftype = str(feat.GetTypeName2() or "")
            except Exception:
                ftype = ""
            if ftype == "SolidBodyFolder" and hasattr(feat, "GetSpecificFeature2"):
                ibf = feat.GetSpecificFeature2()
                if ibf is not None:
                    try:
                        if hasattr(ibf, "SetAutomaticCutList"):
                            ibf.SetAutomaticCutList(True)
                    except Exception:
                        pass
                    try:
                        if hasattr(ibf, "UpdateCutList"):
                            ibf.UpdateCutList()
                    except Exception:
                        pass
            feat = feat.GetNextFeature() if hasattr(feat, "GetNextFeature") else None
    except Exception as exc:
        log.debug("Cut-list update skipped: %s", exc)


def _resolve_color_spec(
    bname: str, color_by_name: dict[str, tuple[tuple[int, int, int], bool]]
) -> tuple[tuple[int, int, int], bool] | None:
    """Resolve exact body name first, then boundary-safe longest-key match (no imported1/imported10 clash)."""
    if not bname:
        return None
    if bname in color_by_name:
        return color_by_name[bname]
    for key, val in sorted(color_by_name.items(), key=lambda kv: len(kv[0]), reverse=True):
        if not key:
            continue
        idx = bname.find(key)
        if idx < 0:
            continue
        before_ok = idx == 0 or not bname[idx - 1].isalnum()
        end_idx = idx + len(key)
        after_ok = end_idx == len(bname) or not bname[end_idx].isdigit()
        if before_ok and after_ok:
            return val
    return None


def _close_logger(logger: logging.Logger) -> None:
    for h in list(logger.handlers):
        try:
            h.flush()
            h.close()
        except Exception:
            pass
        logger.removeHandler(h)


def export_solidworks(
    design: CrateDesign,
    output_path: str | Path | None = None,
    drawing_template: str | Path | None = None,
    visible: bool = True,
    sw_app: Any = None,
    log_path: str | Path | None = None,
) -> SolidWorksResult:
    """Build the multi-body SolidWorks .SLDPRT (SW 2020-2026+) + optional .SLDDRW."""
    out = Path(output_path) if output_path else Path("Exports") / f"{design.job.job_no or 'crate_design'}.SLDPRT"
    if out.suffix.lower() != ".sldprt":
        out = out.with_suffix(".SLDPRT")
    out = out.resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    lpath = Path(log_path) if log_path else out.parent / "crate_designer_log.txt"
    log = _setup_logger(lpath)
    coinit = False
    if sw_app is None and sys.platform == "win32":
        try:
            import pythoncom  # type: ignore

            pythoncom.CoInitialize()
            coinit = True
        except Exception:
            pass
    try:
        with _SW_COM_LOCK:
            return _export_solidworks_impl(
                design=design,
                out=out,
                drawing_template=drawing_template,
                visible=visible,
                sw_app=sw_app,
                lpath=lpath,
                log=log,
            )
    finally:
        if coinit:
            try:
                import pythoncom  # type: ignore

                pythoncom.CoUninitialize()
            except Exception:
                pass
        _close_logger(log)


def _export_solidworks_impl(
    design: CrateDesign,
    out: Path,
    drawing_template: str | Path | None,
    visible: bool,
    sw_app: Any,
    lpath: Path,
    log: logging.Logger,
) -> SolidWorksResult:

    if design.failed:
        return SolidWorksResult(
            ok=False, status="FAILED", errors=[design.t10_message or "Design failed"], log_path=str(lpath)
        )

    if sw_app is None:
        if not is_solidworks_available():
            msg = "SolidWorks COM is unavailable on this machine (export STEP/DXF/STL/OBJ instead)."
            log.error(msg)
            return SolidWorksResult(ok=False, status="FAILED", errors=[msg], log_path=str(lpath))
        try:
            sw_app = _connect_sw()
        except Exception as exc:
            msg = f"Failed to attach/launch SolidWorks: {exc}"
            log.error(msg)
            return SolidWorksResult(ok=False, status="FAILED", errors=[msg], log_path=str(lpath))

    try:
        sw_app.Visible = bool(visible)
    except Exception:
        pass

    sw_ver = ""
    try:
        sw_ver = str(sw_app.RevisionNumber())
    except Exception:
        sw_ver = "unknown"
    log.info("Connected to SolidWorks revision %s; building %s", sw_ver, out)

    tpl = ""
    try:
        tpl = str(sw_app.GetUserPreferenceStringValue(8) or "")
    except Exception:
        tpl = ""

    part = None
    if tpl and Path(tpl).is_file():
        part = sw_app.NewDocument(tpl, 0, 0.0, 0.0)
    if part is None:
        part = sw_app.NewPart()
    if part is None:
        msg = "SolidWorks failed to create a new part document."
        log.error(msg)
        return SolidWorksResult(ok=False, status="FAILED", sw_version=sw_ver, errors=[msg], log_path=str(lpath))

    modeler = sw_app.GetModeler()
    math_util = sw_app.GetMathUtility()
    notches_by_target: dict[str, list[PlacementRow]] = {}
    for r in design.placement_rows:
        if r.group.strip().lower() == "notch" and r.splice_id.strip():
            notches_by_target.setdefault(r.splice_id.strip(), []).append(r)

    folder_rank = {name: idx for idx, name in enumerate(FOLDER_ORDER)}
    body_rows = sorted(
        (r for r in design.placement_rows if r.group.strip().lower() != "notch"),
        key=lambda r: folder_rank.get(group_folder_name(r.group), len(FOLDER_ORDER)),
    )
    built = 0
    failed = 0
    extrude_used = 0
    notch_ok = 0
    notch_fail = 0
    warnings: list[str] = []
    errors: list[str] = []
    color_by_name: dict[str, tuple[tuple[int, int, int], bool]] = {}
    built_feats: list[tuple[Any, tuple[int, int, int], bool]] = []
    feats_by_folder: dict[str, list[Any]] = {}

    for r in body_rows:
        body, api = _create_member_body(modeler, math_util, r)
        used_extrude = False
        feat = None
        n_list = notches_by_target.get(r.member_id, [])
        n_ok_m = 0
        n_fail_m = 0
        if body is not None:
            if n_list:
                body, n_ok_m, n_fail_m = _apply_notches_to_body(body, n_list, modeler, math_util, log)
            elif r.group.strip().lower() == "diag":
                body, trim_ok = _trim_diag_to_bay(body, r, modeler, math_util, log)
                if not trim_ok:
                    log.warning("Diagonal bay trim failed for %s; falling back to mitered extrude.", r.member_id)
                    body = None
            if body is not None:
                for fn_name in ("CreateFeatureFromBody3", "CreateFeatureFromBody2"):
                    fn = getattr(part, fn_name, None)
                    if fn is None:
                        continue
                    for opt in (0, 1):
                        try:
                            feat = fn(body, False, opt)
                        except Exception as exc:
                            log.error("%s(%d) failed for %s: %s", fn_name, opt, r.member_id, exc)
                            feat = None
                        if feat is not None:
                            break
                    if feat is not None:
                        break

        if feat is not None:
            notch_ok += n_ok_m
            notch_fail += n_fail_m
        else:
            feat, fb_api = _extrude_aligned_fallback(part, r)
            if feat is not None:
                used_extrude = True
                extrude_used += 1
                if n_list:
                    notch_fail += len(n_list)
                    warnings.append(f"{r.member_id} used extrude fallback ({fb_api}); notches skipped.")
            elif n_list:
                notch_fail += len(n_list)

        if feat is None:
            failed += 1
            errors.append(f"Failed to build {r.member_id} ({r.description}) [{api}]")
            log.error("Failed to build %s (%s)", r.member_id, api)
            continue

        built += 1
        try:
            feat.Name = r.member_id
        except Exception:
            pass
        rgb = parse_rgb(r.color, r.group)
        is_panel = r.group.strip().lower().startswith("panel")
        color_by_name[r.member_id.lower()] = (rgb, is_panel)
        feat_name = str(getattr(feat, "Name", "") or "")
        if feat_name:
            color_by_name[feat_name.lower()] = (rgb, is_panel)
        built_feats.append((feat, rgb, is_panel))
        feats_by_folder.setdefault(group_folder_name(r.group), []).append(feat)

    for folder_name in FOLDER_ORDER:
        grp_feats = feats_by_folder.get(folder_name)
        if grp_feats:
            _make_feature_folder(part, grp_feats, folder_name, log)

    # Add weldment folder/cut-list feature cleanly and update cut-list when supported
    try:
        if hasattr(part, "FeatureManager") and hasattr(part.FeatureManager, "InsertWeldmentFeature"):
            part.FeatureManager.InsertWeldmentFeature()
    except Exception:
        pass
    _update_weldment_cut_list(part, log)
    try:
        if hasattr(part, "ForceRebuild3"):
            part.ForceRebuild3(True)
    except Exception:
        pass
    _stamp_custom_properties(part, design)

    # Close any already-open handle to target path before initial SaveAs
    _close_open_doc_if_loaded(sw_app, out, log)

    # Save first (SW 2024+ resets unsaved body appearances across initial SaveAs)
    save_ok = False
    save_err = _byref_long(0)
    save_warn = _byref_long(0)
    try:
        if hasattr(part, "Extension") and hasattr(part.Extension, "SaveAs3"):
            save_ok = bool(part.Extension.SaveAs3(str(out), 0, 1, None, None, save_err, save_warn))
        if not save_ok and hasattr(part, "SaveAs4"):
            save_ok = bool(part.SaveAs4(str(out), 0, 1, save_err, save_warn))
    except Exception as exc:
        errors.append(f"SaveAs error: {exc}")
        log.error("SaveAs raised: %s", exc)

    if not save_ok:
        err_code = getattr(save_err, "value", save_err)
        warn_code = getattr(save_warn, "value", save_warn)
        msg = f"Failed to save SolidWorks part to {out} (error={err_code}, warning={warn_code})"
        errors.append(msg)
        log.error(msg)
        return SolidWorksResult(
            ok=False,
            status="FAILED",
            sw_version=sw_ver,
            part_path="",
            built_count=built,
            failed_count=failed,
            extrude_fallback_count=extrude_used,
            notch_ok_count=notch_ok,
            notch_fail_count=notch_fail,
            warnings=warnings,
            errors=errors,
            log_path=str(lpath),
        )

    # Apply colors + 45% panel transparency per feature first (Imported* bodies do not inherit feat.Name),
    # then sweep GetBodies2 only for any uncolored bodies resolved by name.
    colored_body_names: set[str] = set()
    colored_body_ids: set[int] = set()
    for feat, (r_c, g_c, b_c), is_panel in built_feats:
        if not hasattr(feat, "GetBodies"):
            continue
        try:
            transp = 0.45 if is_panel else 0.0
            mat = _pack_doubles([r_c / 255.0, g_c / 255.0, b_c / 255.0, 0.3, 0.8, 0.2, 0.2, transp, 0.0])
            for bd in feat.GetBodies() or ():
                if bd is None:
                    continue
                bd.MaterialPropertyValues2 = mat
                colored_body_ids.add(id(bd))
                bname = str(getattr(bd, "Name", "") or "").lower()
                if bname:
                    colored_body_names.add(bname)
        except Exception as exc:
            log.debug("feat.GetBodies coloring warning: %s", exc)

    if hasattr(part, "GetBodies2"):
        try:
            live_bodies = part.GetBodies2(0, False)
            if live_bodies:
                for bd in live_bodies:
                    if bd is None or id(bd) in colored_body_ids:
                        continue
                    bname = str(getattr(bd, "Name", "") or "").lower()
                    if bname and bname in colored_body_names:
                        continue
                    spec = _resolve_color_spec(bname, color_by_name)
                    if spec is None:
                        continue
                    (r_c, g_c, b_c), is_panel = spec
                    transp = 0.45 if is_panel else 0.0
                    mat = _pack_doubles([r_c / 255.0, g_c / 255.0, b_c / 255.0, 0.3, 0.8, 0.2, 0.2, transp, 0.0])
                    bd.MaterialPropertyValues2 = mat
        except Exception as exc:
            log.debug("GetBodies2 coloring fallback: %s", exc)

    for call in (
        lambda: part.GraphicsRedraw2() if hasattr(part, "GraphicsRedraw2") else None,
        lambda: part.ShowNamedView2("*Isometric", 7) if hasattr(part, "ShowNamedView2") else None,
        lambda: part.ViewZoomtofit2() if hasattr(part, "ViewZoomtofit2") else None,
    ):
        try:
            call()
        except Exception:
            pass
    save2_err = _byref_long(0)
    save2_warn = _byref_long(0)
    try:
        save2_ok = bool(part.Save3(1, save2_err, save2_warn))
        if not save2_ok:
            msg = f"Post-coloring Save3 returned False (error={getattr(save2_err, 'value', save2_err)}, warning={getattr(save2_warn, 'value', save2_warn)}); body colors/transparency may not be saved."
            log.warning(msg)
            warnings.append(msg)
    except Exception as exc:
        msg = f"Post-coloring Save3 failed ({exc}); body colors/transparency may not be saved."
        log.warning(msg)
        warnings.append(msg)

    drw_path, drw_warns = _create_optional_drawing(sw_app, out, drawing_template, log)
    warnings.extend(drw_warns)

    if built == 0:
        status = "FAILED"
    elif failed > 0 or notch_fail > 0 or warnings:
        status = "PARTIAL"
    else:
        status = "OK"

    log.info("Finished %s: status=%s built=%d failed=%d extrude=%d", out, status, built, failed, extrude_used)
    return SolidWorksResult(
        ok=(status != "FAILED"),
        status=status,
        sw_version=sw_ver,
        part_path=str(out),
        drawing_path=drw_path,
        built_count=built,
        failed_count=failed,
        extrude_fallback_count=extrude_used,
        notch_ok_count=notch_ok,
        notch_fail_count=notch_fail,
        warnings=warnings,
        errors=errors,
        log_path=str(lpath),
    )
