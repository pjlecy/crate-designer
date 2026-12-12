"""Autodesk Inventor Windows COM Auto-Builder (.IPT parametric multi-body / .IAM / .IDW)."""
from __future__ import annotations

import logging
import sys
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from ..models import CrateDesign
from .spec import CadBodySpec, ExtrusionProfile, build_cad_spec, extract_extrusion_profile
from .step_export import export_step

_INV_COM_LOCK = threading.Lock()

INCH_TO_CM = 2.54
K_PART_DOC = 12290
K_ASSEMBLY_DOC = 12291
K_DRAWING_DOC = 12292
K_INCH_LENGTH_UNITS = 11272
K_POSITIVE_EXTENT = 20993
K_NEGATIVE_EXTENT = 20994
K_NEW_BODY_OP = 20483
K_ASSET_TYPE_APPEARANCE = 104193


@dataclass
class InventorResult:
    ok: bool
    part_path: str = ""
    drawing_path: str = ""
    mode: str = "part"
    bodies_created: int = 0
    folders_created: int = 0
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    cad_version: str = ""


def is_inventor_available() -> bool:
    """Probe Windows registry for Inventor.Application without launching Inventor."""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Inventor.Application\CLSID"):
            return True
    except Exception:
        return False


def _connect_inventor(visible: bool = True) -> Any:
    import win32com.client  # type: ignore

    try:
        app = win32com.client.GetActiveObject("Inventor.Application")
    except Exception:
        app = win32com.client.Dispatch("Inventor.Application")
    try:
        app.Visible = bool(visible)
    except Exception:
        pass
    return app


def _close_open_doc_if_loaded(inv_app: Any, target_path: Path) -> None:
    """Close any already-open Inventor document matching target_path before SaveAs."""
    try:
        target_norm = str(target_path.resolve()).lower()
        docs = getattr(inv_app, "Documents", None)
        if docs is None:
            return
        to_close: list[Any] = []
        count = getattr(docs, "Count", 0)
        for i in range(1, count + 1):
            try:
                d = docs.Item(i)
                full = str(getattr(d, "FullFileName", "") or "").lower()
                if full and full == target_norm:
                    to_close.append(d)
            except Exception:
                continue
        for d in to_close:
            try:
                d.Close(True)
            except Exception:
                pass
    except Exception:
        pass


def _to_3d_cm(axis: str, start_in: float, u_in: float, v_in: float) -> tuple[float, float, float]:
    s = start_in * INCH_TO_CM
    u = u_in * INCH_TO_CM
    v = v_in * INCH_TO_CM
    if axis == "Z":
        return (u, v, s)
    if axis == "Y":
        return (u, s, v)
    return (s, u, v)


def _plane_normal_sign(plane: Any, axis: str) -> float:
    ax_idx = {"X": 0, "Y": 1, "Z": 2}[axis]
    try:
        nrm = plane.Plane.Normal
        coords = (float(nrm.X), float(nrm.Y), float(nrm.Z))
        return -1.0 if coords[ax_idx] < 0.0 else 1.0
    except Exception:
        return 1.0


def _extrude_body_inventor(
    doc: Any,
    comp_def: Any,
    tg: Any,
    body: CadBodySpec,
    prof: ExtrusionProfile,
) -> Any:
    """Create one extruded solid body on the appropriate base WorkPlane."""
    # Base WorkPlanes: Item(1)=YZ (X), Item(2)=XZ (Y), Item(3)=XY (Z)
    wp_index = {"X": 1, "Y": 2, "Z": 3}[prof.axis]
    base_plane = comp_def.WorkPlanes.Item(wp_index)
    sign = _plane_normal_sign(base_plane, prof.axis)
    offset_cm = prof.start_in * INCH_TO_CM * sign

    if abs(offset_cm) < 1e-6:
        wp = base_plane
    else:
        wp = comp_def.WorkPlanes.AddByPlaneAndOffset(base_plane, offset_cm, True)
        try:
            wp.Visible = False
        except Exception:
            pass

    sketch = comp_def.Sketches.Add(wp)
    pts2d: list[Any] = []
    use_model_to_sketch = hasattr(sketch, "ModelToSketchSpace")
    for u_in, v_in in prof.loop_2d_in:
        if use_model_to_sketch:
            try:
                x_cm, y_cm, z_cm = _to_3d_cm(prof.axis, prof.start_in, u_in, v_in)
                pts2d.append(sketch.ModelToSketchSpace(tg.CreatePoint(x_cm, y_cm, z_cm)))
                continue
            except Exception:
                pass
        pts2d.append(tg.CreatePoint2d(u_in * INCH_TO_CM, v_in * INCH_TO_CM))

    n = len(pts2d)
    for i in range(n):
        sketch.SketchLines.AddByTwoPoints(pts2d[i], pts2d[(i + 1) % n])

    profile = sketch.Profiles.AddForSolid()
    extent_dir = K_POSITIVE_EXTENT if sign > 0 else K_NEGATIVE_EXTENT
    feat = comp_def.Features.ExtrudeFeatures.AddByDistanceExtent(
        profile,
        prof.depth_in * INCH_TO_CM,
        extent_dir,
        K_NEW_BODY_OP,
    )
    return feat


def _apply_inventor_appearance(
    inv_app: Any,
    doc: Any,
    feat: Any,
    body: CadBodySpec,
    warnings: list[str],
) -> None:
    """Name body and apply diffuse RGB + 45% panel transparency defensively."""
    try:
        sb = None
        if feat is not None and hasattr(feat, "SurfaceBodies") and feat.SurfaceBodies.Count >= 1:
            sb = feat.SurfaceBodies.Item(feat.SurfaceBodies.Count)
        if sb is None:
            return
        try:
            sb.Name = body.member_id
        except Exception:
            pass
        if not hasattr(doc, "Assets"):
            return
        r, g, b = body.color_rgb
        asset_name = f"Crate_{body.folder}_{r}_{g}_{b}_{'T' if body.is_panel else 'S'}"
        asset = None
        try:
            asset = doc.Assets.Item(asset_name)
        except Exception:
            asset = None
        if asset is None and hasattr(inv_app, "AssetLibraries"):
            try:
                asset = doc.Assets.Add(K_ASSET_TYPE_APPEARANCE, "Generic", asset_name)
                color_prop = asset.Item("generic_diffuse")
                color_prop.Value = inv_app.TransientObjects.CreateColor(r, g, b, 1.0 - body.transparency)
                if body.transparency > 0.0:
                    try:
                        asset.Item("generic_transparency").Value = float(body.transparency)
                    except Exception:
                        pass
            except Exception:
                asset = None
        if asset is not None:
            sb.Appearance = asset
    except Exception as exc:
        warnings.append(f"Appearance skipped for {body.member_id}: {exc}")


def _stamp_inventor_properties(doc: Any, props: dict[str, str], warnings: list[str]) -> None:
    if not props:
        return
    try:
        prop_sets = getattr(doc, "PropertySets", None)
        if prop_sets is None:
            return
        user_set = prop_sets.Item("Inventor User Defined Properties")
        for key, val in props.items():
            try:
                try:
                    existing = user_set.Item(key)
                    existing.Value = str(val)
                except Exception:
                    user_set.Add(str(val), str(key))
            except Exception as exc:
                warnings.append(f"iProperty '{key}' failed: {exc}")
    except Exception as exc:
        warnings.append(f"iProperties unavailable: {exc}")


def _build_inventor_drawing(
    inv_app: Any,
    model_doc: Any,
    drawing_path: Path,
    template_path: Path,
    warnings: list[str],
    od_max_in: float = 0.0,
) -> str:
    try:
        draw_doc = inv_app.Documents.Add(K_DRAWING_DOC, str(template_path), True)
        sheet = draw_doc.ActiveSheet
        tg = inv_app.TransientGeometry
        sw_cm = float(getattr(sheet, "Width", 43.18))
        sh_cm = float(getattr(sheet, "Height", 27.94))
        if od_max_in > 0.0:
            od_cm = od_max_in * INCH_TO_CM
            scale = min(0.25, max(0.01, round(min(sw_cm * 0.30, sh_cm * 0.32) / od_cm, 4)))
        else:
            scale = 0.08
        front = sheet.DrawingViews.AddBaseView(
            model_doc,
            tg.CreatePoint2d(sw_cm * 0.28, sh_cm * 0.34),
            scale,
            10756,  # kFrontViewOrientation
            32258,  # kHiddenLineDrawingViewStyle
        )
        sheet.DrawingViews.AddProjectedView(front, tg.CreatePoint2d(sw_cm * 0.28, sh_cm * 0.72), 32258)
        sheet.DrawingViews.AddProjectedView(front, tg.CreatePoint2d(sw_cm * 0.62, sh_cm * 0.34), 32258)
        sheet.DrawingViews.AddBaseView(
            model_doc,
            tg.CreatePoint2d(sw_cm * 0.76, sh_cm * 0.72),
            scale * 0.85,
            10759,  # kIsoTopRightViewOrientation
            32259,  # kShadedDrawingViewStyle
        )
        _close_open_doc_if_loaded(inv_app, drawing_path)
        draw_doc.SaveAs(str(drawing_path), False)
        return str(drawing_path)
    except Exception as exc:
        warnings.append(f"Inventor drawing generation failed: {exc}")
        return ""


def export_inventor(
    design: CrateDesign,
    output_path: str | Path | None = None,
    mode: str = "part",
    drawing_template: str | Path | None = None,
    visible: bool = True,
    inv_app: Any = None,
) -> InventorResult:
    """Build a native Autodesk Inventor .IPT multi-body part (or .IAM assembly via STEP)."""
    m = (mode or "part").strip().lower()
    if m not in ("part", "assembly"):
        return InventorResult(ok=False, mode=m, errors=[f"Unsupported Inventor mode '{mode}'; use 'part' or 'assembly'"])

    stem = (design.job.job_no or design.job.product or "crate_design").strip() or "crate_design"
    default_ext = ".iam" if m == "assembly" else ".ipt"
    if output_path:
        out_path = Path(output_path)
        if out_path.suffix.lower() != default_ext:
            out_path = out_path.with_suffix(default_ext)
    else:
        out_path = Path("Exports") / f"{stem}{default_ext}"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    warnings: list[str] = []
    errors: list[str] = []
    spec = build_cad_spec(design, sw_y_up=False)

    if inv_app is None and not is_inventor_available():
        return InventorResult(
            ok=False,
            mode=m,
            part_path=str(out_path),
            errors=["Autodesk Inventor COM (Inventor.Application) is not registered on this PC."],
        )

    coinit_done = False
    with _INV_COM_LOCK:
        try:
            if inv_app is None:
                import pythoncom  # type: ignore

                pythoncom.CoInitialize()
                coinit_done = True
                inv_app = _connect_inventor(visible=visible)
            else:
                try:
                    inv_app.Visible = bool(visible)
                except Exception:
                    pass

            cad_version = ""
            try:
                sv = getattr(inv_app, "SoftwareVersion", None)
                cad_version = str(getattr(sv, "DisplayName", "") or getattr(sv, "Major", "") or "")
            except Exception:
                cad_version = ""

            _close_open_doc_if_loaded(inv_app, out_path)

            bodies_created = 0
            doc: Any = None
            if m == "assembly":
                step_tmp = out_path.with_suffix(".step")
                export_step(design, step_tmp, units="mm", y_up=False, assembly=True)
                doc = inv_app.Documents.Open(str(step_tmp.resolve()), True)
                bodies_created = len(spec.bodies)
                _stamp_inventor_properties(doc, spec.custom_properties, warnings)
                doc.SaveAs(str(out_path.resolve()), False)
            else:
                tpl_file = ""
                try:
                    fm = getattr(inv_app, "FileManager", None)
                    if fm is not None and hasattr(fm, "GetTemplateFile"):
                        tpl_file = str(fm.GetTemplateFile(K_PART_DOC) or "")
                except Exception:
                    tpl_file = ""
                doc = inv_app.Documents.Add(K_PART_DOC, tpl_file, True)
                try:
                    doc.UnitsOfMeasure.LengthUnits = K_INCH_LENGTH_UNITS
                except Exception:
                    pass

                comp_def = doc.ComponentDefinition
                tg = inv_app.TransientGeometry
                for body in spec.bodies:
                    prof = extract_extrusion_profile(body)
                    if prof is None:
                        warnings.append(f"Skipped non-planar body {body.member_id}")
                        continue
                    try:
                        feat = _extrude_body_inventor(doc, comp_def, tg, body, prof)
                        _apply_inventor_appearance(inv_app, doc, feat, body, warnings)
                        bodies_created += 1
                    except Exception as exc:
                        warnings.append(f"Feature failed for {body.member_id}: {exc}")

                if bodies_created == 0:
                    errors.append("Inventor built 0 solid bodies.")
                    return InventorResult(
                        ok=False,
                        mode=m,
                        part_path=str(out_path),
                        bodies_created=0,
                        warnings=warnings,
                        errors=errors,
                        cad_version=cad_version,
                    )

                _stamp_inventor_properties(doc, spec.custom_properties, warnings)
                try:
                    doc.Update2(True)
                except Exception:
                    pass
                doc.SaveAs(str(out_path.resolve()), False)

            drawing_path = ""
            if drawing_template:
                tpl = Path(drawing_template)
                if tpl.is_file():
                    g = getattr(design, "geom", None)
                    od_max_in = max(
                        float(getattr(g, "od_l", 0.0) or 0.0),
                        float(getattr(g, "od_w", 0.0) or 0.0),
                        float(getattr(g, "od_h", 0.0) or 0.0),
                    )
                    drawing_path = _build_inventor_drawing(
                        inv_app, doc, out_path.with_suffix(".idw"), tpl, warnings, od_max_in=od_max_in
                    )
                else:
                    warnings.append(f"Inventor drawing template not found: {tpl}")

            return InventorResult(
                ok=True,
                part_path=str(out_path),
                drawing_path=drawing_path,
                mode=m,
                bodies_created=bodies_created,
                folders_created=len(spec.folders),
                warnings=warnings,
                errors=errors,
                cad_version=cad_version,
            )
        except Exception as exc:
            logging.exception("Inventor export failed")
            errors.append(str(exc))
            return InventorResult(
                ok=False,
                mode=m,
                part_path=str(out_path),
                warnings=warnings,
                errors=errors,
            )
        finally:
            if coinit_done:
                try:
                    import pythoncom  # type: ignore

                    pythoncom.CoUninitialize()
                except Exception:
                    pass
