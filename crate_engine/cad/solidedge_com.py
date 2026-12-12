"""Siemens Solid Edge Windows COM Auto-Builder (.PAR multi-body / .DFT drawing)."""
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

_SE_COM_LOCK = threading.Lock()

INCH_TO_M = 0.0254


@dataclass
class SolidEdgeResult:
    ok: bool
    part_path: str = ""
    drawing_path: str = ""
    bodies_created: int = 0
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    cad_version: str = ""


def is_solidedge_available() -> bool:
    """Probe Windows registry for SolidEdge.Application without launching Solid Edge."""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"SolidEdge.Application\CLSID"):
            return True
    except Exception:
        return False


def _connect_solidedge(visible: bool = True) -> Any:
    import win32com.client  # type: ignore

    try:
        app = win32com.client.GetActiveObject("SolidEdge.Application")
    except Exception:
        app = win32com.client.Dispatch("SolidEdge.Application")
    try:
        app.Visible = bool(visible)
    except Exception:
        pass
    return app


def _close_open_doc_if_loaded(se_app: Any, target_path: Path) -> None:
    try:
        target_norm = str(target_path.resolve()).lower()
        docs = getattr(se_app, "Documents", None)
        if docs is None:
            return
        count = getattr(docs, "Count", 0)
        to_close: list[Any] = []
        for i in range(1, count + 1):
            try:
                d = docs.Item(i)
                full = str(getattr(d, "FullName", "") or getattr(d, "FullFileName", "") or "").lower()
                if full and full == target_norm:
                    to_close.append(d)
            except Exception:
                continue
        for d in to_close:
            try:
                d.Close(False)
            except Exception:
                pass
    except Exception:
        pass


def _extrude_body_solidedge(
    doc: Any,
    body: CadBodySpec,
    prof: ExtrusionProfile,
) -> Any:
    """Create one Solid Edge finite extruded protrusion from an ExtrusionProfile."""
    # Standard Solid Edge RefPlanes: Item(1)=Top (XY / Z), Item(2)=Right (YZ / X), Item(3)=Front (XZ / Y)
    rp_idx = {"Z": 1, "X": 2, "Y": 3}[prof.axis]
    base_rp = doc.RefPlanes.Item(rp_idx)
    start_m = prof.start_in * INCH_TO_M
    depth_m = prof.depth_in * INCH_TO_M

    if abs(start_m) < 1e-6:
        rp = base_rp
    else:
        # igNormalSide = 1 (+), igReverseNormalSide = 2 (-)
        side = 1 if start_m > 0.0 else 2
        rp = doc.RefPlanes.AddParallelByDistance(base_rp, abs(start_m), side, True)
        try:
            rp.Visible = False
        except Exception:
            pass

    pset = doc.ProfileSets.Add()
    profile = pset.Profiles.Add(rp)
    lines2d = profile.Lines2d
    pts = prof.loop_2d_in
    n = len(pts)
    for i in range(n):
        u1, v1 = pts[i]
        u2, v2 = pts[(i + 1) % n]
        lines2d.AddBy2Points(u1 * INCH_TO_M, v1 * INCH_TO_M, u2 * INCH_TO_M, v2 * INCH_TO_M)
    profile.End(0)  # igProfileClosed

    # Create distinct DesignBody per member when supported so lumber pieces stay separate solids
    design_bodies = getattr(doc, "DesignBodies", None)
    if design_bodies is not None and hasattr(design_bodies, "Add"):
        try:
            db = design_bodies.Add(body.member_id)
            if db is not None and hasattr(db, "Model"):
                feat = db.Model.AddFiniteExtrudedProtrusion(1, [profile], 1, depth_m)
                _apply_solidedge_face_style(doc, db, body)
                return feat
        except Exception:
            pass

    feat = doc.Models.AddFiniteExtrudedProtrusion(1, [profile], 1, depth_m)
    _apply_solidedge_face_style(doc, feat, body)
    return feat


def _apply_solidedge_face_style(doc: Any, target: Any, body: CadBodySpec) -> None:
    try:
        styles = getattr(doc, "FaceStyles", None)
        if styles is None:
            return
        r, g, b = body.color_rgb
        name = f"Crate_{body.folder}_{r}_{g}_{b}_{'T' if body.is_panel else 'S'}"
        style = None
        try:
            style = styles.Item(name)
        except Exception:
            style = None
        if style is None:
            try:
                style = styles.Add(name, "")
                style.SetDiffuse(r / 255.0, g / 255.0, b / 255.0)
                if body.transparency > 0.0:
                    style.Opacity = max(0.1, 1.0 - float(body.transparency))
            except Exception:
                style = None
        if style is not None and hasattr(target, "Style"):
            target.Style = style
    except Exception:
        pass


def _stamp_solidedge_properties(doc: Any, props: dict[str, str], warnings: list[str]) -> None:
    if not props:
        return
    try:
        prop_sets = getattr(doc, "Properties", None)
        if prop_sets is None:
            return
        custom = prop_sets.Item("Custom")
        for key, val in props.items():
            try:
                try:
                    item = custom.Item(key)
                    item.Value = str(val)
                except Exception:
                    custom.Add(str(key), str(val))
            except Exception as exc:
                warnings.append(f"Solid Edge property '{key}' failed: {exc}")
    except Exception as exc:
        warnings.append(f"Solid Edge properties unavailable: {exc}")


def _build_solidedge_drawing(
    se_app: Any,
    model_doc: Any,
    drawing_path: Path,
    template_path: Path | None,
    warnings: list[str],
    od_max_in: float = 0.0,
) -> str:
    try:
        tpl_arg = str(template_path) if (template_path and template_path.is_file()) else ""
        draft_doc = se_app.Documents.Add("SolidEdge.DraftDocument", tpl_arg)
        link = draft_doc.ModelLinks.Add(str(model_doc.FullName))
        sheet = draft_doc.ActiveSheet
        dvs = sheet.DrawingViews
        scale = min(0.25, max(0.01, round(0.11 / (od_max_in * INCH_TO_M), 4))) if od_max_in > 0.0 else 0.08
        iso_scale = round(scale * 0.75, 4)
        dvs.AddPartView(link, 2, scale, 0.14, 0.10, 0)  # Front
        dvs.AddPartView(link, 1, scale, 0.14, 0.21, 0)  # Top
        dvs.AddPartView(link, 4, scale, 0.27, 0.10, 0)  # Right
        dvs.AddPartView(link, 6, iso_scale, 0.29, 0.21, 0)  # Iso
        _close_open_doc_if_loaded(se_app, drawing_path)
        draft_doc.SaveAs(str(drawing_path))
        return str(drawing_path)
    except Exception as exc:
        warnings.append(f"Solid Edge draft generation failed: {exc}")
        return ""


def export_solidedge(
    design: CrateDesign,
    output_path: str | Path | None = None,
    drawing_template: str | Path | None = None,
    visible: bool = True,
    se_app: Any = None,
) -> SolidEdgeResult:
    """Build a native Siemens Solid Edge .PAR part (and optional .DFT drawing)."""
    stem = (design.job.job_no or design.job.product or "crate_design").strip() or "crate_design"
    if output_path:
        out_path = Path(output_path)
        if out_path.suffix.lower() != ".par":
            out_path = out_path.with_suffix(".par")
    else:
        out_path = Path("Exports") / f"{stem}.par"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    warnings: list[str] = []
    errors: list[str] = []
    spec = build_cad_spec(design, sw_y_up=False)

    if se_app is None and not is_solidedge_available():
        return SolidEdgeResult(
            ok=False,
            part_path=str(out_path),
            errors=["Siemens Solid Edge COM (SolidEdge.Application) is not registered on this PC."],
        )

    coinit_done = False
    with _SE_COM_LOCK:
        try:
            if se_app is None:
                import pythoncom  # type: ignore

                pythoncom.CoInitialize()
                coinit_done = True
                se_app = _connect_solidedge(visible=visible)
            else:
                try:
                    se_app.Visible = bool(visible)
                except Exception:
                    pass

            cad_version = str(getattr(se_app, "Version", "") or "")
            _close_open_doc_if_loaded(se_app, out_path)

            doc = se_app.Documents.Add("SolidEdge.PartDocument")
            bodies_created = 0
            for body in spec.bodies:
                prof = extract_extrusion_profile(body)
                if prof is None:
                    warnings.append(f"Skipped non-planar body {body.member_id}")
                    continue
                try:
                    _extrude_body_solidedge(doc, body, prof)
                    bodies_created += 1
                except Exception as exc:
                    warnings.append(f"Protrusion failed for {body.member_id}: {exc}")

            if bodies_created == 0:
                try:
                    step_tmp = out_path.with_suffix(".step")
                    export_step(design, step_tmp, units="mm", y_up=False, assembly=True)
                    doc = se_app.Documents.Open(str(step_tmp.resolve()))
                    bodies_created = len(spec.bodies)
                    warnings.append("Used STEP fallback import in Solid Edge after feature failure.")
                except Exception as exc:
                    errors.append(f"Solid Edge built 0 solid bodies and STEP fallback failed: {exc}")
                    return SolidEdgeResult(
                        ok=False,
                        part_path=str(out_path),
                        bodies_created=0,
                        warnings=warnings,
                        errors=errors,
                        cad_version=cad_version,
                    )

            _stamp_solidedge_properties(doc, spec.custom_properties, warnings)
            doc.SaveAs(str(out_path.resolve()))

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
                    drawing_path = _build_solidedge_drawing(
                        se_app, doc, out_path.with_suffix(".dft"), tpl, warnings, od_max_in=od_max_in
                    )
                else:
                    warnings.append(f"Solid Edge draft template not found: {tpl}")

            return SolidEdgeResult(
                ok=True,
                part_path=str(out_path),
                drawing_path=drawing_path,
                bodies_created=bodies_created,
                warnings=warnings,
                errors=errors,
                cad_version=cad_version,
            )
        except Exception as exc:
            logging.exception("Solid Edge export failed")
            errors.append(str(exc))
            return SolidEdgeResult(
                ok=False,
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
