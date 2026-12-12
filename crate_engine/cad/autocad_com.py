"""AutoCAD & BricsCAD Windows COM Auto-Builder (.DWG 3D Solids & Named Layers)."""
from __future__ import annotations

import logging
import sys
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Sequence

from ..models import CrateDesign
from .spec import (
    FOLDER_ORDER,
    CadBodySpec,
    ExtrusionProfile,
    build_cad_spec,
    cad_body_triangles,
    extract_extrusion_profile,
    is_axis_aligned_box,
)

_ACAD_COM_LOCK = threading.Lock()


@dataclass
class AutoCADResult:
    ok: bool
    dwg_path: str = ""
    bodies_created: int = 0
    layers_created: int = 0
    app_name: str = ""
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    cad_version: str = ""


def _detect_autocad_progid() -> tuple[str, str] | None:
    """Return (ProgID, display_name) for AutoCAD or BricsCAD if registered."""
    if sys.platform != "win32":
        return None
    try:
        import win32com.client  # noqa: F401
        import winreg
    except Exception:
        return None

    for progid, name in (
        ("AutoCAD.Application", "AutoCAD"),
        ("BricscadApp.AcadApplication", "BricsCAD"),
    ):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"{progid}\CLSID"):
                return (progid, name)
        except Exception:
            continue
    return None


def is_autocad_available() -> bool:
    """Probe Windows registry for AutoCAD or BricsCAD COM without launching it."""
    return _detect_autocad_progid() is not None


def _pt3(vals: Sequence[float]) -> Any:
    floats = [float(vals[0]), float(vals[1]), float(vals[2])]
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore

        return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, floats)
    except Exception:
        return tuple(floats)


def _obj_array(objs: Sequence[Any]) -> Any:
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore

        return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, list(objs))
    except Exception:
        return list(objs)


def _connect_autocad(progid: str, visible: bool = True) -> Any:
    import win32com.client  # type: ignore

    try:
        app = win32com.client.GetActiveObject(progid)
    except Exception:
        app = win32com.client.Dispatch(progid)
    try:
        app.Visible = bool(visible)
    except Exception:
        pass
    return app


def _close_open_doc_if_loaded(acad_app: Any, target_path: Path) -> None:
    try:
        target_norm = str(target_path.resolve()).lower()
        docs = getattr(acad_app, "Documents", None)
        if docs is None:
            return
        count = getattr(docs, "Count", 0)
        to_close: list[Any] = []
        for i in range(0, count):
            try:
                d = docs.Item(i)
                full = str(getattr(d, "FullName", "") or "").lower()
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


def _create_layers(doc: Any, folders: dict[str, list[CadBodySpec]], warnings: list[str]) -> int:
    ordered = [fn for fn in FOLDER_ORDER if fn in folders]
    for fn in folders:
        if fn not in ordered:
            ordered.append(fn)

    created = 0
    for fn in ordered:
        try:
            layer = doc.Layers.Add(fn)
            sample = folders[fn][0]
            r, g, b = sample.color_rgb
            try:
                tc = layer.TrueColor
                tc.SetRGB(r, g, b)
                layer.TrueColor = tc
            except Exception:
                pass
            created += 1
        except Exception as exc:
            warnings.append(f"Layer '{fn}' creation warning: {exc}")
    return created


def _to_3d(axis: str, start_v: float, u_v: float, v_v: float) -> tuple[float, float, float]:
    if axis == "Z":
        return (u_v, v_v, start_v)
    if axis == "Y":
        return (u_v, start_v, v_v)
    return (start_v, u_v, v_v)


def _is_region_normal_negative(region: Any, prof: ExtrusionProfile) -> bool:
    ax_idx = {"X": 0, "Y": 1, "Z": 2}[prof.axis]
    try:
        nrm = region.Normal
        return float(nrm[ax_idx]) < 0.0
    except Exception:
        return False


def _emit_3dface_fallback(ms: Any, body: CadBodySpec, scale: float) -> int:
    tris = cad_body_triangles(body)
    for pa, pb, pc in tris:
        p1 = _pt3((pa[0] * scale, pa[1] * scale, pa[2] * scale))
        p2 = _pt3((pb[0] * scale, pb[1] * scale, pb[2] * scale))
        p3 = _pt3((pc[0] * scale, pc[1] * scale, pc[2] * scale))
        face = ms.Add3DFace(p1, p2, p3, p3)
        try:
            face.Layer = body.folder
        except Exception:
            pass
    return len(tris)


def _build_body_autocad(
    ms: Any,
    body: CadBodySpec,
    scale: float,
    warnings: list[str],
) -> bool:
    box = is_axis_aligned_box(body)
    if box is not None:
        xmin, ymin, zmin, xmax, ymax, zmax = box
        cx = ((xmin + xmax) / 2.0) * scale
        cy = ((ymin + ymax) / 2.0) * scale
        cz = ((zmin + zmax) / 2.0) * scale
        dx = (xmax - xmin) * scale
        dy = (ymax - ymin) * scale
        dz = (zmax - zmin) * scale
        solid = ms.AddBox(_pt3((cx, cy, cz)), dx, dy, dz)
        solid.Layer = body.folder
        return True

    prof = extract_extrusion_profile(body)
    if prof is not None:
        lines: list[Any] = []
        regions: Any = None
        try:
            loop = list(reversed(prof.loop_2d_in)) if prof.axis == "Y" else list(prof.loop_2d_in)
            n = len(loop)
            start_s = prof.start_in * scale
            for i in range(n):
                u1, v1 = loop[i]
                u2, v2 = loop[(i + 1) % n]
                p1 = _to_3d(prof.axis, start_s, u1 * scale, v1 * scale)
                p2 = _to_3d(prof.axis, start_s, u2 * scale, v2 * scale)
                lines.append(ms.AddLine(_pt3(p1), _pt3(p2)))
            regions = ms.AddRegion(_obj_array(lines))
            reg = regions[0]
            h = abs(prof.depth_in * scale)
            solid = ms.AddExtrudedSolid(reg, h, 0.0)
            if _is_region_normal_negative(reg, prof) and hasattr(solid, "Move"):
                shift = _to_3d(prof.axis, h, 0.0, 0.0)
                solid.Move(_pt3((0.0, 0.0, 0.0)), _pt3(shift))
            solid.Layer = body.folder
            return True
        except Exception as exc:
            warnings.append(f"Region extrude fallback to 3DFace for {body.member_id}: {exc}")
        finally:
            for ln in lines:
                try:
                    ln.Delete()
                except Exception:
                    pass
            if regions:
                for reg in regions:
                    try:
                        reg.Delete()
                    except Exception:
                        pass

    count = _emit_3dface_fallback(ms, body, scale)
    return count > 0


def _stamp_summary_info(doc: Any, props: dict[str, str], warnings: list[str]) -> None:
    if not props:
        return
    try:
        si = getattr(doc, "SummaryInfo", None)
        if si is None:
            return
        for key, val in props.items():
            try:
                si.AddCustomInfo(str(key), str(val))
            except Exception:
                try:
                    si.SetCustomByKey(str(key), str(val))
                except Exception as exc:
                    warnings.append(f"SummaryInfo '{key}' failed: {exc}")
    except Exception as exc:
        warnings.append(f"SummaryInfo unavailable: {exc}")


def export_autocad(
    design: CrateDesign,
    output_path: str | Path | None = None,
    units: str = "in",
    visible: bool = True,
    acad_app: Any = None,
) -> AutoCADResult:
    """Build a native AutoCAD / BricsCAD .DWG with 3D solids organized by crate layers."""
    u = (units or "in").strip().lower()
    if u not in ("in", "mm"):
        return AutoCADResult(ok=False, errors=[f"Unsupported AutoCAD units '{units}'; use 'in' or 'mm'"])
    scale = 25.4 if u == "mm" else 1.0
    insunits = 4 if u == "mm" else 1

    stem = (design.job.job_no or design.job.product or "crate_design").strip() or "crate_design"
    if output_path:
        out_path = Path(output_path)
        if out_path.suffix.lower() != ".dwg":
            out_path = out_path.with_suffix(".dwg")
    else:
        out_path = Path("Exports") / f"{stem}.dwg"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    detected = _detect_autocad_progid()
    if acad_app is None and detected is None:
        return AutoCADResult(
            ok=False,
            dwg_path=str(out_path),
            errors=["Neither AutoCAD (AutoCAD.Application) nor BricsCAD (BricscadApp.AcadApplication) is registered on this PC."],
        )

    progid, app_name = detected if detected is not None else ("AutoCAD.Application", "AutoCAD")
    warnings: list[str] = []
    errors: list[str] = []
    spec = build_cad_spec(design, sw_y_up=False)

    coinit_done = False
    with _ACAD_COM_LOCK:
        try:
            if acad_app is None:
                import pythoncom  # type: ignore

                pythoncom.CoInitialize()
                coinit_done = True
                acad_app = _connect_autocad(progid, visible=visible)
            else:
                try:
                    acad_app.Visible = bool(visible)
                except Exception:
                    pass
                app_name = str(getattr(acad_app, "Name", "") or app_name)

            cad_version = str(getattr(acad_app, "Version", "") or "")
            _close_open_doc_if_loaded(acad_app, out_path)

            doc = acad_app.Documents.Add()
            try:
                doc.SetVariable("INSUNITS", insunits)
                doc.SetVariable("MEASUREMENT", 1 if u == "mm" else 0)
            except Exception:
                pass

            layers_created = _create_layers(doc, spec.folders, warnings)
            ms = doc.ModelSpace
            bodies_created = 0
            for body in spec.bodies:
                try:
                    if _build_body_autocad(ms, body, scale, warnings):
                        bodies_created += 1
                except Exception as exc:
                    warnings.append(f"3D solid failed for {body.member_id}: {exc}")

            if bodies_created == 0:
                errors.append("AutoCAD built 0 3D bodies.")
                return AutoCADResult(
                    ok=False,
                    dwg_path=str(out_path),
                    bodies_created=0,
                    layers_created=layers_created,
                    app_name=app_name,
                    warnings=warnings,
                    errors=errors,
                    cad_version=cad_version,
                )

            _stamp_summary_info(doc, spec.custom_properties, warnings)
            try:
                vp = getattr(doc, "ActiveViewport", None)
                if vp is not None:
                    vp.Direction = _pt3((1.0, -1.0, 1.0))
                    doc.ActiveViewport = vp
            except Exception:
                pass
            try:
                acad_app.ZoomExtents()
            except Exception:
                pass
            doc.SaveAs(str(out_path.resolve()))

            return AutoCADResult(
                ok=True,
                dwg_path=str(out_path),
                bodies_created=bodies_created,
                layers_created=layers_created,
                app_name=app_name,
                warnings=warnings,
                errors=errors,
                cad_version=cad_version,
            )
        except Exception as exc:
            logging.exception("AutoCAD export failed")
            errors.append(str(exc))
            return AutoCADResult(
                ok=False,
                dwg_path=str(out_path),
                app_name=app_name,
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
