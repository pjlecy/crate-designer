"""Native Rhino 7 / 8 (.3dm) builder using official OpenNURBS (rhino3dm)."""
from __future__ import annotations

import os
import shutil
import subprocess
import uuid
from dataclasses import dataclass, field
from pathlib import Path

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

try:
    import rhino3dm  # type: ignore
except ImportError:  # pragma: no cover - optional runtime dependency
    rhino3dm = None  # type: ignore[assignment]


@dataclass
class RhinoResult:
    ok: bool
    path: str = ""
    bodies_created: int = 0
    layers_created: int = 0
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    opened_in_gui: bool = False


def is_rhino_3dm_available() -> bool:
    """Return True when the rhino3dm OpenNURBS module is importable."""
    return rhino3dm is not None


def find_rhino_gui() -> Path | None:
    """Locate an installed Rhino 7 or Rhino 8 desktop executable on this machine."""
    which = shutil.which("Rhino") or shutil.which("Rhino.exe")
    if which:
        p = Path(which)
        if p.is_file():
            return p
    for cand in (
        Path(r"C:\Program Files\Rhino 8\System\Rhino.exe"),
        Path(r"C:\Program Files\Rhino 7\System\Rhino.exe"),
        Path(r"C:\Program Files\Rhino 6\System\Rhino.exe"),
    ):
        if cand.is_file():
            return cand
    return None


def open_in_rhino(path: str | Path) -> bool:
    """Open an existing .3dm file in the Rhino desktop application."""
    target = Path(path)
    if not target.is_file():
        return False
    exe = find_rhino_gui()
    if exe is None:
        return False
    kwargs: dict = {}
    if os.name == "nt":
        kwargs["creationflags"] = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
    subprocess.Popen([str(exe), str(target.resolve())], **kwargs)
    return True


def _profile_point_3d(prof: ExtrusionProfile, start_s: float, u_s: float, v_s: float) -> "rhino3dm.Point3d":
    if prof.axis == "Z":
        return rhino3dm.Point3d(u_s, v_s, start_s)
    if prof.axis == "Y":
        return rhino3dm.Point3d(u_s, start_s, v_s)
    return rhino3dm.Point3d(start_s, u_s, v_s)


def _extrusion_brep_from_profile(prof: ExtrusionProfile, scale: float) -> "rhino3dm.Brep | None":
    if rhino3dm is None or not prof.loop_2d_in:
        return None
    start_s = prof.start_in * scale
    depth_s = prof.depth_in * scale
    if abs(depth_s) < 1e-6:
        return None
    pts = [_profile_point_3d(prof, start_s, u * scale, v * scale) for u, v in prof.loop_2d_in]
    pts.append(pts[0])
    crv = rhino3dm.Polyline(pts).ToPolylineCurve()
    if crv is None:
        return None

    ax_idx = {"X": 0, "Y": 1, "Z": 2}[prof.axis]
    tol = 1e-2 * scale
    for height in (depth_s, -depth_s):
        ex = rhino3dm.Extrusion.Create(crv, height, True)
        if ex is None or not ex.IsValid:
            continue
        bb = ex.GetBoundingBox(True)
        bmin = (bb.Min.X, bb.Min.Y, bb.Min.Z)[ax_idx]
        bmax = (bb.Max.X, bb.Max.Y, bb.Max.Z)[ax_idx]
        if abs(bmin - start_s) <= tol and abs(bmax - (start_s + depth_s)) <= tol:
            brep = ex.ToBrep()
            if brep is not None and brep.IsValid:
                return brep
    return None


def _build_rhino_model(design: CrateDesign, units: str = "in") -> tuple["rhino3dm.File3dm", int, int, list[str]]:
    if rhino3dm is None:
        raise RuntimeError("rhino3dm package is not installed; install with `pip install rhino3dm`.")

    u = (units or "in").strip().lower()
    if u not in ("in", "mm"):
        raise ValueError(f"Unsupported Rhino units '{units}'; use 'in' or 'mm'")
    scale = 25.4 if u == "mm" else 1.0

    spec = build_cad_spec(design, sw_y_up=False)
    model = rhino3dm.File3dm()
    model.ApplicationName = "Crate Designer Studio"
    model.Settings.ModelUnitSystem = (
        rhino3dm.UnitSystem.Millimeters if u == "mm" else rhino3dm.UnitSystem.Inches
    )

    for k, v in spec.custom_properties.items():
        model.Strings.SetString(str(k), str(v))

    # Create top-level 'Crate' parent layer + child layers matching FOLDER_ORDER
    parent = rhino3dm.Layer()
    parent.Name = "Crate"
    parent.Id = uuid.uuid4()
    parent.Color = (210, 178, 128, 255)
    model.Layers.Add(parent)
    parent_id = parent.Id

    ordered_folders = [fn for fn in FOLDER_ORDER if fn in spec.folders]
    for fn in spec.folders:
        if fn not in ordered_folders:
            ordered_folders.append(fn)

    layer_indices: dict[str, int] = {}
    for fn in ordered_folders:
        child = rhino3dm.Layer()
        child.Name = fn
        child.Id = uuid.uuid4()
        child.ParentLayerId = parent_id
        sample = spec.folders[fn][0]
        r, g, b = sample.color_rgb
        child.Color = (r, g, b, 255)
        model.Layers.Add(child)
        layer_indices[fn] = len(model.Layers) - 1

    material_cache: dict[tuple[int, int, int, int], int] = {}

    def _get_material_index(body: CadBodySpec) -> int:
        r, g, b = body.color_rgb
        t_key = int(round(body.transparency * 100))
        key = (r, g, b, t_key)
        if key in material_cache:
            return material_cache[key]
        mat = rhino3dm.Material()
        mat.Name = f"Wood_{r}_{g}_{b}{'_T' if body.is_panel else ''}"
        mat.DiffuseColor = (r, g, b, 255)
        mat.Transparency = float(body.transparency)
        model.Materials.Add(mat)
        idx = len(model.Materials) - 1
        material_cache[key] = idx
        return idx

    bodies_created = 0
    warnings: list[str] = []

    for body in spec.bodies:
        attrs = rhino3dm.ObjectAttributes()
        attrs.Name = body.member_id
        attrs.LayerIndex = layer_indices.get(body.folder, 0)
        attrs.MaterialIndex = _get_material_index(body)
        attrs.MaterialSource = rhino3dm.ObjectMaterialSource.MaterialFromObject
        attrs.SetUserString("MemberID", body.member_id)
        attrs.SetUserString("Group", body.group)
        attrs.SetUserString("Folder", body.folder)
        attrs.SetUserString("Profile", body.profile)
        attrs.SetUserString("CutLengthIn", f"{body.cut_length_in:.4f}")
        attrs.SetUserString("Description", body.description)

        box = is_axis_aligned_box(body)
        if box is not None:
            xmin, ymin, zmin, xmax, ymax, zmax = box
            bbox = rhino3dm.BoundingBox(
                xmin * scale,
                ymin * scale,
                zmin * scale,
                xmax * scale,
                ymax * scale,
                zmax * scale,
            )
            brep = rhino3dm.Brep.CreateFromBox(bbox)
            if brep is not None:
                model.Objects.AddBrep(brep, attrs)
                bodies_created += 1
                continue

        prof = extract_extrusion_profile(body)
        if prof is not None:
            brep_prof = _extrusion_brep_from_profile(prof, scale)
            if brep_prof is not None:
                model.Objects.AddBrep(brep_prof, attrs)
                bodies_created += 1
                continue

        # Mesh fallback only if solid extrusion profile extraction fails
        mesh = rhino3dm.Mesh()
        vert_map: dict[tuple[float, float, float], int] = {}

        def _add_v(pt: tuple[float, float, float]) -> int:
            key = (round(pt[0] * scale, 6), round(pt[1] * scale, 6), round(pt[2] * scale, 6))
            idx = vert_map.get(key)
            if idx is None:
                idx = mesh.Vertices.Add(pt[0] * scale, pt[1] * scale, pt[2] * scale)
                vert_map[key] = idx
            return idx

        tris = cad_body_triangles(body)
        for pa, pb, pc in tris:
            i0 = _add_v(pa)
            i1 = _add_v(pb)
            i2 = _add_v(pc)
            if i0 != i1 and i1 != i2 and i0 != i2:
                mesh.Faces.AddFace(i0, i1, i2)

        if len(mesh.Faces) > 0:
            mesh.Normals.ComputeNormals()
            mesh.Compact()
            model.Objects.AddMesh(mesh, attrs)
            bodies_created += 1
        else:
            warnings.append(f"Skipped empty mesh for {body.member_id}")

    return model, bodies_created, len(layer_indices), warnings


def render_rhino_3dm_bytes(design: CrateDesign, units: str = "in", version: int = 7) -> bytes:
    """Serialize a CrateDesign to native Rhino .3dm bytes in memory (default Rhino 7)."""
    model, _, _, _ = _build_rhino_model(design, units=units)
    opts = rhino3dm.File3dmWriteOptions()
    opts.Version = int(version)
    return bytes(model.ToByteArray(opts))


def export_rhino_3dm(
    design: CrateDesign,
    output_path: str | Path | None = None,
    units: str = "in",
    open_in_gui: bool = False,
) -> RhinoResult:
    """Write a native Rhino 7 / 8 .3dm model with layers, wood materials, and BOM user strings."""
    if rhino3dm is None:
        return RhinoResult(
            ok=False,
            errors=["rhino3dm package is not installed; install with `pip install rhino3dm`."],
        )

    stem = (design.job.job_no or design.job.product or "crate_design").strip() or "crate_design"
    if output_path:
        out_path = Path(output_path)
        if out_path.suffix.lower() != ".3dm":
            out_path = out_path.with_suffix(".3dm")
    else:
        out_path = Path("Exports") / f"{stem}.3dm"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        model, bodies_created, layers_created, warnings = _build_rhino_model(design, units=units)
        ok_write = bool(model.Write(str(out_path.resolve()), 7))
        if not ok_write or not out_path.is_file():
            return RhinoResult(
                ok=False,
                path=str(out_path),
                bodies_created=bodies_created,
                layers_created=layers_created,
                warnings=warnings,
                errors=[f"Failed to write Rhino .3dm file: {out_path}"],
            )
        opened = open_in_rhino(out_path) if open_in_gui else False
        return RhinoResult(
            ok=True,
            path=str(out_path),
            bodies_created=bodies_created,
            layers_created=layers_created,
            warnings=warnings,
            opened_in_gui=opened,
        )
    except Exception as exc:
        return RhinoResult(
            ok=False,
            path=str(out_path),
            errors=[str(exc)],
        )
