"""Pure-Python 3D mesh exporters (binary/ASCII STL and Wavefront OBJ + MTL)."""
from __future__ import annotations

import struct
from pathlib import Path
from typing import Iterable

from ..models import CrateDesign, PlacementRow
from .geometry3d import Vec3, build_solid_primitives


def _scale_pt(p: Vec3, scale: float) -> Vec3:
    return (p[0] * scale, p[1] * scale, p[2] * scale)


def render_stl_bytes(
    design_or_rows: CrateDesign | Iterable[PlacementRow],
    binary: bool = True,
    units: str = "in",
    y_up: bool = True,
    name: str = "CrateDesign",
) -> bytes:
    """Serialize crate geometry to binary or ASCII STL bytes."""
    u = units.strip().lower()
    if u not in ("in", "mm"):
        raise ValueError(f"Unsupported STL units '{units}'; expected 'in' or 'mm'")
    scale = 25.4 if u == "mm" else 1.0

    bodies = build_solid_primitives(design_or_rows, sw_y_up=y_up)
    tris: list[tuple[Vec3, Vec3, Vec3, Vec3]] = []
    for body in bodies:
        for nrm, a, b, c in body.triangles():
            tris.append((nrm, _scale_pt(a, scale), _scale_pt(b, scale), _scale_pt(c, scale)))

    if not binary:
        lines = [f"solid {name}"]
        for nrm, a, b, c in tris:
            lines.append(f"  facet normal {nrm[0]:.6f} {nrm[1]:.6f} {nrm[2]:.6f}")
            lines.append("    outer loop")
            lines.append(f"      vertex {a[0]:.6f} {a[1]:.6f} {a[2]:.6f}")
            lines.append(f"      vertex {b[0]:.6f} {b[1]:.6f} {b[2]:.6f}")
            lines.append(f"      vertex {c[0]:.6f} {c[1]:.6f} {c[2]:.6f}")
            lines.append("    endloop")
            lines.append("  endfacet")
        lines.append(f"endsolid {name}")
        return ("\n".join(lines) + "\n").encode("utf-8")

    hdr_text = f"Crate Designer STL ({u})".encode("ascii", errors="ignore")[:80]
    header = hdr_text.ljust(80, b"\x00")
    buf = bytearray(header)
    buf.extend(struct.pack("<I", len(tris)))
    for nrm, a, b, c in tris:
        buf.extend(
            struct.pack(
                "<12fH",
                nrm[0], nrm[1], nrm[2],
                a[0], a[1], a[2],
                b[0], b[1], b[2],
                c[0], c[1], c[2],
                0,
            )
        )
    return bytes(buf)


def export_stl(
    design_or_rows: CrateDesign | Iterable[PlacementRow],
    path: str | Path,
    binary: bool = True,
    units: str = "in",
    y_up: bool = True,
) -> Path:
    """Write crate geometry to a binary or ASCII STL file."""
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    data = render_stl_bytes(design_or_rows, binary=binary, units=units, y_up=y_up, name=out.stem or "CrateDesign")
    out.write_bytes(data)
    return out


def render_obj_mtl(
    design_or_rows: CrateDesign | Iterable[PlacementRow],
    mtl_filename: str = "crate.mtl",
    units: str = "in",
    y_up: bool = True,
) -> tuple[str, str]:
    """Render Wavefront OBJ + MTL text pair preserving member groups and RGB colors."""
    u = units.strip().lower()
    if u not in ("in", "mm"):
        raise ValueError(f"Unsupported OBJ units '{units}'; expected 'in' or 'mm'")
    scale = 25.4 if u == "mm" else 1.0

    bodies = build_solid_primitives(design_or_rows, sw_y_up=y_up)
    obj_lines = [
        f"# Crate Designer Wavefront OBJ ({u})",
        f"mtllib {mtl_filename}",
    ]
    materials: dict[str, tuple[tuple[int, int, int], bool]] = {}
    v_offset = 1
    vn_offset = 1

    for body in bodies:
        is_panel = bool(body.is_panel)
        r_c, g_c, b_c = body.color_rgb
        mat_name = f"mat_{r_c}_{g_c}_{b_c}_{'panel' if is_panel else 'solid'}"
        materials[mat_name] = (body.color_rgb, is_panel)
        obj_lines.append(f"o {body.member_id}")
        obj_lines.append(f"g {body.group}")
        obj_lines.append(f"usemtl {mat_name}")

        for v in body.vertices:
            sv = _scale_pt(v, scale)
            obj_lines.append(f"v {sv[0]:.6f} {sv[1]:.6f} {sv[2]:.6f}")

        # Emit indexed triangles referencing body.vertices directly
        vert_idx_map = {v: i for i, v in enumerate(body.vertices)}
        for loop, nrm in zip(body.faces, body.normals):
            obj_lines.append(f"vn {nrm[0]:.6f} {nrm[1]:.6f} {nrm[2]:.6f}")
            vn_id = vn_offset
            vn_offset += 1
            # Reconstruct triangle indices matching vertex positions inside body
            from .geometry3d import _ear_clip_face

            for _, pa, pb, pc in _ear_clip_face(body.vertices, loop, nrm):
                ia = v_offset + vert_idx_map[pa]
                ib = v_offset + vert_idx_map[pb]
                ic = v_offset + vert_idx_map[pc]
                obj_lines.append(f"f {ia}//{vn_id} {ib}//{vn_id} {ic}//{vn_id}")
        v_offset += len(body.vertices)

    mtl_lines = ["# Crate Designer Material Library"]
    for mat_name, ((r, g, b), is_panel) in sorted(materials.items()):
        mtl_lines.append(f"newmtl {mat_name}")
        mtl_lines.append(f"Kd {r / 255.0:.4f} {g / 255.0:.4f} {b / 255.0:.4f}")
        mtl_lines.append("Ka 0.1500 0.1500 0.1500")
        mtl_lines.append("Ks 0.0500 0.0500 0.0500")
        mtl_lines.append(f"d {0.5500 if is_panel else 1.0000:.4f}")
        mtl_lines.append("")

    return "\n".join(obj_lines) + "\n", "\n".join(mtl_lines) + "\n"


def export_obj(
    design_or_rows: CrateDesign | Iterable[PlacementRow],
    obj_path: str | Path,
    units: str = "in",
    y_up: bool = True,
) -> tuple[Path, Path]:
    """Write paired Wavefront .obj and .mtl files."""
    obj_out = Path(obj_path)
    obj_out.parent.mkdir(parents=True, exist_ok=True)
    mtl_out = obj_out.with_suffix(".mtl")
    obj_text, mtl_text = render_obj_mtl(
        design_or_rows, mtl_filename=mtl_out.name, units=units, y_up=y_up
    )
    obj_out.write_text(obj_text, encoding="utf-8")
    mtl_out.write_text(mtl_text, encoding="utf-8")
    return obj_out, mtl_out
