"""Pure-Python ISO 10303-21 (AP214) multi-body STEP exporter."""
from __future__ import annotations

import math
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable

from ..models import CrateDesign, PlacementRow
from .geometry3d import SolidBody, Vec3, _cross, _dot, _norm, _sub, build_solid_primitives
from .spec import FOLDER_ORDER, group_folder_name


def _step_str(val: str) -> str:
    return (val or "").replace("'", "''")


def _fmt_num(v: float) -> str:
    if abs(v) < 1e-10:
        return "0.0"
    s = f"{v:.6f}".rstrip("0").rstrip(".")
    return f"{s}.0" if "." not in s else s


def _ortho_ref(normal: Vec3) -> Vec3:
    ref = (1.0, 0.0, 0.0) if abs(normal[0]) < 0.8 else (0.0, 1.0, 0.0)
    proj = _dot(ref, normal)
    cand = (ref[0] - proj * normal[0], ref[1] - proj * normal[1], ref[2] - proj * normal[2])
    return _norm(cand)


class _StepBuilder:
    def __init__(self) -> None:
        self._next_id = 1
        self._lines: list[str] = []

    def add(self, entity: str) -> int:
        eid = self._next_id
        self._next_id += 1
        self._lines.append(f"#{eid}={entity};")
        return eid

    def point(self, label: str, p: Vec3) -> int:
        return self.add(f"CARTESIAN_POINT('{_step_str(label)}',({_fmt_num(p[0])},{_fmt_num(p[1])},{_fmt_num(p[2])}))")

    def direction(self, label: str, d: Vec3) -> int:
        u = _norm(d)
        return self.add(f"DIRECTION('{_step_str(label)}',({_fmt_num(u[0])},{_fmt_num(u[1])},{_fmt_num(u[2])}))")

    def axis2(self, label: str, origin: Vec3, z_dir: Vec3, ref_dir: Vec3) -> int:
        p = self.point("", origin)
        z = self.direction("", z_dir)
        r = self.direction("", ref_dir)
        return self.add(f"AXIS2_PLACEMENT_3D('{_step_str(label)}',#{p},#{z},#{r})")

    def finish(self, name: str) -> str:
        ts = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")
        sname = _step_str(name)
        header = [
            "ISO-10303-21;",
            "HEADER;",
            "FILE_DESCRIPTION(('Crate Designer Multi-Body Assembly'),'2;1');",
            f"FILE_NAME('{sname}.step','{ts}',('Crate Designer'),('Crate Designer'),'Crate Engine','Crate Engine','');",
            "FILE_SCHEMA(('AUTOMOTIVE_DESIGN { 1 0 10303 214 1 1 1 1 }'));",
            "ENDSEC;",
            "DATA;",
        ]
        footer = ["ENDSEC;", "END-ISO-10303-21;", ""]
        return "\n".join(header + self._lines + footer)


def _emit_solid_brep(
    sb: _StepBuilder,
    body: SolidBody,
    scale: float,
) -> int:
    verts_scaled: list[Vec3] = [
        (v[0] * scale, v[1] * scale, v[2] * scale) for v in body.vertices
    ]
    vtx_pts = [sb.add(f"VERTEX_POINT('',#{sb.point('', p)})") for p in verts_scaled]

    # Deduplicate undirected edges using canonical (min, max) vertex pair.
    edge_curves: dict[tuple[int, int], int] = {}

    def get_oriented_edge(i0: int, i1: int) -> int:
        if i0 < i1:
            key = (i0, i1)
            forward = True
            a, b = i0, i1
        else:
            key = (i1, i0)
            forward = False
            a, b = i1, i0

        ec = edge_curves.get(key)
        if ec is None:
            pa, pb = verts_scaled[a], verts_scaled[b]
            delta = _sub(pb, pa)
            length = math.sqrt(_dot(delta, delta))
            dir_id = sb.direction("", delta)
            vec_id = sb.add(f"VECTOR('',#{dir_id},{_fmt_num(length)})")
            pt_id = sb.point("", pa)
            line_id = sb.add(f"LINE('',#{pt_id},#{vec_id})")
            ec = sb.add(f"EDGE_CURVE('',#{vtx_pts[a]},#{vtx_pts[b]},#{line_id},.T.)")
            edge_curves[key] = ec

        flag = ".T." if forward else ".F."
        return sb.add(f"ORIENTED_EDGE('',*,*,#{ec},{flag})")

    adv_faces: list[int] = []
    for loop, nrm in zip(body.faces, body.normals):
        oedges = [
            get_oriented_edge(loop[i], loop[(i + 1) % len(loop)])
            for i in range(len(loop))
        ]
        eloop = sb.add(f"EDGE_LOOP('',({','.join(f'#{e}' for e in oedges)}))")
        bound = sb.add(f"FACE_OUTER_BOUND('',#{eloop},.T.)")
        ref_d = _ortho_ref(nrm)
        ax2 = sb.axis2("", verts_scaled[loop[0]], nrm, ref_d)
        plane = sb.add(f"PLANE('',#{ax2})")
        adv_faces.append(sb.add(f"ADVANCED_FACE('',(#{bound}),#{plane},.T.)"))

    shell = sb.add(f"CLOSED_SHELL('',({','.join(f'#{f}' for f in adv_faces)}))")
    label = f"{body.member_id} {body.description}".strip()
    return sb.add(f"MANIFOLD_SOLID_BREP('{_step_str(label)}',#{shell})")


def render_step_text(
    design_or_rows: CrateDesign | Iterable[PlacementRow],
    units: str = "mm",
    y_up: bool = True,
    name: str = "CrateDesign",
    assembly: bool = True,
) -> str:
    """Render an ISO 10303-21 AP214 multi-body STEP assembly/part with colors & panel transparency."""
    u = units.strip().lower()
    if u not in ("mm", "in"):
        raise ValueError(f"Unsupported STEP units '{units}'; expected 'mm' or 'in'")
    scale = 25.4 if u == "mm" else 1.0

    bodies = build_solid_primitives(design_or_rows, sw_y_up=y_up)
    sb = _StepBuilder()

    app_ctx = sb.add("APPLICATION_CONTEXT('automotive design')")
    sb.add(f"APPLICATION_PROTOCOL_DEFINITION('international standard','automotive_design',2000,#{app_ctx})")
    prod_ctx = sb.add(f"PRODUCT_CONTEXT('',# {app_ctx},'mechanical')".replace("# ", "#"))
    pdc = sb.add(f"PRODUCT_DEFINITION_CONTEXT('part definition',#{app_ctx},'design')")

    if u == "mm":
        len_unit = sb.add("(LENGTH_UNIT()NAMED_UNIT(*)SI_UNIT(.MILLI.,.METRE.))")
    else:
        si_mm = sb.add("(LENGTH_UNIT()SI_UNIT(.MILLI.,.METRE.))")
        dim_exp = sb.add("DIMENSIONAL_EXPONENTS(1.0,0.0,0.0,0.0,0.0,0.0,0.0)")
        u_meas = sb.add(f"LENGTH_MEASURE_WITH_UNIT(LENGTH_MEASURE(25.4),#{si_mm})")
        len_unit = sb.add(f"(CONVERSION_BASED_UNIT('INCH',#{u_meas})LENGTH_UNIT()NAMED_UNIT(#{dim_exp}))")

    ang_unit = sb.add("(NAMED_UNIT(*)PLANE_ANGLE_UNIT()SI_UNIT($,.RADIAN.))")
    sol_unit = sb.add("(NAMED_UNIT(*)SI_UNIT($,.STERADIAN.)SOLID_ANGLE_UNIT())")
    uncert = sb.add(f"UNCERTAINTY_MEASURE_WITH_UNIT(LENGTH_MEASURE(1.0E-5),#{len_unit},'distance_accuracy_value','confusion accuracy')")
    sname = _step_str(name)
    geom_ctx = sb.add(
        f"(GEOMETRIC_REPRESENTATION_CONTEXT(3)GLOBAL_UNCERTAINTY_ASSIGNED_CONTEXT((#{uncert}))"
        f"GLOBAL_UNIT_ASSIGNED_CONTEXT((#{len_unit},#{ang_unit},#{sol_unit}))"
        f"REPRESENTATION_CONTEXT('{sname}','TOP_LEVEL_ASSEMBLY_PART'))"
    )

    origin_ax = sb.axis2("", (0.0, 0.0, 0.0), (0.0, 0.0, 1.0), (1.0, 0.0, 0.0))

    sname = _step_str(name)
    prod = sb.add(f"PRODUCT('{sname}','{sname}','',(#{prod_ctx}))")
    pdf = sb.add(f"PRODUCT_DEFINITION_FORMATION('','',#{prod})")
    pd = sb.add(f"PRODUCT_DEFINITION('design','',#{pdf},#{pdc})")
    pds = sb.add(f"PRODUCT_DEFINITION_SHAPE('','',#{pd})")

    all_products = [prod]
    breps: list[tuple[int, tuple[int, int, int], float]] = []

    if assembly and bodies:
        grouped: dict[str, list[SolidBody]] = {fn: [] for fn in FOLDER_ORDER}
        for b in bodies:
            grouped.setdefault(group_folder_name(b.group), []).append(b)
        sr_root = sb.add(f"SHAPE_REPRESENTATION('{sname}',(#{origin_ax}),#{geom_ctx})")
        sb.add(f"SHAPE_DEFINITION_REPRESENTATION(#{pds},#{sr_root})")

        for folder_name, grp_bodies in grouped.items():
            if not grp_bodies:
                continue
            fn_step = _step_str(folder_name)
            g_prod = sb.add(f"PRODUCT('{fn_step}','{fn_step}','',(#{prod_ctx}))")
            all_products.append(g_prod)
            g_pdf = sb.add(f"PRODUCT_DEFINITION_FORMATION('','',#{g_prod})")
            g_pd = sb.add(f"PRODUCT_DEFINITION('design','',#{g_pdf},#{pdc})")
            g_pds = sb.add(f"PRODUCT_DEFINITION_SHAPE('','',#{g_pd})")

            grp_brep_ids: list[int] = []
            for body in grp_bodies:
                bid = _emit_solid_brep(sb, body, scale)
                grp_brep_ids.append(bid)
                breps.append((bid, body.color_rgb, 0.45 if body.is_panel else 0.0))

            g_ax = sb.axis2("", (0.0, 0.0, 0.0), (0.0, 0.0, 1.0), (1.0, 0.0, 0.0))
            rep_items = ",".join([f"#{g_ax}"] + [f"#{bid}" for bid in grp_brep_ids])
            g_sr = sb.add(f"ADVANCED_BREP_SHAPE_REPRESENTATION('{fn_step}',({rep_items}),#{geom_ctx})")
            sb.add(f"SHAPE_DEFINITION_REPRESENTATION(#{g_pds},#{g_sr})")

            idt = sb.add(f"ITEM_DEFINED_TRANSFORMATION('','',#{g_ax},#{origin_ax})")
            rr = sb.add(
                f"(REPRESENTATION_RELATIONSHIP('','',#{g_sr},#{sr_root})"
                f"REPRESENTATION_RELATIONSHIP_WITH_TRANSFORMATION(#{idt})"
                f"SHAPE_REPRESENTATION_RELATIONSHIP())"
            )
            nauo = sb.add(f"NEXT_ASSEMBLY_USAGE_OCCURRENCE('{fn_step}','{fn_step}','',#{pd},#{g_pd},$)")
            nauo_pds = sb.add(f"PRODUCT_DEFINITION_SHAPE('','',#{nauo})")
            sb.add(f"CONTEXT_DEPENDENT_SHAPE_REPRESENTATION(#{rr},#{nauo_pds})")
    else:
        for body in bodies:
            bid = _emit_solid_brep(sb, body, scale)
            breps.append((bid, body.color_rgb, 0.45 if body.is_panel else 0.0))
        rep_items = ",".join([f"#{origin_ax}"] + [f"#{bid}" for bid, _, _ in breps])
        shape_rep = sb.add(f"ADVANCED_BREP_SHAPE_REPRESENTATION('{sname}',({rep_items}),#{geom_ctx})")
        sb.add(f"SHAPE_DEFINITION_REPRESENTATION(#{pds},#{shape_rep})")

    prod_refs = ",".join(f"#{pid}" for pid in all_products)
    sb.add(f"PRODUCT_RELATED_PRODUCT_CATEGORY('part',$,({prod_refs}))")

    # Group STYLED_ITEM presentation styles by (RGB, transparency)
    style_cache: dict[tuple[tuple[int, int, int], float], int] = {}
    styled_items: list[int] = []
    for brep_id, rgb, transp in breps:
        key = (rgb, round(transp, 2))
        psa = style_cache.get(key)
        if psa is None:
            r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
            col = sb.add(f"COLOUR_RGB('',{_fmt_num(r)},{_fmt_num(g)},{_fmt_num(b)})")
            fac = sb.add(f"FILL_AREA_STYLE_COLOUR('',#{col})")
            fas = sb.add(f"FILL_AREA_STYLE('',(#{fac}))")
            ssfa = sb.add(f"SURFACE_STYLE_FILL_AREA(#{fas})")
            if transp > 0.0:
                sst = sb.add(f"SURFACE_STYLE_TRANSPARENT({_fmt_num(transp)})")
                ssr = sb.add(f"SURFACE_STYLE_RENDERING_WITH_PROPERTIES(.CONSTANT_SHADING.,#{col},(#{sst}))")
                sss = sb.add(f"SURFACE_SIDE_STYLE('',(#{ssfa},#{ssr}))")
            else:
                sss = sb.add(f"SURFACE_SIDE_STYLE('',(#{ssfa}))")
            ssu = sb.add(f"SURFACE_STYLE_USAGE(.BOTH.,#{sss})")
            psa = sb.add(f"PRESENTATION_STYLE_ASSIGNMENT((#{ssu}))")
            style_cache[key] = psa
        styled_items.append(sb.add(f"STYLED_ITEM('color',(#{psa}),#{brep_id})"))

    if styled_items:
        si_list = ",".join(f"#{s}" for s in styled_items)
        sb.add(f"MECHANICAL_DESIGN_GEOMETRIC_PRESENTATION_REPRESENTATION('',({si_list}),#{geom_ctx})")

    return sb.finish(name)


def export_step(
    design_or_rows: CrateDesign | Iterable[PlacementRow],
    path: str | Path,
    units: str = "mm",
    y_up: bool = True,
    assembly: bool = True,
) -> Path:
    """Write an ISO 10303-21 AP214 multi-body STEP assembly or part file."""
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    text = render_step_text(design_or_rows, units=units, y_up=y_up, name=out.stem or "CrateDesign", assembly=assembly)
    out.write_text(text, encoding="utf-8")
    return out
