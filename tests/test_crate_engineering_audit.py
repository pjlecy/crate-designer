"""Extensive engineering audit across 30+ crate configurations.

Checks exact 3D SAT solid-to-solid clash freedom (including mitered diagonals and
4-way notched skids), product clear-space protection, zero floating boards, manifold
Euler topology (V - E + F == 2), OD bounds, BOM/nest conservation, lid short-span
option, true flat pallets, and cross-format CAD exports.
"""
from __future__ import annotations

import math
from dataclasses import replace
from pathlib import Path

import pytest

from crate_engine import JobSpec, ShopConfig, design_crate
from crate_engine.cad import (
    SolidBody,
    build_solid_primitives,
    export_dxf,
    export_obj,
    export_step,
    export_stl,
)
from crate_engine.io_xlsx import export_xlsx

# --- 30+ Real-World Crate & Pallet Matrix ---

DESIGN_MATRIX: list[tuple[str, JobSpec, dict]] = [
    ("01_ref_a_default", JobSpec(), {}),
    ("02_small_parcel", JobSpec(product_length_in=24, product_width_in=18, product_height_in=16), {}),
    ("03_medium_industrial", JobSpec(product_length_in=60, product_width_in=36, product_height_in=42, air_gap_in=1), {}),
    ("04_tall_tip_check", JobSpec(product_length_in=36, product_width_in=30, product_height_in=72), {}),
    ("05_laydown_reorient", JobSpec(product_length_in=36, product_width_in=28, product_height_in=68, allow_lay_down=True), {}),
    ("06_heavy_4way_tier_b", JobSpec(product_length_in=84, product_width_in=42, product_height_in=48, product_weight_lb=1850, opt_skid="4x4", opt_fork_entry="4-way"), {}),
    ("07_heavy_tier_c", JobSpec(product_length_in=92, product_width_in=46, product_height_in=52, product_weight_lb=3500, opt_skid="4x6 on edge", opt_str_orient="on edge", wall_material="Plywood 3/4", lid_material="Plywood 3/4"), {}),
    ("08_oversized_spliced_156", JobSpec(product_length_in=156, product_width_in=50, product_height_in=48, product_weight_lb=2400), {}),
    ("09_oversized_spliced_168", JobSpec(product_length_in=168, product_width_in=64, product_height_in=54, wall_material="Plywood 1/2", lid_material="Plywood 1/2"), {}),
    ("10_flat_pallet_48x40", JobSpec(product_length_in=48, product_width_in=40, product_height_in=0, product_weight_lb=1200, wall_material="(none)", lid_material="(none)"), {}),
    ("11_flat_pallet_72x48_4way", JobSpec(product_length_in=72, product_width_in=48, product_height_in=0, opt_skid="4x4", opt_fork_entry="4-way", wall_material="(none)", lid_material="(none)"), {}),
    ("12_flat_pallet_96x48_plydeck", JobSpec(product_length_in=96, product_width_in=48, product_height_in=0, opt_deck="Plywood 3/4 solid", wall_material="(none)", lid_material="(none)"), {}),
    ("13_open_frame_crate", JobSpec(product_length_in=48, product_width_in=40, product_height_in=36, wall_material="(none)", lid_material="(none)"), {}),
    ("14_open_frame_large", JobSpec(product_length_in=90, product_width_in=44, product_height_in=50, wall_material="(none)", lid_material="(none)"), {}),
    ("15_diagonal_bracing_on", JobSpec(product_length_in=64, product_width_in=34, product_height_in=38, diagonal_bracing="Yes"), {}),
    ("16_stackable_lid_joists", JobSpec(product_length_in=62, product_width_in=38, product_height_in=34, stackable_lid="Yes"), {}),
    ("17_runners_2way", JobSpec(product_length_in=58, product_width_in=34, product_height_in=32, opt_runners="Yes"), {}),
    ("18_runners_4way_notched", JobSpec(product_length_in=78, product_width_in=44, product_height_in=40, opt_skid="4x4", opt_fork_entry="4-way", opt_runners="Yes"), {}),
    ("19_skid_4x6_flat_4way", JobSpec(product_length_in=74, product_width_in=40, product_height_in=38, opt_skid="4x6 flat", opt_fork_entry="4-way"), {}),
    ("20_skid_6x6_4way", JobSpec(product_length_in=80, product_width_in=44, product_height_in=42, opt_skid="6x6", opt_fork_entry="4-way"), {}),
    ("21_skid_2x6_x3_4way", JobSpec(product_length_in=76, product_width_in=42, product_height_in=40, opt_skid="2x6 stacked flat x3", opt_fork_entry="4-way"), {}),
    ("22_skid_2x6_on_edge", JobSpec(product_length_in=54, product_width_in=32, product_height_in=30, opt_skid="2x6 on edge"), {}),
    ("23_stringers_on_edge_2x6", JobSpec(product_length_in=64, product_width_in=38, product_height_in=36, opt_str_prof="2x6", opt_str_orient="on edge"), {}),
    ("24_stringers_2x8_on_edge", JobSpec(product_length_in=68, product_width_in=42, product_height_in=40, opt_str_prof="2x8", opt_str_orient="on edge"), {}),
    ("25_deck_ply_3_4_solid", JobSpec(product_length_in=56, product_width_in=34, product_height_in=32, opt_deck="Plywood 3/4 solid"), {}),
    ("26_deck_ply_1_2_solid", JobSpec(product_length_in=44, product_width_in=28, product_height_in=28, opt_deck="Plywood 1/2 solid"), {}),
    ("27_deck_2x4_boards", JobSpec(product_length_in=50, product_width_in=30, product_height_in=30, opt_deck="2x4 boards"), {}),
    ("28_deck_2x8_boards", JobSpec(product_length_in=66, product_width_in=36, product_height_in=34, opt_deck="2x8 boards"), {}),
    ("29_wall_2x6_flat_frame", JobSpec(product_length_in=72, product_width_in=40, product_height_in=44, opt_wall_frame="2x6 flat", opt_lid_cleat="2x6"), {}),
    ("30_wall_2x4_on_edge", JobSpec(product_length_in=60, product_width_in=36, product_height_in=40, opt_wall_frame="2x4 on edge"), {}),
    ("31_short_span_lid_only", JobSpec(), {"lid_short_span_only": True}),
    ("32_custom_gaps_cushion", JobSpec(product_length_in=52, product_width_in=28, product_height_in=30, air_gap_in=1.5, top_gap_in=2.5, bottom_cushion_gap_in=2.0), {}),
    ("33_no_lid_open_top", JobSpec(product_length_in=54, product_width_in=32, product_height_in=34, lid_material="(none)"), {}),
    ("34_wall_on_edge_plus_diag", JobSpec(product_length_in=58, product_width_in=34, product_height_in=38, opt_wall_frame="2x4 on edge", diagonal_bracing="Yes"), {}),
]


# --- Exact 3D Separating Axis Theorem (SAT) Collision Helpers ---


def _convex_submeshes(body: SolidBody, notch_rows: list) -> list[tuple[list[tuple[float, float, float]], list[tuple[float, float, float]]]]:
    """Return list of (vertices, face_normals) convex hulls for SAT intersection.

    Standard prisms and mitered diagonal hexagons are already convex.
    A solid notched skid is decomposed cleanly into non-overlapping convex slabs:
    one upper full-length rail above the notch tops plus bearing blocks below.
    """
    my_notches = [nt for nt in notch_rows if nt.splice_id == body.member_id]
    if not my_notches or len(body.faces) <= 6:
        return [(body.vertices, body.normals)]

    xs = [v[0] for v in body.vertices]
    ys = [v[1] for v in body.vertices]
    zs = [v[2] for v in body.vertices]
    x0, x1 = min(xs), max(xs)
    y0, y1 = min(ys), max(ys)
    z0, z1 = min(zs), max(zs)

    # Sort notches in Y; top beam sits above max notch z_top
    spans = sorted((min(nt.y1, nt.y2), max(nt.y1, nt.y2), nt.z1 + nt.thick_in / 2.0) for nt in my_notches)
    z_split = max(sp[2] for sp in spans)
    if z_split >= z1 - 1e-3 or z_split <= z0 + 1e-3:
        return [(body.vertices, body.normals)]

    ortho_nrms = [(1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0)]

    def box_verts(xa, xb, ya, yb, za, zb):
        return [(x, y, z) for x in (xa, xb) for y in (ya, yb) for z in (za, zb)]

    hulls = [(box_verts(x0, x1, y0, y1, z_split, z1), ortho_nrms)]
    cur_y = y0
    for lo, hi, _ in spans:
        if lo - cur_y > 1e-3:
            hulls.append((box_verts(x0, x1, cur_y, lo, z0, z_split), ortho_nrms))
        cur_y = max(cur_y, hi)
    if y1 - cur_y > 1e-3:
        hulls.append((box_verts(x0, x1, cur_y, y1, z0, z_split), ortho_nrms))
    return hulls


def _sat_penetration(va, na, vb, nb) -> float:
    """Return minimum directional overlap depth (>0 iff interiors overlap)."""
    axes: list[tuple[float, float, float]] = list(na) + list(nb)
    # Also include edge-edge cross products approximated via unique edge vectors on diagonal hulls
    for e_a in ((1, 0, 0), (0, 1, 0), (0, 0, 1)):
        for n_b in nb:
            cx = e_a[1] * n_b[2] - e_a[2] * n_b[1]
            cy = e_a[2] * n_b[0] - e_a[0] * n_b[2]
            cz = e_a[0] * n_b[1] - e_a[1] * n_b[0]
            clen = math.sqrt(cx * cx + cy * cy + cz * cz)
            if clen > 1e-5:
                axes.append((cx / clen, cy / clen, cz / clen))

    min_overlap = float("inf")
    for ax, ay, az in axes:
        nlen = math.sqrt(ax * ax + ay * ay + az * az)
        if nlen < 1e-9:
            continue
        ux, uy, uz = ax / nlen, ay / nlen, az / nlen
        pa = [v[0] * ux + v[1] * uy + v[2] * uz for v in va]
        pb = [v[0] * ux + v[1] * uy + v[2] * uz for v in vb]
        overlap = min(max(pa), max(pb)) - max(min(pa), min(pb))
        if overlap <= 0.0:
            return 0.0
        if overlap < min_overlap:
            min_overlap = overlap
    return min_overlap


def _euler_char(body: SolidBody) -> int:
    edges = set()
    for loop in body.faces:
        for i in range(len(loop)):
            a, b = loop[i], loop[(i + 1) % len(loop)]
            edges.add((min(a, b), max(a, b)))
    return len(body.vertices) - len(edges) + len(body.faces)


@pytest.mark.parametrize("name,job,cfg_kw", DESIGN_MATRIX, ids=[row[0] for row in DESIGN_MATRIX])
def test_crate_design_full_engineering_audit(name: str, job: JobSpec, cfg_kw: dict):
    cfg = replace(ShopConfig.rev_af_defaults(), **cfg_kw)
    d = design_crate(job, config=cfg)
    assert not d.failed, f"{name} failed: {d.t10_message}"

    g = d.geom
    notch_rows = [r for r in d.placement_rows if r.group.lower() == "notch"]

    # 1. Closed manifold B-rep + Euler characteristic in Z-up & SW Y-up
    bodies_zup = build_solid_primitives(d, sw_y_up=False)
    bodies_yup = build_solid_primitives(d, sw_y_up=True)
    assert len(bodies_zup) == len(bodies_yup) > 0
    for b in bodies_zup:
        assert _euler_char(b) == 2, f"{name}/{b.member_id} non-manifold Euler"
        assert b.signed_volume() > 0.001, f"{name}/{b.member_id} zero volume"

    # 2. Upright Y-up OD bounds match CrateGeom OD exactly
    xs = [v[0] for b in bodies_yup for v in b.vertices]
    ys = [v[1] for b in bodies_yup for v in b.vertices]
    zs = [v[2] for b in bodies_yup for v in b.vertices]
    assert abs((max(xs) - min(xs)) - g.od_l) < 0.02, f"{name} OD length mismatch"
    assert abs((max(ys) - min(ys)) - g.od_h) < 0.02, f"{name} OD height mismatch"
    assert abs((max(zs) - min(zs)) - g.od_w) < 0.02, f"{name} OD width mismatch"
    assert abs(min(ys)) < 0.01, f"{name} does not rest on floor Y=0"
    assert abs(min(zs) + g.od_w) < 0.02, f"{name} Z range mismatch"

    # 3. Zero solid-to-solid 3D SAT collision (> 0.065 in, allowing <= 1/16" cut_round framing snap)
    hulls_list = [_convex_submeshes(b, notch_rows) for b in bodies_zup]
    bboxes = [b.bbox() for b in bodies_zup]
    for i in range(len(bodies_zup)):
        a0, a1 = bboxes[i]
        for j in range(i + 1, len(bodies_zup)):
            b0, b1 = bboxes[j]
            if (
                min(a1[0], b1[0]) - max(a0[0], b0[0]) <= 0.065
                or min(a1[1], b1[1]) - max(a0[1], b0[1]) <= 0.065
                or min(a1[2], b1[2]) - max(a0[2], b0[2]) <= 0.065
            ):
                continue
            for va, na in hulls_list[i]:
                for vb, nb in hulls_list[j]:
                    pen = _sat_penetration(va, na, vb, nb)
                    assert pen <= 0.065, (
                        f"{name}: solid clash {bodies_zup[i].member_id}({bodies_zup[i].group}) "
                        f"vs {bodies_zup[j].member_id}({bodies_zup[j].group}) penetration={pen:.4f} in"
                    )

    # 4. Product clear-space protection (0 intrusion > 0.02 in into internal product zone)
    runner_lift = 0.75 if g.runners else 0.0
    px0 = g.bo + max(0.0, g.gap)
    px1 = g.bo + g.l - max(0.0, g.gap)
    py0 = g.bo + max(0.0, g.gap)
    py1 = g.bo + g.w - max(0.0, g.gap)
    pz0 = g.z_deck + runner_lift + max(0.0, g.bot_gap)
    pz1 = pz0 + max(1.0, g.prod_h)
    prod_verts = [(x, y, z) for x in (px0, px1) for y in (py0, py1) for z in (pz0, pz1)]
    prod_nrms = [(1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0)]
    for i, b in enumerate(bodies_zup):
        for va, na in hulls_list[i]:
            pen = _sat_penetration(va, na, prod_verts, prod_nrms)
            assert pen <= 0.02, f"{name}: {b.member_id}({b.group}) intrudes into product envelope by {pen:.4f} in"

    # 5. Zero floating members (every body touches or sits within 0.07 in slip tolerance of >=1 neighbor)
    if len(bodies_zup) > 1:
        for i, bi in enumerate(bodies_zup):
            a0, a1 = bboxes[i]
            connected = False
            for j in range(len(bodies_zup)):
                if i == j:
                    continue
                b0, b1 = bboxes[j]
                dx = max(0.0, max(a0[0] - b1[0], b0[0] - a1[0]))
                dy = max(0.0, max(a0[1] - b1[1], b0[1] - a1[1]))
                dz = max(0.0, max(a0[2] - b1[2], b0[2] - a1[2]))
                if dx <= 0.07 and dy <= 0.07 and dz <= 0.07:
                    connected = True
                    break
            assert connected, f"{name}: floating body {bi.member_id} ({bi.group})"

    # 6. BOM <-> Nesting conservation
    total_lum_bom = sum(ln.qty for ln in d.lumber_bom)
    total_nested_cuts = sum(len(b.cuts) for r in d.lumber_nest.values() for b in r.boards)
    total_exceeds = sum(q for r in d.lumber_nest.values() for _, _, q in r.exceeds_cuts)
    assert total_nested_cuts + total_exceeds == total_lum_bom, f"{name}: lumber BOM vs nest mismatch"

    total_pnl_bom = sum(pn.qty for pn in d.panel_bom)
    total_pnl_nested = sum(len(sh.cuts) for r in d.panel_nest.values() for sh in r.sheets)
    if not (g.side_over or g.end_over or g.lid_over or g.deck_over):
        assert total_pnl_nested == total_pnl_bom, f"{name}: panel BOM vs nest mismatch"


def test_short_span_lid_reduces_stub_cleats():
    d_default = design_crate(JobSpec(), config=ShopConfig.rev_af_defaults())
    d_short = design_crate(JobSpec(), config=replace(ShopConfig.rev_af_defaults(), lid_short_span_only=True))

    cleats_def = [r for r in d_default.placement_rows if r.group in ("LidCleat", "LidCross")]
    cleats_short = [r for r in d_short.placement_rows if r.group in ("LidCleat", "LidCross")]

    assert len(cleats_def) == 11  # 3 long + 8 stub cross cleats
    assert len(cleats_short) == 6  # 2 long + 4 continuous cross cleats
    assert d_short.purchase.total_board_feet < d_default.purchase.total_board_feet


def test_flat_pallet_has_no_walls_or_lid():
    d = design_crate(JobSpec(product_length_in=48, product_width_in=40, product_height_in=0, wall_material="(none)", lid_material="(none)"))
    assert d.geom.pallet_only is True
    assert abs(d.geom.od_h - d.geom.z_deck) < 1e-6
    wall_or_lid = [r for r in d.placement_rows if r.group in ("SideRail", "SideVert", "EndRail", "EndVert", "Diag", "PanelLid")]
    assert not wall_or_lid


def test_cross_format_cad_exports_across_extremes(tmp_path: Path):
    extremes = [
        ("ref", JobSpec()),
        ("diag", JobSpec(product_length_in=64, product_width_in=34, product_height_in=38, diagonal_bracing="Yes")),
        ("heavy4way", JobSpec(product_length_in=84, product_width_in=42, product_height_in=48, opt_skid="4x4", opt_fork_entry="4-way")),
        ("spliced", JobSpec(product_length_in=156, product_width_in=50, product_height_in=48)),
        ("pallet", JobSpec(product_length_in=48, product_width_in=40, product_height_in=0, wall_material="(none)", lid_material="(none)")),
    ]
    for tag, job in extremes:
        d = design_crate(job)
        assert not d.failed
        step = export_step(d, tmp_path / f"{tag}.step")
        dxf = export_dxf(d, tmp_path / f"{tag}.dxf")
        stl = export_stl(d, tmp_path / f"{tag}.stl")
        obj, mtl = export_obj(d, tmp_path / f"{tag}.obj")
        xlsx = export_xlsx(d, tmp_path / f"{tag}.xlsx")
        for f in (step, dxf, stl, obj, mtl, xlsx):
            assert f.is_file() and f.stat().st_size > 100
