"""Comprehensive tests for wall-framing improvements across all crate sizes."""
from __future__ import annotations

import math
from dataclasses import replace

import pytest

from crate_engine import JobSpec, ShopConfig, StockCatalog, design_crate
from crate_engine.cad import build_solid_primitives
from tests.test_crate_engineering_audit import _convex_submeshes, _euler_char, _sat_penetration


def _assert_3d_integrity(d, name: str) -> None:
    assert not d.failed, f"{name} failed: {d.t10_message}"
    notch_rows = [r for r in d.placement_rows if r.group.lower() == "notch"]
    bodies_zup = build_solid_primitives(d, sw_y_up=False)
    assert len(bodies_zup) > 0
    for b in bodies_zup:
        assert _euler_char(b) == 2, f"{name}/{b.member_id} bad Euler"
        assert b.signed_volume() > 0.001, f"{name}/{b.member_id} zero volume"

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
                        f"{name}: clash {bodies_zup[i].member_id} vs {bodies_zup[j].member_id} ({pen:.4f} in)"
                    )

    g = d.geom
    if not g.pallet_only:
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
                assert pen <= 0.02, f"{name}: {b.member_id} intrudes product by {pen:.4f} in"

    for i, bi in enumerate(bodies_zup):
        a0, a1 = bboxes[i]
        connected = any(
            max(0.0, max(a0[0] - b1[0], b0[0] - a1[0])) <= 0.07
            and max(0.0, max(a0[1] - b1[1], b0[1] - a1[1])) <= 0.07
            and max(0.0, max(a0[2] - b1[2], b0[2] - a1[2])) <= 0.07
            for j, (b0, b1) in enumerate(bboxes)
            if j != i
        )
        assert connected, f"{name}: floating body {bi.member_id} ({bi.group})"


@pytest.mark.parametrize(
    "name,job",
    [
        ("tall_96", JobSpec(60, 48, 96)),
        ("tall_78", JobSpec(30, 24, 78)),
        ("xxl_210", JobSpec(210, 60, 72)),
    ],
)
def test_zero_cut_round_vertical_bearing_gap(name: str, job: JobSpec):
    d = design_crate(job, ShopConfig.rev_af_defaults(), StockCatalog.rev_af_defaults())
    g = d.geom
    _assert_3d_integrity(d, name)
    for j in range(g.n_rs - 1):
        bay_h = g.rs_z[j + 1] - (g.rs_z[j] + g.rs_f[j])
        assert abs(bay_h / g.cut_q - round(bay_h / g.cut_q)) < 1e-6
    for j in range(g.n_re - 1):
        bay_h = g.re_z[j + 1] - (g.re_z[j] + g.re_f[j])
        assert abs(bay_h / g.cut_q - round(bay_h / g.cut_q)) < 1e-6


def test_studs_through_auto_and_explicit_styles():
    # Auto enables studs_through for any 3+ rail wall (tall or medium)
    d_tall = design_crate(JobSpec(60, 48, 96))
    assert d_tall.geom.studs_through is True
    side_verts = [m for m in d_tall.members if m.group == "SideVert"]
    assert len(side_verts) == 2 * d_tall.geom.n_vs
    assert all(abs(m.cut_in - 92.0) < 0.01 for m in side_verts)
    _assert_3d_integrity(d_tall, "tall_auto_studs_through")

    # Medium 3-rail crate (72x48x36) also gets studs_through automatically in auto mode
    d_med = design_crate(JobSpec(72, 48, 36))
    assert d_med.geom.n_rs >= 3
    assert d_med.geom.studs_through is True
    _assert_3d_integrity(d_med, "med_auto_studs_through")

    # Standard 56x31x33 stays 2-rail (no mid-rails)
    d_std = design_crate(JobSpec())
    assert d_std.geom.studs_through is False

    # Explicit rails_through override
    cfg_rt = replace(ShopConfig.rev_af_defaults(), wall_frame_style="rails_through")
    d_rt = design_crate(JobSpec(60, 48, 96), config=cfg_rt)
    assert d_rt.geom.studs_through is False
    assert len([m for m in d_rt.members if m.group == "SideVert"]) == 2 * d_rt.geom.n_vs * (d_rt.geom.n_rs - 1)
    _assert_3d_integrity(d_rt, "tall_rails_through")

    # Explicit studs_through on multi-tier crate (60x48x48 -> 3 rails)
    cfg_st = replace(ShopConfig.rev_af_defaults(), wall_frame_style="studs_through")
    d_st = design_crate(JobSpec(60, 48, 48), config=cfg_st)
    assert d_st.geom.studs_through is True
    _assert_3d_integrity(d_st, "med_studs_through")


def test_stackable_lid_joist_bearing_ledger_and_stud_cap():
    d = design_crate(JobSpec(84, 42, 48, product_weight_lb=2500, stackable_lid="Yes"))
    g = d.geom
    _assert_3d_integrity(d, "stackable_heavy")
    assert g.ledger_h == pytest.approx(3.5)
    assert g.n_vs >= 4 and g.n_ve >= 3
    ledgers = [m for m in d.members if m.group == "LidLedger"]
    joists = [m for m in d.members if m.group == "LidJoist"]
    assert len(ledgers) == 2
    assert joists
    assert ledgers[0].thick_axis == "Y"
    assert ledgers[0].thick_in == pytest.approx(1.5)
    assert ledgers[0].face_in == pytest.approx(3.5)
    # Top of on-edge ledger meets bottom of joist cleanly
    led_top = ledgers[0].z1 + ledgers[0].face_in / 2.0
    jst_bot = joists[0].z1 - joists[0].face_in / 2.0
    assert abs(led_top - jst_bot) < 1e-4


def test_corner_double_for_2x4_on_edge():
    d = design_crate(JobSpec(60, 48, 48, opt_wall_frame="2x4 on edge"))
    g = d.geom
    _assert_3d_integrity(d, "edge_corner_double")
    assert g.corner_double is True
    assert g.end_corner_double is True
    assert g.vs_f[0] == pytest.approx(3.0)
    assert g.vs_f[-1] == pytest.approx(3.0)
    assert g.ve_f[0] == pytest.approx(3.0)
    assert g.ve_f[-1] == pytest.approx(3.0)
    dbl_verts = [m for m in d.members if m.group == "SideVert" and "corner vertical (doubled)" in m.desc.lower()]
    assert len(dbl_verts) == 8
    dbl_end_verts = [m for m in d.members if m.group == "EndVert" and "end corner vertical (doubled)" in m.desc.lower()]
    assert len(dbl_end_verts) == 8


def test_shallow_wall_rule1_fix_and_light_profiles():
    d_low = design_crate(JobSpec(48, 30, 7))
    assert d_low.geom.n_vs == 2  # no redundant 3" center stub vertical
    _assert_3d_integrity(d_low, "shallow_2x4")

    for prof in ("2x3 flat", "1x4 flat"):
        d_p = design_crate(JobSpec(48, 30, 10, opt_wall_frame=prof))
        _assert_3d_integrity(d_p, f"shallow_{prof}")
        if prof == "1x4 flat":
            assert d_p.geom.seam_prof == "1x6"


def test_rail_splice_keepout_around_panel_seams():
    cfg = ShopConfig.rev_af_defaults()
    cfg.scab_len_factor = 8.0
    cfg.splice_keep_out = 24.0
    cfg.splice_stagger = 24.0
    d = design_crate(JobSpec(210, 60, 72), cfg, StockCatalog.rev_af_defaults())
    _assert_3d_integrity(d, "spliced_210")
    seams = d.geom.side_u[1:-1]
    rail_joints = [pos for k, (pos, _) in d.splice_joints.items() if k.startswith("SideRail|")]
    assert rail_joints
    for pos in rail_joints:
        for sx in seams:
            assert abs(pos - sx) >= 6.0 - 1e-4, f"SideRail splice {pos} too close to seam {sx}"
    assert any("adds outer scab thickness outside frame OD" in w for w in d.splice_warnings)


def test_diagonal_and_open_frame_bay_angles():
    for name, job in [
        ("open_56", JobSpec(56.125, 31.125, 33, wall_material="(none)")),
        ("open_96", JobSpec(96, 48, 60, wall_material="(none)")),
        ("xl_diags", JobSpec(156, 48, 60, diagonal_bracing="Yes")),
    ]:
        d = design_crate(job)
        _assert_3d_integrity(d, name)
        angs = [
            math.degrees(math.atan2(abs(m.z2 - m.z1), abs(m.x2 - m.x1) if m.thick_axis == "Y" else abs(m.y2 - m.y1)))
            for m in d.members
            if m.group == "Diag"
        ]
        assert angs and min(angs) >= 32.0 - 0.1


def test_corner_seam_auto_stagger_and_slenderness_and_panel_notes():
    d_sq = design_crate(JobSpec(60, 60, 60))
    _assert_3d_integrity(d_sq, "square_60")
    assert not any("horizontal panel seams line up" in w for w in d_sq.geom.warnings)

    d_tall_flat = design_crate(JobSpec(60, 48, 96))
    assert any("Wall slenderness H/t" in w for w in d_tall_flat.geom.warnings)

    d_tall_edge = design_crate(JobSpec(60, 48, 96, opt_wall_frame="2x4 on edge"))
    assert not any("Wall slenderness H/t" in w for w in d_tall_edge.geom.warnings)

    side_notes = [p.note for p in d_tall_flat.panels if p.group == "PanelSide"]
    assert side_notes and all("(vertical)" in nt or "(horizontal)" in nt for nt in side_notes)
    osb = d_tall_flat.panel_nest.get("OSB 7/16")
    assert osb and osb.sheets_count > 0


def test_baseline_preserves_legacy_rev_af_behavior():
    cfg_base = ShopConfig.house_style_baseline()
    cat_base = StockCatalog.house_style_baseline()
    d = design_crate(JobSpec(60, 60, 60), cfg_base, cat_base, compute_efficiency=False)
    assert d.geom.studs_through is False
    assert d.geom.ledger_h == 0.0
    assert d.geom.end_corner_double is False


def test_zero_midrail_and_seam_vert_bearing_gaps_on_2x6_seams():
    # Regression for _snap_axis_to_cut_q skipping 2x6 seam members
    cfg_rt = replace(ShopConfig.rev_af_defaults(), wall_frame_style="rails_through")
    cases = [
        ("weird_rt", JobSpec(53.3, 29.7, 51.1, diagonal_bracing="Yes"), cfg_rt),
        ("std_stack_diag", JobSpec(56, 31, 33, stackable_lid="Yes", diagonal_bracing="Yes"), None),
        ("mega_240", JobSpec(240, 80, 84), None),
    ]
    for name, job, cfg in cases:
        d = design_crate(job, cfg or ShopConfig.rev_af_defaults(), StockCatalog.rev_af_defaults())
        g = d.geom
        _assert_3d_integrity(d, name)
        for j in range(g.n_rs - 1):
            bay_h = g.rs_z[j + 1] - (g.rs_z[j] + g.rs_f[j])
            assert abs(bay_h / g.cut_q - round(bay_h / g.cut_q)) < 1e-6, f"{name}: rs bay {bay_h}"
        if g.studs_through:
            for i in range(g.n_vs - 1):
                bay_w = g.vs_x[i + 1] - (g.vs_x[i] + g.vs_f[i])
                assert abs(bay_w / g.cut_q - round(bay_w / g.cut_q)) < 1e-6, f"{name}: vs bay {bay_w}"


def test_rule1_reports_per_wall_bays_and_shallow_diag_skip_and_hint():
    d_60 = design_crate(JobSpec(60, 48, 60))
    assert "walls side " in d_60.rules.cleats_det and " / end " in d_60.rules.cleats_det

    d_shallow_diag = design_crate(JobSpec(48, 36, 8, diagonal_bracing="Yes"))
    _assert_3d_integrity(d_shallow_diag, "shallow_48x36x8_diag")
    assert not any(m.group == "Diag" for m in d_shallow_diag.members)
    assert any("diagonal braces omitted" in w for w in d_shallow_diag.geom.warnings)

    d_fail = design_crate(JobSpec(36, 24, 6))
    assert d_fail.failed
    assert any("2x3 flat or 2x4 on edge" in f for f in d_fail.geom.fails)


def test_tall_36in_stud_cap_equalized_midrails_and_longlow():
    d_tall = design_crate(JobSpec(60, 48, 96))
    _assert_3d_integrity(d_tall, "tall_36in_cap")
    assert d_tall.geom.n_ve >= 3

    d_mega = design_crate(JobSpec(240, 80, 84))
    _assert_3d_integrity(d_mega, "mega_equalized")
    side_mid_lens = {round(m.cut_in, 4) for m in d_mega.members if m.key == "SideMidRail"}
    assert len(side_mid_lens) <= 2

    d_ll96 = design_crate(JobSpec(96, 48, 18))
    d_ll120 = design_crate(JobSpec(120, 48, 24))
    _assert_3d_integrity(d_ll96, "longlow_96")
    _assert_3d_integrity(d_ll120, "longlow_120")
    assert d_ll96.geom.n_vs <= d_ll120.geom.n_vs
    assert d_ll96.geom.n_vs == 3


def test_auto_wall_frame_option():
    d_tiny = design_crate(JobSpec(18, 18, 12, opt_wall_frame="Auto"))
    assert d_tiny.geom.frame_prof == "1x4"
    _assert_3d_integrity(d_tiny, "auto_tiny_1x4")

    d_shallow = design_crate(JobSpec(36, 24, 6, opt_wall_frame="Auto"))
    assert d_shallow.geom.frame_prof == "2x3"
    _assert_3d_integrity(d_shallow, "auto_shallow_2x3")

    d_std = design_crate(JobSpec(56, 31, 33, opt_wall_frame="Auto"))
    assert d_std.geom.frame_prof == "2x4"
    assert d_std.geom.seam_double is False
    _assert_3d_integrity(d_std, "auto_std_2x4")

    d_tall = design_crate(JobSpec(60, 48, 96, opt_wall_frame="Auto"))
    assert d_tall.geom.frame_prof == "2x4"
    assert d_tall.geom.seam_double is True
    assert not any("Wall slenderness H/t" in w for w in d_tall.geom.warnings)
    _assert_3d_integrity(d_tall, "auto_tall_2x4edge")
