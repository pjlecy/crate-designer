"""Tests for optional stringers: (none) -- Deck directly on Skids."""
from __future__ import annotations

from crate_engine.cad import (
    build_cad_spec,
    extract_extrusion_profile,
    render_dxf_3d_text,
    render_rhino_3dm_bytes,
    render_step_text,
)
from crate_engine.catalog import OPTION_LISTS
from crate_engine.engine import design_crate
from crate_engine.models import JobSpec, ShopConfig, StockCatalog


def _body_bbox(body) -> tuple[float, float, float, float, float, float]:
    xs = [v[0] for v in body.vertices_in]
    ys = [v[1] for v in body.vertices_in]
    zs = [v[2] for v in body.vertices_in]
    return (min(xs), min(ys), min(zs), max(xs), max(ys), max(zs))


def _aabb_overlap_3d(a, b, tol: float = 0.02) -> bool:
    return (
        min(a[3], b[3]) - max(a[0], b[0]) > tol
        and min(a[4], b[4]) - max(a[1], b[1]) > tol
        and min(a[5], b[5]) - max(a[2], b[2]) > tol
    )


def test_lumber_deck_on_skids_closed_pallet_and_4way():
    assert "(none)" in OPTION_LISTS["opt_strprof"]

    base = design_crate(JobSpec(product_length_in=56.125, product_width_in=31.125, product_height_in=33.0))
    no_str = design_crate(
        JobSpec(
            product_length_in=56.125,
            product_width_in=31.125,
            product_height_in=33.0,
            opt_str_prof="(none)",
        )
    )
    assert not no_str.failed
    assert no_str.geom.no_stringers is True
    assert no_str.geom.n_str == 0
    assert no_str.geom.t_str == 0.0
    assert no_str.geom.h_side == no_str.geom.h_end
    assert abs((base.geom.od_h - no_str.geom.od_h) - 1.5) < 1e-4
    assert not any(m.group.lower() == "stringer" for m in no_str.members)

    decks = [m for m in no_str.members if m.group in ("Deck", "DeckFiller")]
    assert len(decks) >= 4
    for m in decks:
        # Deck boards must run along X across the Y-skids
        assert abs(m.x2 - m.x1) > abs(m.y2 - m.y1)
        assert m.sup == "SKID_DECK"

    # Zero 3D overlap between Deck/DeckFiller and Skids/Walls/Panels
    spec = build_cad_spec(no_str, sw_y_up=False)
    deck_bodies = [b for b in spec.bodies if b.group in ("Deck", "DeckFiller")]
    other_bodies = [b for b in spec.bodies if b.group not in ("Deck", "DeckFiller")]
    for db in deck_bodies:
        dbb = _body_bbox(db)
        assert abs(dbb[2] - no_str.geom.h_skid) < 1e-3
        for ob in other_bodies:
            if ob.group == db.group:
                continue
            assert not _aabb_overlap_3d(dbb, _body_bbox(ob)), f"Overlap between {db.member_id} and {ob.member_id}"

    # Every body extrudes cleanly & exports to Rhino / 3D DXF / STEP
    for b in spec.bodies:
        assert extract_extrusion_profile(b) is not None
    assert len(render_rhino_3dm_bytes(no_str)) > 512
    assert "3DFACE" in render_dxf_3d_text(no_str)
    assert "ISO-10303-21;" in render_step_text(no_str)

    # Flat pallet 4-way without stringers
    pallet = design_crate(
        JobSpec(
            product_length_in=60.0,
            product_width_in=40.0,
            product_height_in=0.0,
            opt_skid="4x4",
            opt_fork_entry="4-way",
            opt_str_prof="(none)",
            wall_material="(none)",
            lid_material="(none)",
        )
    )
    assert not pallet.failed and pallet.geom.pallet_only
    assert pallet.geom.n_str == 0
    assert pallet.geom.od_h == pallet.geom.h_skid + pallet.geom.t_deck


def test_plywood_deck_on_skids_seams_and_blocking():
    single = design_crate(
        JobSpec(
            product_length_in=48.0,
            product_width_in=40.0,
            product_height_in=30.0,
            opt_str_prof="(none)",
            opt_deck="Plywood 3/4 solid",
        )
    )
    assert not single.failed and single.geom.n_str == 0 and single.geom.deck_pieces == 1

    # Large multi-sheet plywood deck (120 x 60) with tight skid pitch so seams align onto skid centerlines
    cfg = ShopConfig.rev_af_defaults()
    cfg.p_skid_max = 16.0
    large = design_crate(
        JobSpec(
            product_length_in=120.0,
            product_width_in=60.0,
            product_height_in=36.0,
            opt_skid="4x4",
            opt_str_prof="(none)",
            opt_deck="Plywood 3/4 solid",
        ),
        config=cfg,
    )
    assert not large.failed
    assert large.geom.n_str == 0
    assert not large.geom.deck_over
    assert large.geom.deck_pieces >= 2

    skid_centers = [large.geom.skid_x[i] + large.geom.s_f / 2.0 for i in range(large.geom.n_skid)]
    for u_seam in large.geom.deck_u[1:-1]:
        assert any(abs(u_seam - sc) < 0.25 for sc in skid_centers), f"Plywood seam {u_seam} missed skid centers {skid_centers}"

    blocks = [m for m in large.members if m.group == "DeckBlock"]
    if large.geom.n_blk > 0:
        assert len(blocks) == large.geom.n_blk * (large.geom.n_skid - 1)


def test_no_stringers_load_sizing_splicing_and_narrow_skid_warning():
    # Load sizing with 1200 lb weight and no stringers
    ls_design = design_crate(
        JobSpec(
            product_length_in=72.0,
            product_width_in=40.0,
            product_height_in=36.0,
            product_weight_lb="1200",
            opt_skid="4x4",
            opt_str_prof="(none)",
        )
    )
    assert not ls_design.failed
    assert ls_design.geom.n_str == 0
    assert ls_design.strength_margin >= 1.0

    # Long 210" deck board along X splices directly over an interior skid centerline (stock max 192")
    cat = StockCatalog.rev_af_defaults()
    cfg = ShopConfig.rev_af_defaults()
    cfg.splice_keep_out = 12.0
    cfg.splice_stagger = 24.0
    long_crate = design_crate(
        JobSpec(
            product_length_in=210.0,
            product_width_in=40.0,
            product_height_in=36.0,
            opt_skid="4x4",
            opt_str_prof="(none)",
        ),
        config=cfg,
        catalog=cat,
    )
    assert not long_crate.failed and long_crate.geom.n_str == 0
    deck_rows = [r for r in long_crate.placement_rows if r.group == "Deck" and r.splice_id]
    assert len(deck_rows) >= 2, "Expected X-running 210 in deck boards to splice across skids"
    skid_centers = [long_crate.geom.skid_x[i] + long_crate.geom.s_f / 2.0 for i in range(long_crate.geom.n_skid)]
    first_pair_end_x = deck_rows[0].x2
    assert any(abs(first_pair_end_x - sc) < 0.25 for sc in skid_centers)

    # Narrow 2x6 on edge end skids (1.5") trigger warning under walled crate with no stringers
    narrow = design_crate(
        JobSpec(
            product_length_in=48.0,
            product_width_in=36.0,
            product_height_in=30.0,
            opt_skid="2x6 on edge",
            opt_str_prof="(none)",
        )
    )
    assert any("narrower than wall frame" in w.lower() for w in narrow.geom.warnings)
