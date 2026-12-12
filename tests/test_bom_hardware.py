"""Regression tests for the BOM & Hardware tab (backend mapping, fasteners, splices, exports, and UI wiring)."""
from __future__ import annotations

from pathlib import Path

import openpyxl
from fastapi.testclient import TestClient

from crate_app.server import create_app
from crate_engine.engine import design_crate
from crate_engine.io_export import job_to_dict
from crate_engine.io_xlsx import export_xlsx
from crate_engine.models import JobSpec, ShopConfig

ROOT = Path(__file__).resolve().parent.parent


def _spliced_config(
    *,
    fast_type: str = "8d nail",
    fast_spacing: float | None = 6.0,
    splice_fast_type: str = "3/8 in bolt",
    splice_fast_per_side: float | None = 4.0,
    gusset_thick: float | None = None,
) -> ShopConfig:
    cfg = ShopConfig.rev_af_defaults()
    cfg.scab_len_factor = 4.0
    cfg.splice_keep_out = 12.0
    cfg.splice_stagger = 24.0
    cfg.fast_type = fast_type
    cfg.fast_spacing = fast_spacing
    cfg.splice_fast_type = splice_fast_type
    cfg.splice_fast_per_side = splice_fast_per_side
    cfg.gusset_thick = gusset_thick
    return cfg


def test_diagonal_brace_bom_member_ids_match_3d() -> None:
    design = design_crate(
        JobSpec(product_length_in=48, product_width_in=48, product_height_in=48, diagonal_bracing="Yes"),
        ShopConfig.rev_af_defaults(),
    )
    diag_lines = [ln for ln in design.lumber_bom if "diagonal" in ln.desc.lower()]
    assert len(diag_lines) >= 2
    prows = {r.member_id: r for r in design.placement_rows}
    for ln in diag_lines:
        assert len(ln.member_ids) == ln.qty > 0
        for mid in ln.member_ids:
            assert mid in prows
            assert prows[mid].group == "Diag"


def test_seamed_panel_bom_member_ids_distinguish_dimensions() -> None:
    design = design_crate(
        JobSpec(
            product_length_in=84,
            product_width_in=42,
            product_height_in=48,
            product_weight_lb=5000,
            opt_fork_entry="4-way",
            diagonal_bracing="Yes",
        ),
        ShopConfig.rev_af_defaults(),
    )
    side_pieces = [pn for pn in design.panel_bom if pn.desc == "Side wall piece"]
    assert len(side_pieces) >= 2
    seen: set[str] = set()
    for pn in side_pieces:
        assert len(pn.member_ids) == pn.qty > 0
        assert not (seen & set(pn.member_ids))
        seen.update(pn.member_ids)


def test_spliced_lumber_member_ids_distinguish_pc1_pc2_and_ply() -> None:
    design = design_crate(
        JobSpec(
            product_length_in=210,
            product_width_in=65,
            product_height_in=54,
            product_weight_lb=8000,
            opt_skid="3x6 (2-ply 2x6)",
            diagonal_bracing="Yes",
            stackable_lid="Yes",
        ),
        _spliced_config(),
    )
    prows = {r.member_id: r for r in design.placement_rows}
    pc1_ids: set[str] = set()
    pc2_ids: set[str] = set()
    for ln in design.lumber_bom:
        if ln.base == "Splice scab":
            assert ln.member_ids == []
        else:
            assert len(ln.member_ids) == ln.qty > 0
            if "pc 1/2" in ln.desc:
                assert not (pc1_ids & set(ln.member_ids))
                pc1_ids.update(ln.member_ids)
                for mid in ln.member_ids:
                    assert "pc 1/2" in prows[mid].description
            elif "pc 2/2" in ln.desc:
                assert not (pc2_ids & set(ln.member_ids))
                pc2_ids.update(ln.member_ids)
                for mid in ln.member_ids:
                    assert "pc 2/2" in prows[mid].description
    assert not (pc1_ids & pc2_ids)

    # Undesigned splices point to underlying unsplit 3D members; splice gussets are BOM-only.
    undesigned = design_crate(
        JobSpec(product_length_in=210, product_width_in=40, product_height_in=36),
        ShopConfig.rev_af_defaults(),
    )
    und_lines = [ln for ln in undesigned.lumber_bom if ln.note == "splice not designed"]
    assert und_lines
    for ln in und_lines:
        assert len(ln.member_ids) > 0
        assert len(ln.member_ids) < ln.qty

    gusset_design = design_crate(
        JobSpec(product_length_in=210, product_width_in=40, product_height_in=36, product_weight_lb=4000),
        _spliced_config(gusset_thick=0.75),
    )
    gussets = [pn for pn in gusset_design.panel_bom if "gusset" in pn.desc.lower()]
    assert gussets
    for pn in gussets:
        assert pn.member_ids == []


def test_notch_rows_never_in_bom_member_ids() -> None:
    design = design_crate(
        JobSpec(
            product_length_in=84,
            product_width_in=42,
            product_height_in=48,
            product_weight_lb=5000,
            opt_skid="4x4",
            opt_fork_entry="4-way",
            diagonal_bracing="Yes",
        ),
        ShopConfig.rev_af_defaults(),
    )
    notch_ids = {r.member_id for r in design.placement_rows if r.group == "Notch"}
    assert notch_ids
    for ln in design.lumber_bom:
        assert not (notch_ids & set(ln.member_ids))
    for pn in design.panel_bom:
        assert not (notch_ids & set(pn.member_ids))


def test_plywood_deck_and_pallet_ply_deck_fasteners() -> None:
    cfg = ShopConfig.rev_af_defaults()
    cfg.fast_type = "8d nail"
    cfg.fast_spacing = 6.0

    lumber_deck = design_crate(JobSpec(), cfg)
    ply_deck = design_crate(JobSpec(opt_deck="Plywood 3/4 solid"), cfg)
    assert lumber_deck.hardware_bom[0].qty is not None
    assert ply_deck.hardware_bom[0].qty is not None
    assert "deck" in ply_deck.hardware_bom[0].item
    assert ply_deck.hardware_bom[0].qty > lumber_deck.hardware_bom[0].qty

    pallet_ply = design_crate(JobSpec(product_height_in=0, opt_deck="Plywood 3/4 solid"), cfg)
    assert len(pallet_ply.hardware_bom) == 1
    assert "(deck)" in pallet_ply.hardware_bom[0].item
    assert pallet_ply.hardware_bom[0].qty is not None and pallet_ply.hardware_bom[0].qty > 0

    ply_no_str = design_crate(JobSpec(product_height_in=0, opt_deck="Plywood 3/4 solid", opt_str_prof="(none)"), cfg)
    assert len(ply_no_str.hardware_bom) == 1
    assert ply_no_str.hardware_bom[0].qty == 3 * (6 + 1)

    non_stack = design_crate(JobSpec(product_length_in=96, product_width_in=48, product_height_in=60, stackable_lid="No"), cfg)
    stack = design_crate(
        JobSpec(product_length_in=96, product_width_in=48, product_height_in=60, product_weight_lb=2500, stackable_lid="Yes"),
        cfg,
    )
    assert stack.hardware_bom[0].qty is not None and non_stack.hardware_bom[0].qty is not None
    assert stack.hardware_bom[0].qty > non_stack.hardware_bom[0].qty


def test_splice_hardware_note_preserves_type_and_ledger_scab_note() -> None:
    blank_per_side = design_crate(
        JobSpec(product_length_in=210, product_width_in=40, product_height_in=36),
        _spliced_config(fast_type="", fast_spacing=None, splice_fast_type="3/8 in bolt", splice_fast_per_side=None),
    )
    sp_hw = [h for h in blank_per_side.hardware_bom if h.item.startswith("Splice fasteners")]
    assert len(sp_hw) == 1
    assert sp_hw[0].qty is None
    assert "3/8 in bolt" in sp_hw[0].note
    assert "Shop Standards" in sp_hw[0].note

    ledger_crate = design_crate(
        JobSpec(
            product_length_in=210,
            product_width_in=65,
            product_height_in=54,
            product_weight_lb=8000,
            opt_skid="3x6 (2-ply 2x6)",
            stackable_lid="Yes",
        ),
        _spliced_config(),
    )
    ledger_scabs = [ln for ln in ledger_crate.lumber_bom if "Lid joist bearing ledger" in ln.desc and ln.base == "Splice scab"]
    assert ledger_scabs
    for sc in ledger_scabs:
        assert "sheathing on the inner face" not in sc.note
        assert "single face" in sc.note


def test_no_legacy_excel_30_line_warning_or_truncation(tmp_path: Path) -> None:
    design = design_crate(
        JobSpec(
            product_length_in=210,
            product_width_in=65,
            product_height_in=54,
            product_weight_lb=8000,
            opt_skid="3x6 (2-ply 2x6)",
            diagonal_bracing="Yes",
            stackable_lid="Yes",
        ),
        _spliced_config(),
    )
    assert len(design.lumber_bom) > 30
    assert "holds 30" not in design.t10_message
    assert "AH55" not in design.t10_message
    assert "AH57" not in design.t10_message

    snap = job_to_dict(design)
    bom = snap["bom"]
    saved_l_descs = [k for k in bom if k.startswith("L") and k.endswith("_desc")]
    assert len(saved_l_descs) == len(design.lumber_bom)

    xlsx_path = tmp_path / "bom37.xlsx"
    export_xlsx(design, xlsx_path)
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb["BOM"]
    rows = list(ws.iter_rows(values_only=True))
    lum_xlsx = [r for r in rows if r and r[0] == "Lumber"]
    assert len(lum_xlsx) == len(design.lumber_bom)


def test_api_design_and_frontend_bom_wiring(tmp_path: Path) -> None:
    app = create_app(workspace_dir=tmp_path)
    client = TestClient(app)
    resp = client.post(
        "/api/design",
        json={
            "job": {"product_length_in": 48, "product_width_in": 48, "product_height_in": 48, "diagonal_bracing": "Yes"},
            "config": {"fast_type": "8d nail", "fast_spacing": 6.0},
        },
    )
    assert resp.status_code == 200
    data = resp.json()
    for ln in data["lumber_bom"]:
        assert isinstance(ln.get("member_ids"), list)
        assert len(ln["member_ids"]) == ln["qty"]
    for pn in data["panel_bom"]:
        assert isinstance(pn.get("member_ids"), list)
        assert len(pn["member_ids"]) == pn["qty"]
    assert len(data["hardware_bom"]) >= 1

    html = (ROOT / "crate_app" / "static" / "index.html").read_text(encoding="utf-8")
    js = (ROOT / "crate_app" / "static" / "app.js").read_text(encoding="utf-8")
    css = (ROOT / "crate_app" / "static" / "styles.css").read_text(encoding="utf-8")

    assert 'id="bom-summary"' in html
    assert 'id="bom-filter-status"' in html
    assert "<tfoot></tfoot>" in html
    assert "tr.bom-pickable:focus-visible" in css
    assert "tr.bom-empty-row" in css
    assert "highlightBomIn3D" in js
    assert "tr.bom-data-row" in js
    assert "tsvCell" in js
