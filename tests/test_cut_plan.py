"""Regression tests for the Cut Plan & Diagrams tab (1D/2D nesting, pricing, unplaced cuts, XLSX, and UI)."""
from __future__ import annotations

from pathlib import Path

import openpyxl
from fastapi.testclient import TestClient

from crate_app.server import create_app
from crate_engine.catalog import lumber_price, sheet_price
from crate_engine.engine import design_crate
from crate_engine.io_xlsx import export_xlsx
from crate_engine.models import (
    JobSpec,
    LumberStockItem,
    PanelBomLine,
    SheetStockItem,
    ShopConfig,
    StockCatalog,
)
from crate_engine.panel_nest import plan_panel_sheets
from crate_engine.stock_nest import board_used

ROOT = Path(__file__).resolve().parent.parent


def test_duplicate_lumber_stock_lengths_use_lowest_price() -> None:
    cat = StockCatalog.rev_af_defaults()
    # Add a cheaper 96" 2x4 supplier after the default $8.50 2x4x96 row
    cat.lumber.append(LumberStockItem("2x4", 96.0, active=True, supplier="LowCost", unit_cost=1.50))
    assert lumber_price("2x4", 96.0, cat) == 1.50

    design = design_crate(JobSpec(), ShopConfig.rev_af_defaults(), cat)
    res = design.lumber_nest["2x4"]
    assert res.boards
    # Cheapest 96" price ($1.50) must drive 2x4 selection and priced cost
    assert all(b.stock_len_in == 96.0 and b.unit_cost == 1.50 for b in res.boards)


def test_sheet_selection_respects_cost_when_efficiency_on_and_preserves_baseline() -> None:
    cat = StockCatalog.rev_af_defaults()
    cat.sheets = [
        SheetStockItem("OSB 7/16", 48.0, 96.0, active=True, unit_cost=20.0),
        SheetStockItem("OSB 7/16", 48.0, 120.0, active=True, unit_cost=100.0),
    ]
    # Add a cheaper duplicate 48x96 after expensive duplicate to confirm min() price wins
    cat.sheets.append(SheetStockItem("OSB 7/16", 48.0, 96.0, active=True, unit_cost=15.0))
    assert sheet_price("OSB 7/16", 48.0, 96.0, cat) == 15.0

    bom = [PanelBomLine(desc="Side wall", material="OSB 7/16", w_in=44.0, h_in=55.0, qty=4, note="")]

    eff_cfg = ShopConfig.rev_af_defaults()
    eff_res = plan_panel_sheets(bom, cat, eff_cfg, 0.125)["OSB 7/16"]
    # 4 x 48x96 @ $15 = $60 < 2 x 48x120 @ $100 = $200
    assert eff_res.pref_sheet == "48x96"
    assert eff_res.sheets_count == 4
    assert sum(sh.unit_cost or 0.0 for sh in eff_res.sheets) == 60.0

    base_cfg = ShopConfig.house_style_baseline()
    base_res = plan_panel_sheets(bom, cat, base_cfg, 0.125)["OSB 7/16"]
    # Baseline (efficiency_on=False) preserves sheet-count / area priority
    assert base_res.sheets_count == 2
    assert base_res.pref_sheet == "48x120"


def test_exceeds_cuts_and_unplaced_sheets_in_model_api_and_xlsx(tmp_path: Path) -> None:
    cat_short = StockCatalog.rev_af_defaults()
    cat_short.lumber = [
        LumberStockItem(r.profile, r.length_in, active=(r.length_in <= 96.0), unit_cost=r.unit_cost)
        for r in cat_short.lumber
    ]
    cat_short.sheets = [
        SheetStockItem(r.material, r.width_in, r.height_in, active=("osb" not in r.material.lower()), unit_cost=r.unit_cost)
        for r in cat_short.sheets
    ]
    cfg = ShopConfig.rev_af_defaults()
    cfg.scab_len_factor = 4.0
    cfg.splice_keep_out = 12.0
    cfg.splice_stagger = 24.0
    design = design_crate(
        JobSpec(product_length_in=120, product_width_in=40, product_height_in=36),
        cfg,
        cat_short,
    )
    assert any(res.exceeds_cuts for res in design.lumber_nest.values())
    osb_res = design.panel_nest["OSB 7/16"]
    assert osb_res.sheets == []
    assert len(osb_res.unplaced_cuts) >= 2

    xlsx_path = tmp_path / "cut_unplaced.xlsx"
    export_xlsx(design, xlsx_path)
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb["Cut Plan"]
    cut_rows = list(ws.iter_rows(values_only=True))
    types = [r[0] for r in cut_rows if r]
    assert "Lumber (Unplaced)" in types
    assert "Sheet (Unplaced)" in types

    app = create_app(workspace_dir=tmp_path)
    client = TestClient(app)
    resp = client.post(
        "/api/design",
        json={
            "job": {"product_length_in": 120, "product_width_in": 40, "product_height_in": 36},
            "config": {"scab_len_factor": 4.0, "splice_keep_out": 12.0, "splice_stagger": 24.0},
            "catalog": {
                "lumber": [
                    {"profile": r.profile, "length_in": r.length_in, "active": r.active, "unit_cost": r.unit_cost}
                    for r in cat_short.lumber
                ],
                "sheets": [
                    {"material": r.material, "width_in": r.width_in, "height_in": r.height_in, "active": r.active, "unit_cost": r.unit_cost}
                    for r in cat_short.sheets
                ],
            },
        },
    )
    assert resp.status_code == 200
    payload = resp.json()
    assert any(v["exceeds_cuts"] for v in payload["lumber_nest"].values())
    assert payload["panel_nest"]["OSB 7/16"]["unplaced_cuts"]


def test_nesting_invariants_zero_overlaps_and_kerf_spacing() -> None:
    cfg_sp = ShopConfig.rev_af_defaults()
    cfg_sp.scab_len_factor = 4.0
    cfg_sp.splice_keep_out = 12.0
    cfg_sp.splice_stagger = 24.0
    cfg_sp.gusset_thick = 0.75

    scenarios = [
        (JobSpec(kerf_in=0.0), ShopConfig.rev_af_defaults()),
        (JobSpec(kerf_in=0.5), ShopConfig.rev_af_defaults()),
        (JobSpec(product_length_in=84, product_width_in=42, product_height_in=48, product_weight_lb=5000, opt_skid="4x4", opt_fork_entry="4-way", diagonal_bracing="Yes"), ShopConfig.rev_af_defaults()),
        (JobSpec(opt_deck="Plywood 3/4 solid", diagonal_bracing="Yes"), ShopConfig.rev_af_defaults()),
        (JobSpec(product_length_in=210, product_width_in=40, product_height_in=36, product_weight_lb=4000), cfg_sp),
    ]

    for job, cfg in scenarios:
        kerf = max(0.0, float(job.kerf_in or 0.0))
        d = design_crate(job, cfg)
        assert not d.failed
        for prof, lres in d.lumber_nest.items():
            for brd in lres.boards:
                assert board_used(brd.cuts, kerf) <= brd.stock_len_in + 1e-4, f"{prof} overflow"
                assert brd.remnant_in >= -1e-4
        for mat, pres in d.panel_nest.items():
            for sh in pres.sheets:
                for i, c1 in enumerate(sh.cuts):
                    assert c1.x_in >= -1e-4 and c1.y_in >= -1e-4
                    assert c1.x_in + c1.w_in <= sh.sheet_w_in + 1e-3
                    assert c1.y_in + c1.h_in <= sh.sheet_h_in + 1e-3
                    for j in range(i + 1, len(sh.cuts)):
                        c2 = sh.cuts[j]
                        sep = max(
                            c2.x_in - (c1.x_in + c1.w_in),
                            c1.x_in - (c2.x_in + c2.w_in),
                            c2.y_in - (c1.y_in + c1.h_in),
                            c1.y_in - (c2.y_in + c2.h_in),
                        )
                        assert sep >= -1e-3, f"{mat} sheet overlap {sep}"
                        if kerf > 0:
                            assert sep >= kerf - 1e-3, f"{mat} kerf violation {sep} < {kerf}"


def test_cut_plan_frontend_wiring_and_bug_fixes() -> None:
    html = (ROOT / "crate_app" / "static" / "index.html").read_text(encoding="utf-8")
    css = (ROOT / "crate_app" / "static" / "styles.css").read_text(encoding="utf-8")
    diagrams = (ROOT / "crate_app" / "static" / "diagrams.js").read_text(encoding="utf-8")
    app_js = (ROOT / "crate_app" / "static" / "app.js").read_text(encoding="utf-8")

    assert 'id="cuts-group-boards"' in html
    assert 'id="btn-copy-cuts"' in html
    assert ".sheet-grid > .diag-summary" in css
    assert "grid-column: 1 / -1" in css

    # Verify waste_pct scaling (* 100), 4-decimal fmt(), unplaced handling, lock badge, grouping, and cut list
    assert "Number(res.waste_pct || 0) * 100" in diagrams
    assert "Math.round(num * 10000) / 10000" in diagrams
    assert "res.exceeds_cuts" in diagrams
    assert "res.unplaced_cuts" in diagrams
    assert "res.lock_relaxed" in diagrams
    assert "groupLumberBoards" in diagrams
    assert "sheet-cut-list" in diagrams
    assert "Strong axis" in diagrams

    # Verify app.js uses engine-resolved kerf and wires Copy Cut List + group toggle
    assert "d.job?.kerf_in" in app_js
    assert "cuts-group-boards" in app_js
    assert "btn-copy-cuts" in app_js
