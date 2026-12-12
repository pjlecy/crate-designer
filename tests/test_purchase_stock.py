"""Regression tests for the Purchase & Stock tab (unplaced tracking, stock API validation, subtotals, and UI)."""
from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

import openpyxl
from fastapi.testclient import TestClient

from crate_app.server import create_app
from crate_engine.engine import design_crate
from crate_engine.io_xlsx import export_xlsx
from crate_engine.models import (
    JobSpec,
    LumberStockItem,
    SheetStockItem,
    ShopConfig,
    StockCatalog,
)

ROOT = Path(__file__).resolve().parent.parent


def test_purchase_summary_reports_unplaced_lumber_and_sheets_and_warns_engine_and_xlsx(tmp_path: Path) -> None:
    cat = StockCatalog.rev_af_defaults()
    cat.lumber = [
        LumberStockItem(r.profile, r.length_in, active=(r.length_in <= 96.0), unit_cost=r.unit_cost)
        for r in cat.lumber
    ]
    cat.sheets = [
        SheetStockItem(r.material, r.width_in, r.height_in, active=("osb" not in r.material.lower()), unit_cost=r.unit_cost)
        for r in cat.sheets
    ]
    cfg = ShopConfig.rev_af_defaults()
    cfg.scab_len_factor = 4.0
    cfg.splice_keep_out = 12.0
    cfg.splice_stagger = 24.0

    design = design_crate(JobSpec(product_length_in=120, product_width_in=40, product_height_in=36), cfg, cat)
    assert design.purchase.unplaced_items
    assert any("2x6" in item for item in design.purchase.unplaced_items)
    assert any("OSB 7/16" in item for item in design.purchase.unplaced_items)
    assert "omits unplaced stock" in design.purchase.unplaced_note
    assert design.t10_level == "warn"
    assert design.purchase.unplaced_note in design.t10_message

    xlsx_path = tmp_path / "purchase_unplaced.xlsx"
    export_xlsx(design, xlsx_path)
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb["Purchase Summary"]
    texts = [str(cell) for row in ws.iter_rows(values_only=True) for cell in row if cell is not None]
    assert any("omits unplaced stock" in t for t in texts)


def test_stock_api_rejects_negative_cost_blank_profile_zero_dim_and_empty_catalog(tmp_path: Path) -> None:
    client = TestClient(create_app(workspace_dir=tmp_path))

    # Negative lumber unit_cost -> 422
    r1 = client.post(
        "/api/stock",
        json={
            "lumber": [{"profile": "2x4", "length_in": 96, "active": True, "unit_cost": -5.0}],
            "sheets": [{"material": "OSB 7/16", "width_in": 48, "height_in": 96, "active": True, "unit_cost": 28.0}],
        },
    )
    assert r1.status_code == 422

    # Negative sheet unit_cost -> 422
    r2 = client.post(
        "/api/stock",
        json={
            "lumber": [{"profile": "2x4", "length_in": 96, "active": True, "unit_cost": 8.5}],
            "sheets": [{"material": "OSB 7/16", "width_in": 48, "height_in": 96, "active": True, "unit_cost": -10.0}],
        },
    )
    assert r2.status_code == 422

    # Blank profile or zero length -> 422
    r3 = client.post(
        "/api/stock",
        json={
            "lumber": [{"profile": "", "length_in": 96, "active": True, "unit_cost": 8.5}],
            "sheets": [{"material": "OSB 7/16", "width_in": 48, "height_in": 96, "active": True, "unit_cost": 28.0}],
        },
    )
    assert r3.status_code == 422

    r4 = client.post(
        "/api/stock",
        json={
            "lumber": [{"profile": "2x4", "length_in": 0, "active": True, "unit_cost": 8.5}],
            "sheets": [{"material": "OSB 7/16", "width_in": 48, "height_in": 96, "active": True, "unit_cost": 28.0}],
        },
    )
    assert r4.status_code == 422

    # Zero sheet dimensions -> 422
    r5 = client.post(
        "/api/stock",
        json={
            "lumber": [{"profile": "2x4", "length_in": 96, "active": True, "unit_cost": 8.5}],
            "sheets": [{"material": "OSB 7/16", "width_in": 0, "height_in": 96, "active": True, "unit_cost": 28.0}],
        },
    )
    assert r5.status_code == 422

    # Completely empty catalog -> 422
    r6 = client.post("/api/stock", json={"lumber": [], "sheets": []})
    assert r6.status_code == 422


def test_stock_api_normalizes_zero_cost_to_tbd_and_preserves_sheet_supplier(tmp_path: Path) -> None:
    client = TestClient(create_app(workspace_dir=tmp_path))
    resp = client.post(
        "/api/stock",
        json={
            "lumber": [{"profile": "2x4", "length_in": 96, "active": True, "supplier": "MillA", "unit_cost": 0}],
            "sheets": [{"material": "OSB 7/16", "width_in": 48, "height_in": 96, "active": True, "supplier": "SheetYard", "unit_cost": 0.0}],
        },
    )
    assert resp.status_code == 200
    saved = resp.json()
    assert saved["lumber"][0]["unit_cost"] is None
    assert saved["sheets"][0]["unit_cost"] is None
    assert saved["sheets"][0]["supplier"] == "SheetYard"

    reloaded = client.get("/api/stock").json()
    assert reloaded["sheets"][0]["supplier"] == "SheetYard"


def test_purchase_summary_subtotals_and_tbd_parity() -> None:
    cat = StockCatalog.rev_af_defaults()
    for row in cat.lumber:
        if row.profile == "2x4":
            row.unit_cost = None
    design = design_crate(JobSpec(), ShopConfig.rev_af_defaults(), cat)
    p = design.purchase
    assert round(p.lumber_cost + p.sheet_cost, 2) == p.total_cost
    assert p.lumber_cost > 0  # 2x6 still priced
    assert p.sheet_cost > 0   # OSB still priced
    assert "2x4" in p.tbd_items
    assert "excludes 1 TBD item(s): 2x4" in p.tbd_exclusion_note


def test_purchase_stock_frontend_wiring() -> None:
    html = (ROOT / "crate_app" / "static" / "index.html").read_text(encoding="utf-8")
    css = (ROOT / "crate_app" / "static" / "styles.css").read_text(encoding="utf-8")
    js = (ROOT / "crate_app" / "static" / "app.js").read_text(encoding="utf-8")

    assert 'id="btn-copy-purchase"' in html
    assert 'id="purchase-warn"' in html
    assert 'id="stock-filter"' in html
    assert 'id="stock-filter-status"' in html
    assert 'class="stock-stack"' in html
    assert "<th>Supplier</th>" in html
    assert "hardware/fasteners from the BOM tab are excluded" in html

    assert ".stock-stack" in css
    assert ".stock-toolbar" in css

    assert "validateStockCatalog" in js
    assert "Number.isFinite" in js
    assert "window.confirm" in js
    assert "scheduleStockPreview" in js
    assert "applyStockFilter" in js
    assert "scrollIntoView" in js
    assert 'data-field="supplier"' in js
    assert "Lumber row ${idx + 1}" in js
    assert "Sheet row ${idx + 1}" in js


def test_frontend_js_modules_parse_cleanly() -> None:
    node = shutil.which("node")
    if not node:
        return
    for name in ("app.js", "diagrams.js", "viewer3d.js"):
        src = (ROOT / "crate_app" / "static" / name).read_text(encoding="utf-8")
        proc = subprocess.run(
            [node, "--input-type=module", "--check"],
            input=src,
            text=True,
            capture_output=True,
        )
        assert proc.returncode == 0, f"{name} failed ES-module check: {proc.stderr}"
        assert proc.stderr.strip() == ""
