"""Regression tests for the Shop Traveler tab (branding API security/limits, snapshot, print CSS, UI)."""
from __future__ import annotations

from pathlib import Path

from fastapi.testclient import TestClient

from crate_app.server import create_app

ROOT = Path(__file__).resolve().parent.parent


def test_branding_api_rejects_invalid_logo_urls_and_oversized_payloads(tmp_path: Path) -> None:
    client = TestClient(create_app(workspace_dir=tmp_path))

    # Reject javascript:, http:, and non-image data URLs
    assert client.post("/api/branding", json={"logo_data_url": "javascript:alert(1)"}).status_code == 422
    assert client.post("/api/branding", json={"logo_data_url": "https://example.com/logo.png"}).status_code == 422
    assert client.post("/api/branding", json={"logo_data_url": "data:text/html;base64,PGgxPkZha2U8L2gxPg=="}).status_code == 422

    # Reject > 5 MB encoded logo payload (> 7,000,000 chars)
    oversized = "data:image/png;base64," + ("A" * 7_000_050)
    assert client.post("/api/branding", json={"logo_data_url": oversized}).status_code == 422

    # Reject oversized text fields (> 500 chars)
    assert client.post("/api/branding", json={"company_name": "X" * 501}).status_code == 422
    assert client.post("/api/branding", json={"shop_contact": "Y" * 501}).status_code == 422
    assert client.post("/api/branding", json={"ispm15_stamp": "Z" * 501}).status_code == 422

    # Non-object payload
    assert client.post("/api/branding", json=["bad"]).status_code == 422


def test_branding_api_accepts_valid_png_svg_and_persists(tmp_path: Path) -> None:
    client = TestClient(create_app(workspace_dir=tmp_path))

    png_1px = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
    r1 = client.post(
        "/api/branding",
        json={
            "company_name": "Acme Crating",
            "shop_contact": "Plant 1",
            "ispm15_enabled": "true",
            "ispm15_stamp": "US-99999 HT DB",
            "logo_data_url": png_1px,
        },
    )
    assert r1.status_code == 200
    body = r1.json()
    assert body["company_name"] == "Acme Crating"
    assert body["ispm15_enabled"] is True
    assert body["logo_data_url"] == png_1px

    # Valid SVG data URL
    svg_url = "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciPjwvc3ZnPg=="
    r2 = client.post("/api/branding", json={"logo_data_url": svg_url})
    assert r2.status_code == 200
    assert r2.json()["logo_data_url"] == svg_url

    # Clear logo cleanly without clobbering company name
    r3 = client.post("/api/branding", json={"logo_data_url": ""})
    assert r3.status_code == 200
    assert r3.json()["logo_data_url"] == ""
    assert r3.json()["company_name"] == "Acme Crating"


def test_shop_traveler_frontend_and_print_css_fixes() -> None:
    html = (ROOT / "crate_app" / "static" / "index.html").read_text(encoding="utf-8")
    css = (ROOT / "crate_app" / "static" / "styles.css").read_text(encoding="utf-8")
    js = (ROOT / "crate_app" / "static" / "app.js").read_text(encoding="utf-8")
    viewer = (ROOT / "crate_app" / "static" / "viewer3d.js").read_text(encoding="utf-8")

    # Dedicated Print / Save PDF button inside Shop Traveler tab
    assert 'id="btn-print-traveler-tab"' in html

    # Print CSS: tables paginate cleanly, headers repeat, banner colors stay exact, single-col grid in print
    print_section = css.split("@media print", 1)[1]
    assert "table," not in print_section
    assert "display: table-header-group" in print_section
    assert "print-color-adjust: exact" in print_section
    assert ".traveler-grid { grid-template-columns: 1fr; }" in print_section
    assert ".traveler-table th.num, .traveler-table td.num" in css

    # 3D snapshot always re-renders before capture on light background
    assert "this.render();" in viewer.split("toDataURL()", 1)[1]
    assert "#f8fafc" in viewer.split("toDataURL()", 1)[1]

    # Traveler JS: local date, 4-dec panel dims, failure card, warnings box, beforeprint hook, 5 MB file guard
    assert "function localIsoDate()" in js
    assert "fmtNum(pn.w_in, 4)" in js
    assert "d.failed || d.t10_level === \"error\"" in js
    assert "traveler-warn-box" in js
    assert "Size / Spec" in js
    assert 'addEventListener("beforeprint"' in js
    assert "file.size > 5 * 1024 * 1024" in js
    assert "printShopTraveler" in js
