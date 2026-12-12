"""FastAPI integration tests for Crate Designer Studio API & static assets."""
from __future__ import annotations

import io
import zipfile
from pathlib import Path

from fastapi.testclient import TestClient

from crate_app.server import create_app


def test_app_endpoints_and_exports(tmp_path: Path):
    app = create_app(workspace_dir=tmp_path)
    client = TestClient(app)

    # Static HTML & offline assets (Zero CDN check)
    r_idx = client.get("/")
    assert r_idx.status_code == 200
    assert '<meta name="color-scheme" content="light dark">' in r_idx.text
    assert "<dialog" in r_idx.text
    for marker in (
        'id="sw-dialog"',
        'id="fc-dialog"',
        'id="recent-drawer"',
        'id="saved-designs-grid"',
        'id="btn-save-design-toggle"',
        "ispm15",
        'data-layer="skids"',
    ):
        assert marker in r_idx.text
    assert "cdn." not in r_idx.text.lower() and "unpkg.com" not in r_idx.text.lower()

    for asset in ("/static/styles.css", "/static/app.js", "/static/viewer3d.js", "/static/diagrams.js"):
        ra = client.get(asset)
        assert ra.status_code == 200 and len(ra.text) > 100

    # Defaults
    r_def = client.get("/api/defaults")
    assert r_def.status_code == 200
    defs = r_def.json()
    assert "opt_skid" in defs["option_lists"]
    assert defs["job"]["product_length_in"] == 56.125

    # Design REF_A + 4-way notch + invalid input
    r_des = client.post("/api/design", json={"job": defs["job"]})
    assert r_des.status_code == 200
    des = r_des.json()
    non_notch_cnt = len([r for r in des["placement_rows"] if r["group"].lower() != "notch"])
    assert not des["failed"] and len(des["viewer_bodies"]) == non_notch_cnt and non_notch_cnt > 40

    r_4way = client.post(
        "/api/design",
        json={"job": {"product_length_in": 84, "product_width_in": 42, "product_height_in": 48, "opt_skid": "4x4", "opt_fork_entry": "4-way"}},
    )
    assert r_4way.status_code == 200
    skids = [b for b in r_4way.json()["viewer_bodies"] if b["group"].lower() == "skid"]
    assert skids and len(skids[0]["faces"]) == 14

    r_bad = client.post("/api/design", json={"job": {"product_length_in": 0, "product_width_in": 30, "product_height_in": 30}})
    assert r_bad.status_code == 200 and r_bad.json()["failed"]

    # Jobs round-trip + traversal protection
    r_save = client.post("/api/jobs", json={"filename": "sample_pump.json", "job": defs["job"]})
    assert r_save.status_code == 200 and r_save.json()["filename"] == "sample_pump.json"
    r_list = client.get("/api/jobs")
    assert r_list.status_code == 200 and any(j["filename"] == "sample_pump.json" for j in r_list.json()["jobs"])
    r_get = client.get("/api/jobs/sample_pump.json")
    assert r_get.status_code == 200 and r_get.json()["job"]["product_length_in"] == 56.125
    assert client.get("/api/jobs/..%2Fsecret.json").status_code in (400, 404)
    assert client.get("/api/jobs/..secret.json").status_code == 400

    # Stock catalog override + cost effect + reset
    base_cost = des["purchase"]["total_cost"]
    cat = client.get("/api/stock").json()
    for row in cat["lumber"]:
        if row["unit_cost"]:
            row["unit_cost"] *= 2.0
    assert client.post("/api/stock", json=cat).status_code == 200
    r_des2 = client.post("/api/design", json={"job": defs["job"]})
    assert r_des2.json()["purchase"]["total_cost"] > base_cost
    assert client.post("/api/stock/reset").status_code == 200

    # Export endpoints
    for fmt, marker in [
        ("csv", b"MemberID,Group,ProfileKey"),
        ("step", b"ISO-10303-21;"),
        ("dxf", b"SHEET_OUTLINE"),
        ("xlsx", b"PK\x03\x04"),
    ]:
        rexp = client.post(f"/api/export/{fmt}", json={"job": defs["job"]})
        assert rexp.status_code == 200 and marker in rexp.content

    r_stl = client.post("/api/export/stl", json={"job": defs["job"]})
    assert r_stl.status_code == 200 and len(r_stl.content) > 84

    r_obj = client.post("/api/export/obj", json={"job": defs["job"]})
    assert r_obj.status_code == 200
    with zipfile.ZipFile(io.BytesIO(r_obj.content)) as zf:
        names = zf.namelist()
        assert any(n.endswith(".obj") for n in names) and any(n.endswith(".mtl") for n in names)

    # Branding & Preferences persistence
    r_br = client.post(
        "/api/branding",
        json={"company_name": "TimberCraft", "ispm15_enabled": True, "ispm15_stamp": "US-5555 HT"},
    )
    assert r_br.status_code == 200
    assert client.get("/api/branding").json()["ispm15_stamp"] == "US-5555 HT"

    r_pref = client.post("/api/preferences", json={"drawing_template": "C:/templates/crate.drwdot", "sw_visible": False})
    assert r_pref.status_code == 200
    assert client.get("/api/preferences").json()["drawing_template"] == "C:/templates/crate.drwdot"

    # Stock add/delete row CRUD persistence
    cat_add = client.get("/api/stock").json()
    orig_len = len(cat_add["lumber"])
    cat_add["lumber"].append({"profile": "2x10", "length_in": 120, "active": True, "supplier": "YardA", "notes": "", "unit_cost": 18.5, "grade": "#2"})
    saved_cat = client.post("/api/stock", json=cat_add).json()
    assert len(saved_cat["lumber"]) == orig_len + 1
    saved_cat["lumber"].pop()
    assert len(client.post("/api/stock", json=saved_cat).json()["lumber"]) == orig_len

    # Bug 1 regression: live /api/workspace switch isolates jobs/branding/stock
    alt_ws = tmp_path / "alt_ws"
    r_ws = client.post("/api/workspace", json={"workspace_dir": str(alt_ws)})
    assert r_ws.status_code == 200
    assert r_ws.json()["workspace_dir"] == str(alt_ws.resolve())
    assert client.get("/api/jobs").json()["jobs"] == []

    # Bug 3 regression: malformed numbers / invalid JSON / string "false" boolean return 422 cleanly
    assert client.post("/api/design", json={"job": {"product_length_in": "abc", "product_width_in": 30, "product_height_in": 30}}).status_code == 422
    assert client.post("/api/design", json={"job": {"product_length_in": 40, "product_width_in": 30, "product_height_in": 30}, "config": {"p_skid_max": "xyz"}}).status_code == 422
    assert client.post("/api/design", content=b"{bad", headers={"content-type": "application/json"}).status_code == 422
    r_str_false = client.post("/api/design", json={"job": {"product_length_in": 40, "product_width_in": 30, "product_height_in": 30, "allow_lay_down": "false"}, "config": {"lid_short_span_only": "false"}})
    assert r_str_false.status_code == 200 and r_str_false.json()["job"]["allow_lay_down"] is False and r_str_false.json()["config"]["lid_short_span_only"] is False

    # Saved Crate Designs CRUD + persistence across app reloads
    assert client.get("/api/saved-designs").json()["designs"] == []
    assert client.post("/api/saved-designs", json={"name": "   ", "job": defs["job"]}).status_code == 422

    r_sd1 = client.post(
        "/api/saved-designs",
        json={
            "name": "Heavy Pump 84x42",
            "job": {
                "product": "Turbine Pump",
                "product_length_in": 84,
                "product_width_in": 42,
                "product_height_in": 48,
                "opt_fork_entry": "4-way",
                "wall_material": "Plywood 1/2",
            },
        },
    )
    assert r_sd1.status_code == 200
    sd_entry = r_sd1.json()["design"]
    assert sd_entry["dims"] == "84x42x48"
    assert "4-way" in sd_entry["summary"]

    # Case-insensitive overwrite keeps id and updates fields
    r_sd_upd = client.post(
        "/api/saved-designs",
        json={
            "name": "heavy pump 84x42",
            "job": {
                "product": "Turbine Pump v2",
                "product_length_in": 86,
                "product_width_in": 42,
                "product_height_in": 48,
                "wall_material": "(none)",
            },
        },
    )
    assert r_sd_upd.status_code == 200
    assert r_sd_upd.json()["design"]["id"] == sd_entry["id"]
    assert r_sd_upd.json()["design"]["dims"] == "86x42x48"
    assert len(r_sd_upd.json()["designs"]) == 1

    # Persists in a fresh TestClient for same workspace
    client_reload = TestClient(create_app(workspace_dir=alt_ws))
    assert len(client_reload.get("/api/defaults").json()["saved_designs"]) == 1

    # Delete saved design & verify 404 on unknown id
    assert client.delete(f"/api/saved-designs/{sd_entry['id']}").status_code == 200
    assert client.get("/api/saved-designs").json()["designs"] == []
    assert client.delete("/api/saved-designs/missing").status_code == 404
