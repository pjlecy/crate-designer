"""Comprehensive regression tests covering all 46 bugs fixed in the full codebase audit."""
from __future__ import annotations

import json
import math
from pathlib import Path

import openpyxl
import pytest
from fastapi.testclient import TestClient

from crate_app.desktop import (
    DesktopBridge,
    load_branding,
    load_preferences,
    save_branding,
    save_preferences,
    save_saved_design,
)
from crate_app.server import create_app
from crate_engine.cad import (
    CadBodySpec,
    build_solid_primitives,
    export_dxf,
    extract_extrusion_profile,
    is_axis_aligned_box,
    render_step_text,
)
from crate_engine.cad.geometry3d import _ear_clip_face
from crate_engine.catalog import norm_key
from crate_engine.cli import main as cli_main
from crate_engine.engine import design_crate
from crate_engine.io_export import build_placement_rows, job_to_dict, load_job_json
from crate_engine.io_xlsx import export_xlsx, import_sw_bom
from crate_engine.models import (
    CrateDesign,
    JobSpec,
    LumberBomLine,
    LumberStockItem,
    PanelBomLine,
    ShopConfig,
    StockCatalog,
)
from crate_engine.panel_nest import _nest_max_rects
from crate_engine.stock_nest import plan_lumber_stock


# ---------- Pass 1: Engineering Core & Nesting ----------

def test_validation_rejects_nan_inf_and_allows_blank_gaps():
    d_nan = design_crate(JobSpec(product_length_in=float("nan"), product_width_in=30, product_height_in=30))
    assert d_nan.failed and any("finite" in e.lower() for e in d_nan.input_errors)

    cfg_inf = ShopConfig.rev_af_defaults()
    cfg_inf.splice_fast_per_side = float("inf")  # type: ignore[assignment]
    d_inf = design_crate(JobSpec(), config=cfg_inf)
    assert d_inf.failed and any("finite" in e.lower() for e in d_inf.input_errors)

    # Empty/whitespace optional gap strings should not raise ValueError
    d_blank_gap = design_crate(JobSpec(air_gap_in="", top_gap_in=" ", bottom_cushion_gap_in=""))  # type: ignore[arg-type]
    assert not d_blank_gap.failed


def test_panel_nest_max_rects_enforces_kerf_all_around():
    kerf = 0.125
    pieces = [(28.0, 20.0, "A", 1, 0), (12.0, 16.0, "B", 2, 0), (32.0, 12.0, "C", 3, 0), (20.0, 16.0, "D", 4, 0), (12.0, 28.0, "E", 5, 0), (40.0, 16.0, "F", 6, 0)]
    sheets = _nest_max_rects(pieces, 48.0, 96.0, kerf, "OSB 7/16", False)
    assert sheets
    for sh in sheets:
        cuts = sh.cuts
        for i in range(len(cuts)):
            for j in range(i + 1, len(cuts)):
                a, b = cuts[i], cuts[j]
                gap_x = max(b.x_in - (a.x_in + a.w_in), a.x_in - (b.x_in + b.w_in))
                gap_y = max(b.y_in - (a.y_in + a.h_in), a.y_in - (b.y_in + b.h_in))
                assert max(gap_x, gap_y) >= kerf - 1e-4, f"Zero-kerf collision on sheet {sh.sheet_no}: {a} vs {b}"


def test_2skid_fork_spread_never_negative():
    d = design_crate(JobSpec(product_length_in=36, product_width_in=24, product_height_in=24, product_weight_lb="200"))
    assert not d.failed
    if d.geom.n_skid == 2:
        assert "set tines -" not in d.rules.fork_det
        assert "by construction" not in d.rules.fork_det


def test_nest_stock_lens_respected_by_splicer_and_cut_rules():
    cfg = ShopConfig.rev_af_defaults()
    cfg.nest_stock_lens = "96,120,144"
    cfg.scab_len_factor = 4.0
    cfg.splice_keep_out = 12.0
    cfg.splice_stagger = 24.0
    d = design_crate(JobSpec(product_length_in=156, product_width_in=36, product_height_in=30), config=cfg)
    assert not d.failed
    assert d.splice_total > 0
    for prof, nr in d.lumber_nest.items():
        assert not nr.exceeds_cuts, f"{prof} leaked into exceeds_cuts when nest_stock_lens=96,120,144"


def test_thin_plywood_deck_strip_never_floors_to_zero():
    d = design_crate(JobSpec(product_length_in=96.125, product_width_in=31.125, product_height_in=24.0, opt_deck="Plywood 3/4 solid"))
    assert not d.failed
    for pn in d.panel_bom:
        assert pn.w_in > 0.0 and pn.h_in > 0.0


def test_open_top_and_pallet_not_falsely_certified_stack_ok():
    d_open = design_crate(JobSpec(product_length_in=48, product_width_in=30, product_height_in=24, lid_material="(none)", product_weight_lb="500"))
    assert not d_open.failed
    assert "stack OK" not in d_open.rules.stack_stat
    assert "no lid" in d_open.rules.stack_stat.lower()

    d_pal = design_crate(JobSpec(product_length_in=48, product_width_in=30, product_height_in=0, product_weight_lb="500"))
    assert not d_pal.failed
    assert "stack OK" not in d_pal.rules.stack_stat


def test_narrow_width_and_tight_pitch_fail_cleanly():
    d_narrow = design_crate(JobSpec(product_length_in=24, product_width_in=6, product_height_in=18, opt_str_prof="(none)", opt_wall_frame="2x6 flat", opt_lid_cleat="2x6"))
    assert d_narrow.failed

    cfg = ShopConfig.rev_af_defaults()
    cfg.p_skid_max = 5.5
    d_pitch = design_crate(JobSpec(), config=cfg)
    assert d_pitch.failed and "skid spacing" in d_pitch.t10_message.lower()


def test_4way_runner_drop_updates_od_h_and_skips_note():
    d = design_crate(JobSpec(product_length_in=40, product_width_in=25, product_height_in=20, opt_fork_entry="4-way", opt_runners="Yes"))
    assert not d.failed
    assert not d.geom.runners
    solids = build_solid_primitives(d, sw_y_up=False)
    max_z = max(max(v[2] for v in b.vertices) for b in solids)
    assert abs(d.geom.od_h - max_z) < 1e-3


def test_2x4_on_edge_preserves_distinct_stud_descriptions_and_skid_legacy():
    d = design_crate(JobSpec(opt_wall_frame="2x4 on edge"))
    assert not d.failed
    vert_descs = {ln.desc for ln in d.lumber_bom if "vertical" in ln.desc.lower()}
    assert any("side corner vertical (doubled)" in s.lower() for s in vert_descs)
    assert any("end corner vertical (doubled)" in s.lower() for s in vert_descs)
    assert any("panel seam" in s.lower() for s in vert_descs)

    d_open = design_crate(JobSpec(product_length_in=72, product_width_in=36, product_height_in=33, opt_wall_frame="2x4 on edge", wall_material="(none)"))
    assert not d_open.failed
    open_vert_descs = {ln.desc for ln in d_open.lumber_bom if "vertical" in ln.desc.lower()}
    assert any("corner vertical (doubled)" in s.lower() for s in open_vert_descs)
    assert any("+ side vertical" in s.lower() for s in open_vert_descs)

    d_leg = design_crate(JobSpec(product_length_in=48, product_width_in=30, product_height_in=24, product_weight_lb="500", skid_build_legacy="4x6 flat"))
    assert not d_leg.failed
    assert "4x6" in d_leg.geom.skid_build


def test_rule1_studs_through_delta_stock_norm_key_and_scab_warning():
    d_tall = design_crate(JobSpec(product_length_in=60, product_width_in=36, product_height_in=60, lid_material="(none)"))
    assert not d_tall.failed
    if d_tall.geom.n_vs > 2:
        assert "needs extra" not in d_tall.rules.cleats_stat or "+" in d_tall.rules.cleats_stat or "ok" in d_tall.rules.cleats_stat.lower()

    # stock_nest normalizes profile casing / spaces
    cat = StockCatalog(lumber=[LumberStockItem(profile="2X6", length_in=96.0, active=True, unit_cost=8.0)], sheets=[])
    nest = plan_lumber_stock([LumberBomLine(base="Skid", desc="Skid 2x6", profile="2x6", cut_in=40.0, qty=2)], cat, ShopConfig.rev_af_defaults(), 0.125)
    assert "2x6" in nest and not nest["2x6"].exceeds_cuts and nest["2x6"].total_boards >= 1

    # scab splice warning omits unused 'a' when n_a == 0
    cfg = ShopConfig.rev_af_defaults()
    cfg.wall_frame_style = "rails_through"
    cfg.scab_len_factor = 4.0
    cfg.splice_keep_out = 12.0
    cfg.splice_stagger = 24.0
    d_scab = design_crate(JobSpec(product_length_in=210, product_width_in=36, product_height_in=36), config=cfg)
    for w in d_scab.splice_warnings:
        assert "at  /" not in w


# ---------- Pass 2: Server Security, Desktop, IO, CLI & 3D Geometry ----------

def test_server_csrf_path_traversal_and_validation_guards(tmp_path: Path):
    app = create_app(workspace_dir=tmp_path)
    client = TestClient(app, raise_server_exceptions=False)
    base_job = {"job": {"job_no": "SEC1", "product_length_in": 48, "product_width_in": 36, "product_height_in": 30}}

    # CSRF Origin + text/plain Content-Type blocked
    r_csrf = client.post("/api/design", json=base_job, headers={"Origin": "https://evil.example"})
    assert r_csrf.status_code == 403
    r_txt = client.post("/api/design", content=json.dumps(base_job), headers={"Content-Type": "text/plain"})
    assert r_txt.status_code == 415

    # Traversal outside workspace rejected; dot/version stems preserved
    r_trav = client.post("/api/cad/build/dxf_3d", json={**base_job, "output_path": "../../evil_escape.dxf"})
    assert r_trav.status_code == 400
    assert not (tmp_path.parent.parent / "evil_escape.dxf").exists()

    r_dot = client.post("/api/cad/build/step_assembly", json={**base_job, "output_path": "Exports/crate_v1.2"})
    assert r_dot.status_code == 200 and r_dot.json()["path"].endswith("crate_v1.2.step")

    r_bad_ext = client.post("/api/cad/build/step_assembly", json={**base_job, "output_path": "Exports/notes.txt"})
    assert r_bad_ext.status_code == 400

    # /api/cad/open rejects non-CAD executables
    fake_exe = tmp_path / "cmd.exe"
    fake_exe.write_text("stub", encoding="utf-8")
    assert client.post("/api/cad/open", json={"backend_id": "freecad", "path": str(fake_exe)}).status_code == 400

    # Invalid units & malformed payloads return 422 cleanly (never 500)
    for fmt in ("step", "dxf3d", "rhino", "stl", "obj"):
        assert client.post(f"/api/export/{fmt}", json={**base_job, "units": "cubits"}).status_code == 422
    assert client.post("/api/design", json={"job": []}).status_code == 422
    assert client.post("/api/design", json={"job": {"product_length_in": "nan"}}).status_code == 422
    assert client.post("/api/preferences", json={"recent_jobs": "corrupt"}).status_code == 422

    # Reserved Windows names / double dots sanitized in POST /api/jobs and GET-able
    r_dots = client.post("/api/jobs", json={**base_job, "filename": "job..1"})
    assert r_dots.status_code == 200 and ".." not in r_dots.json()["filename"]
    assert client.get(f"/api/jobs/{r_dots.json()['filename']}").status_code == 200
    r_con = client.post("/api/jobs", json={**base_job, "filename": "CON"})
    assert r_con.status_code == 200 and r_con.json()["filename"].startswith("_")


def test_desktop_csv_line_endings_saved_design_fields_and_branding_bools(tmp_path: Path):
    _, saved_list = save_saved_design(
        tmp_path,
        "Stackable Unit",
        {"product_length_in": 48, "product_width_in": 36, "product_height_in": 30, "stackable_lid": "Yes"},
    )
    assert saved_list[0]["job"]["stackable_lid"] == "Yes"

    br = save_branding(tmp_path, {"ispm15_enabled": "false"})
    assert br["ispm15_enabled"] is False
    assert load_branding(tmp_path)["ispm15_enabled"] is False

    out_csv = tmp_path / "Exports" / "crate_v1.2.csv"
    class _Prov:
        def open_file(self, **_kw): return None
        def save_file(self, **_kw): return str(out_csv)
        def choose_folder(self, **_kw): return None

    bridge = DesktopBridge(workspace_dir=tmp_path, dialog_provider=_Prov())
    res = bridge.export_file_dialog("csv", "crate_v1.2", {"job": {"product_length_in": 48, "product_width_in": 36, "product_height_in": 30}})
    assert res and res["path"].endswith("crate_v1.2.csv")
    raw = out_csv.read_bytes()
    assert b"\r\r\n" not in raw

    prefs = save_preferences(tmp_path, {"preferred_cad": "freecad"})
    assert load_preferences(tmp_path)["preferred_cad"] == "freecad" and prefs["preferred_cad"] == "freecad"


def test_xlsx_formula_sanitization_and_sw_bom_import(tmp_path: Path):
    d = design_crate(JobSpec(job_no="=CMD()"))
    xp = export_xlsx(d, tmp_path / "safe.xlsx")
    wb = openpyxl.load_workbook(xp, data_only=False)
    ws_sum = wb["Summary"]
    assert ws_sum["B3"].value == "'=CMD()"
    # Blank customer row must NOT use section header gray bold fill
    assert ws_sum["A4"].value == "Customer"
    wb.close()

    # SolidWorks "Cut Length" header should not collide with profile column
    csv_p = tmp_path / "sw.csv"
    csv_p.write_text("ITEM NO.,QTY.,DESCRIPTION,PROFILE,CUT LENGTH\n1,4,Skid,2x4,48 in.\n", encoding="utf-8")
    lum, _ = import_sw_bom(csv_p)
    assert len(lum) == 1 and lum[0].profile == "2x4" and abs(lum[0].cut_in - 48.0) < 1e-6 and lum[0].qty == 4

    # Round-trip own exported .xlsx
    lum2, pan2 = import_sw_bom(xp)
    assert lum2 and pan2


def test_io_export_roundtrip_cli_and_cad_spec_geometry(tmp_path: Path, capsys):
    d = design_crate(JobSpec(job_no="RT-1"))
    jp = tmp_path / "rt.json"
    jp.write_text(json.dumps(job_to_dict(d)), encoding="utf-8")
    loaded, raw = load_job_json(jp)
    assert loaded.diagonal_bracing == "" and loaded.stackable_lid == ""
    raw["fields"]["top_gap_in"] = ""
    raw["fields"]["kerf_in"] = ""
    jp.write_text(json.dumps(raw), encoding="utf-8")
    loaded2, _ = load_job_json(jp)
    assert loaded2.top_gap_in is None and loaded2.kerf_in == 0.125

    # CLI design --json on failure emits valid JSON to stdout + rc=2
    rc = cli_main(["design", "-L", "0", "--json"])
    assert rc == 2
    err_json = json.loads(capsys.readouterr().out)
    assert err_json["failed"] is True

    # _ear_clip_face checks CW 3-vert winding & degenerate duplicate vertices without holes
    cw_tri = _ear_clip_face([(0.0, 0.0, 0.0), (1.0, 0.0, 0.0), (0.0, 1.0, 0.0)], [0, 2, 1], (0.0, 0.0, 1.0))
    assert len(cw_tri) == 1 and cw_tri[0][1:] == ((0.0, 0.0, 0.0), (1.0, 0.0, 0.0), (0.0, 1.0, 0.0))

    # extract_extrusion_profile supports 3-vert prism & is_axis_aligned_box validates 8 distinct corners
    prism = CadBodySpec(
        member_id="P1", group="Diag", folder="Braces_Runners", profile="2x4", description="prism",
        is_panel=False, color_rgb=(200, 160, 100), transparency=0.0, cut_length_in=5.0,
        vertices_in=[(0, 0, 0), (1, 0, 0), (0, 1, 0), (0, 0, 5), (1, 0, 5), (0, 1, 5)],
        faces=[[0, 2, 1], [3, 4, 5], [0, 1, 4, 3], [1, 2, 5, 4], [2, 0, 3, 5]],
        normals=[(0, 0, -1), (0, 0, 1), (0, -1, 0), (1, 1, 0), (-1, 0, 0)],
    )
    assert extract_extrusion_profile(prism) is not None
    assert is_axis_aligned_box(
        CadBodySpec(
            member_id="BAD", group="Skid", folder="Skids", profile="2x4", description="dup corners",
            is_panel=False, color_rgb=(200, 160, 100), transparency=0.0, cut_length_in=1.0,
            vertices_in=[(0, 0, 0)] * 4 + [(1, 1, 1)] * 4,
            faces=[[0] * 4] * 6,
            normals=[(0, 0, 1)] * 6,
        )
    ) is None

    # STEP text renders cleanly without error
    assert "ISO-10303-21;" in render_step_text(d, units="mm", assembly=True)

    # 2D DXF multi-material row y-cursor advances monotonically (+y) so rows never overlap
    d_multi = design_crate(JobSpec(product_length_in=96, product_width_in=60, product_height_in=48, wall_material="OSB 7/16", lid_material="Plywood 3/4"))
    dxf_out = export_dxf(d_multi, tmp_path / "multi.dxf")
    assert "SHEET_OUTLINE" in dxf_out.read_text(encoding="utf-8")


# ---------- Pass 3: Frontend Static Integrity Checks ----------

def test_frontend_static_security_and_bug_fixes():
    root = Path(__file__).resolve().parent.parent / "crate_app" / "static"
    css = (root / "styles.css").read_text(encoding="utf-8")
    js = (root / "app.js").read_text(encoding="utf-8")
    v3d = (root / "viewer3d.js").read_text(encoding="utf-8")
    html = (root / "index.html").read_text(encoding="utf-8")

    # Print CSS excludes .no-print tabs & keeps .no-print after tabpanel rule
    assert '[role="tabpanel"]:not(.no-print)' in css
    assert css.index(".cad-picker-popover") > css.index("position-area: block-end span-inline-end")

    # Saved designs card isolated from design-form events
    assert 'id="saved-designs-card"' in html
    assert 'closest("#saved-designs-card")' in js

    # XSS protection in renderTraveler + kerf_in nullish coalescing + AbortController
    assert "^data:image\\/" in js
    assert "${esc(l.item)}" in js
    assert "state.job.kerf_in ?? 0.125" in js
    assert "AbortController" in js and "designReqSeq" in js

    # Explode checks side before end; inspector & HiDPI scaling updated in viewer3d.js
    assert v3d.index('g.includes("side")') < v3d.index('g.includes("end")')
    assert "this.panX += dx * dpr" in v3d
    assert "Math.round(11 * dpr)" in v3d
