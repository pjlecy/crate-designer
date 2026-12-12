"""Tests for FreeCAD auto-builder, CLI export-freecad, API route, and live FreeCAD 1.1 build."""
from __future__ import annotations

import json
import os
import subprocess
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from crate_app.server import create_app
from crate_engine import JobSpec, design_crate
from crate_engine.cad import export_freecad, find_freecad_cmd
from crate_engine.cli import main as cli_main


def test_freecad_builder_mock_runner(tmp_path: Path):
    d = design_crate(
        JobSpec(
            job_no="FC-101",
            customer="Demo",
            product="Motor",
            product_length_in=84,
            product_width_in=42,
            product_height_in=48,
            opt_skid="4x4",
            opt_fork_entry="4-way",
            diagonal_bracing="Yes",
        )
    )
    out_fc = tmp_path / "crate.FCStd"
    seen: list[list[str]] = []

    expected_bodies = len([r for r in d.placement_rows if r.group.lower() != "notch"])
    assert expected_bodies > 80

    def fake_runner(argv: list[str]) -> tuple[int, str, str]:
        seen.append(argv)
        payload = json.loads(Path(argv[2]).read_text(encoding="utf-8"))
        assert len(payload["bodies"]) == expected_bodies
        assert payload["options"]["create_groups"] is True
        assert payload["options"]["include_bom_sheet"] is True
        assert payload["options"]["include_drawing"] is True
        Path(argv[3]).write_bytes(b"PK\x03\x04mock-fcstd")
        res = {
            "ok": True,
            "status": "OK",
            "freecad_version": "1.1.2",
            "fcstd_path": argv[3],
            "built_count": len(payload["bodies"]),
            "failed_count": 0,
            "bom_sheet_created": True,
            "drawing_created": True,
            "warnings": [],
            "errors": [],
        }
        return 0, f"FREECAD_RESULT:{json.dumps(res)}\n", ""

    res = export_freecad(d, output_path=out_fc, runner=fake_runner)
    assert res.ok and res.status == "OK"
    assert res.built_count == expected_bodies
    assert res.bom_sheet_created and res.drawing_created
    assert out_fc.is_file()
    assert seen and seen[0][1].endswith("_freecad_worker.py")


def test_freecad_builder_missing_binary_graceful(tmp_path: Path, monkeypatch):
    monkeypatch.setattr("crate_engine.cad.freecad_builder.find_freecad_cmd", lambda: None)
    d = design_crate(JobSpec())
    res = export_freecad(d, output_path=tmp_path / "none.FCStd")
    assert not res.ok and res.status == "FAILED"
    assert "not found" in res.errors[0].lower()


def test_cli_and_api_export_freecad_mocked(tmp_path: Path, monkeypatch, capsys):
    def fake_export(design, output_path=None, **_kwargs):
        from crate_engine.cad.freecad_builder import FreeCADResult

        p = Path(output_path)
        p.write_bytes(b"mock-fcstd")
        return FreeCADResult(
            ok=True,
            status="OK",
            freecad_version="1.1.2",
            fcstd_path=str(p),
            built_count=57,
            bom_sheet_created=True,
            drawing_created=True,
        )

    monkeypatch.setattr("crate_engine.cli.export_freecad", fake_export)
    rc = cli_main(["export-freecad", "-L", "56.125", "-W", "31.125", "-H", "33", "--out", str(tmp_path / "cli.FCStd")])
    assert rc == 0
    out_json = json.loads(capsys.readouterr().out)
    assert out_json["ok"] and out_json["built_count"] == 57

    monkeypatch.setattr("crate_app.server.export_freecad", fake_export)
    app = create_app(workspace_dir=tmp_path)
    client = TestClient(app)
    r = client.post("/api/export/freecad", json={"job": {"product_length_in": 56.125, "product_width_in": 31.125, "product_height_in": 33}})
    assert r.status_code == 200
    assert r.json()["built_count"] == 57

    # Relative output_path without extension resolves inside workspace_dir and gets .FCStd suffix
    r_rel = client.post(
        "/api/export/freecad",
        json={
            "job": {"product_length_in": 56.125, "product_width_in": 31.125, "product_height_in": 33},
            "output_path": "Exports/custom_name",
        },
    )
    assert r_rel.status_code == 200
    expected_fc = (tmp_path / "Exports" / "custom_name.FCStd").resolve()
    assert Path(r_rel.json()["fcstd_path"]).resolve() == expected_fc
    assert expected_fc.is_file()


def test_clean_env_macro_and_open_endpoint(tmp_path: Path, monkeypatch):
    import ast
    from crate_engine.cad.freecad_builder import _clean_freecad_env, _write_gui_open_macro

    fake_internal = str(tmp_path / "CrateDesigner" / "_internal")
    monkeypatch.setenv("PYTHONHOME", "C:\\bad\\pyhome")
    monkeypatch.setenv("PYTHONPATH", "C:\\bad\\pypath")
    monkeypatch.setattr("crate_engine.cad.freecad_builder.sys.frozen", True, raising=False)
    monkeypatch.setattr("crate_engine.cad.freecad_builder.sys._MEIPASS", fake_internal, raising=False)
    monkeypatch.setenv("PATH", f"{fake_internal}{os.pathsep}C:\\Windows\\System32")

    cleaned = _clean_freecad_env({"CRATE_FC_PAYLOAD": "p.json"})
    assert "PYTHONHOME" not in cleaned
    assert "PYTHONPATH" not in cleaned
    assert fake_internal not in cleaned["PATH"]
    assert cleaned["CRATE_FC_PAYLOAD"] == "p.json"

    sample_fc = tmp_path / "demo.FCStd"
    sample_fc.write_bytes(b"PK\x03\x04stub")
    macro_path = _write_gui_open_macro(sample_fc)
    macro_path2 = _write_gui_open_macro(tmp_path / "other.FCStd")
    assert macro_path != macro_path2
    src = macro_path.read_text(encoding="utf-8")
    ast.parse(src)
    for needle in (
        "openDocument",
        "ColorRGB",
        "ShapeAppearance",
        "Transparency",
        "mdiViewsOfType",
        "QTimer.singleShot",
        "viewIsometric",
        "fitAll",
        "App::DocumentObjectGroup",
        "vo.Visibility = True",
        "vo.show()",
        "Flat Lines",
        "listDocuments",
    ):
        assert needle in src
    assert "doc.recompute()" not in src

    # Test formula escaping (FC-5) + adaptive TechDraw (FC-3) + timeout (FC-4)
    from crate_engine.cad._freecad_worker import _adaptive_techdraw_layout, _sheet_cell_text

    d_fc = design_crate(JobSpec(product_length_in=84, product_width_in=42, product_height_in=48, diagonal_bracing="Yes"))

    assert _sheet_cell_text("=1+2") == "'=1+2"
    assert _sheet_cell_text("-A") == "'-A"
    assert _sheet_cell_text("+12V") == "'+12V"
    assert _sheet_cell_text(42.5) == "42.5"

    sc_a4, px_a4, py_a4, ix_a4, iy_a4 = _adaptive_techdraw_layout(297.0, 210.0, [84.0, 42.0, 48.0])
    assert 0.015 <= sc_a4 <= 0.25
    assert 0 < px_a4 < ix_a4 < 297.0
    assert 0 < py_a4 < 210.0 and 0 < iy_a4 < 210.0

    def timeout_run(*_args, **_kwargs):
        raise subprocess.TimeoutExpired(cmd="freecadcmd", timeout=120)

    monkeypatch.setattr("crate_engine.cad.freecad_builder.subprocess.run", timeout_run)
    res_to = export_freecad(d_fc, output_path=tmp_path / "timeout.FCStd", freecad_cmd="freecadcmd")
    assert not res_to.ok and "timed out" in res_to.errors[0].lower()

    opened: list[str] = []
    monkeypatch.setattr("crate_app.server.open_in_freecad_gui", lambda p: opened.append(str(p)) or True)
    app = create_app(workspace_dir=tmp_path)
    client = TestClient(app)

    r_missing = client.post("/api/freecad/open", json={"path": str(tmp_path / "nope.FCStd")})
    assert r_missing.status_code == 404

    r_ok = client.post("/api/freecad/open", json={"path": str(sample_fc)})
    assert r_ok.status_code == 200
    assert opened and Path(opened[0]).resolve() == sample_fc.resolve()


@pytest.mark.skipif(
    os.environ.get("CRATE_TEST_LIVE_FREECAD") != "1",
    reason="Set CRATE_TEST_LIVE_FREECAD=1 to run live FreeCADCmd integration test",
)
def test_freecad_live_integration(tmp_path: Path):
    cmd = find_freecad_cmd()
    assert cmd is not None, "FreeCADCmd not found"

    d = design_crate(
        JobSpec(
            job_no="LIVE-FC-01",
            customer="Audit",
            product="4-Way Diagonal Crate",
            product_length_in=84,
            product_width_in=42,
            product_height_in=48,
            opt_skid="4x4",
            opt_fork_entry="4-way",
            diagonal_bracing="Yes",
        )
    )
    expected_parts = len([r for r in d.placement_rows if r.group.lower() != "notch"])
    out_fc = tmp_path / "live_crate.FCStd"
    res = export_freecad(
        d,
        output_path=out_fc,
        create_groups=True,
        include_bom_sheet=True,
        include_drawing=True,
    )
    assert res.ok, f"FreeCAD build failed: {res}"
    assert res.built_count == expected_parts
    assert res.failed_count == 0
    assert res.bom_sheet_created
    assert out_fc.is_file() and out_fc.stat().st_size > 10_000

    import zipfile
    from crate_engine.cad import export_step

    with zipfile.ZipFile(out_fc, "r") as zf:
        assert "GuiDocument.xml" not in zf.namelist()

    out_step = tmp_path / "live_crate.step"
    export_step(d, out_step, units="mm", y_up=True, assembly=True)

    # Re-open the saved .FCStd and import hierarchical STEP assembly in FreeCADCmd
    verify_py = (
        f"import FreeCAD, Part, Import, json\n"
        f"doc = FreeCAD.openDocument(r'{out_fc}')\n"
        f"all_names = [o.Name for o in doc.Objects]\n"
        f"parts = [o for o in doc.Objects if o.isDerivedFrom('Part::Feature') and hasattr(o, 'MemberID')]\n"
        f"groups = [o.Name for o in doc.Objects if o.isDerivedFrom('App::DocumentObjectGroup')]\n"
        f"sheets = [o.Name for o in doc.Objects if o.isDerivedFrom('Spreadsheet::Sheet')]\n"
        f"pages = [o.Name for o in doc.Objects if o.isDerivedFrom('TechDraw::DrawPage')]\n"
        f"keep_updated = [bool(getattr(o, 'KeepUpdated', True)) for o in doc.Objects if o.isDerivedFrom('TechDraw::DrawPage')]\n"
        f"bad = [o.Name for o in parts if not o.Shape.isValid() or o.Shape.Volume <= 0]\n"
        f"missing_props = [o.Name for o in parts if not (hasattr(o, 'ColorRGB') and hasattr(o, 'IsPanel'))]\n"
        f"sdoc = FreeCAD.newDocument('StepCheck')\n"
        f"Import.insert(r'{out_step}', sdoc.Name)\n"
        f"step_parts = [o for o in sdoc.Objects if hasattr(o, 'Shape') and len(o.Shape.Solids) > 0]\n"
        f"print('VERIFY_FCSTD:' + json.dumps({{'parts': len(parts), 'bad': bad, 'missing_props': missing_props, 'has_compound': 'Crate_Assembly_Ref' in all_names, 'groups': groups, 'sheets': sheets, 'pages': pages, 'keep_updated': keep_updated, 'step_parts': len(step_parts)}}))\n"
    )
    vscript = tmp_path / "verify_fc.py"
    vscript.write_text(verify_py, encoding="utf-8")
    proc = subprocess.run([str(cmd), str(vscript)], capture_output=True, text=True, timeout=60)
    assert proc.returncode == 0, proc.stderr
    info = None
    for line in proc.stdout.splitlines():
        if line.startswith("VERIFY_FCSTD:"):
            info = json.loads(line[len("VERIFY_FCSTD:") :])
    assert info is not None
    assert info["parts"] == expected_parts
    assert info["bad"] == []
    assert info["missing_props"] == []
    assert info["has_compound"] is False
    assert info["step_parts"] >= expected_parts
    assert "Skids" in info["groups"] and "Lid" in info["groups"]
    assert "BOM_Cut_List" in info["sheets"]
    assert "Drawing_Sheet" in info["pages"]
    assert info["keep_updated"] == [False]
