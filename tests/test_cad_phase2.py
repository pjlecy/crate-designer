"""Phase 2 Multi-CAD tests: extrusion profiles, 3D DXF, Rhino .3dm, Inventor/Solid Edge/AutoCAD COM mocks, API & CLI."""
from __future__ import annotations

import json
import types
from pathlib import Path
from unittest import mock

import pytest
import rhino3dm
from fastapi.testclient import TestClient

from crate_app.server import create_app
from crate_engine.cad import (
    FOLDER_ORDER,
    AutoCADResult,
    InventorResult,
    RhinoResult,
    SolidEdgeResult,
    build_cad_spec,
    cad_body_triangles,
    export_autocad,
    export_dxf_3d,
    export_inventor,
    export_rhino_3dm,
    export_solidedge,
    extract_extrusion_profile,
    is_axis_aligned_box,
    list_cad_backends,
    render_dxf_3d_text,
    render_rhino_3dm_bytes,
)
from crate_engine.cli import main as cli_main
from crate_engine.engine import design_crate
from crate_engine.models import JobSpec


def _sample_notched_diagonal_design():
    job = JobSpec(
        job_no="PHASE2-CAD",
        customer="Acme Rigging",
        product="Pump Assembly",
        product_length_in=84.0,
        product_width_in=42.0,
        product_height_in=48.0,
        opt_skid="4x4",
        opt_fork_entry="4-way",
        wall_material="(none)",
        lid_material="(none)",
    )
    return design_crate(job)


def _sample_stackable_closed_design():
    job = JobSpec(
        job_no="PHASE2-CLOSED",
        customer="Beacon Heavy",
        product="Control Cabinet",
        product_length_in=60.0,
        product_width_in=36.0,
        product_height_in=44.0,
        wall_material="OSB 7/16",
        lid_material="OSB 7/16",
        product_weight_lb="1200",
    )
    return design_crate(job)


def test_extrusion_profiles_cover_all_crate_body_types():
    designs = [
        design_crate(JobSpec(job_no="STD")),
        _sample_notched_diagonal_design(),
        _sample_stackable_closed_design(),
    ]
    saw_12gon = False
    saw_6gon = False
    saw_box = False

    for design in designs:
        spec = build_cad_spec(design, sw_y_up=False)
        assert len(spec.bodies) > 20
        for body in spec.bodies:
            prof = extract_extrusion_profile(body)
            assert prof is not None, f"Failed extrusion profile for {body.member_id} ({body.group})"
            assert prof.axis in ("X", "Y", "Z")
            assert prof.depth_in > 0.05
            assert len(prof.loop_2d_in) >= 4
            # Check positive CCW winding
            area2 = sum(
                prof.loop_2d_in[i][0] * prof.loop_2d_in[(i + 1) % len(prof.loop_2d_in)][1]
                - prof.loop_2d_in[(i + 1) % len(prof.loop_2d_in)][0] * prof.loop_2d_in[i][1]
                for i in range(len(prof.loop_2d_in))
            )
            assert area2 > 0.0
            if is_axis_aligned_box(body) is not None:
                saw_box = True
            if body.group.lower() == "skid" and len(prof.loop_2d_in) == 12:
                saw_12gon = True
            if body.group.lower() == "diag" and len(prof.loop_2d_in) == 6:
                saw_6gon = True

    assert saw_box and saw_12gon and saw_6gon


def test_dxf_3d_layered_export_in_and_mm(tmp_path: Path):
    design = _sample_notched_diagonal_design()
    spec = build_cad_spec(design, sw_y_up=False)
    expected_tris = sum(len(cad_body_triangles(b)) for b in spec.bodies)

    dxf_in = export_dxf_3d(design, tmp_path / "crate_in.dxf", units="in")
    txt_in = dxf_in.read_text(encoding="utf-8")
    assert "AC1009" in txt_in
    assert "\n  9\n$INSUNITS\n  70\n1\n" in txt_in
    assert txt_in.count("\n  0\n3DFACE\n") == expected_tris
    for folder in spec.folders:
        assert f"\n  0\nLAYER\n  2\n{folder}\n" in txt_in

    txt_mm = render_dxf_3d_text(design, units="mm")
    assert "\n  9\n$INSUNITS\n  70\n4\n" in txt_mm
    assert txt_mm.count("\n  0\n3DFACE\n") == expected_tris


def test_rhino_3dm_round_trip(tmp_path: Path):
    design = _sample_stackable_closed_design()
    spec = build_cad_spec(design, sw_y_up=False)

    out_file = tmp_path / "crate_test.3dm"
    res = export_rhino_3dm(design, output_path=out_file, units="in")
    assert isinstance(res, RhinoResult)
    assert res.ok and out_file.is_file()
    assert res.bodies_created == len(spec.bodies)

    model = rhino3dm.File3dm.Read(str(out_file))
    assert model is not None
    assert len(model.Objects) == len(spec.bodies)
    layer_names = [lyr.Name for lyr in model.Layers]
    assert "Crate" in layer_names
    for folder in spec.folders:
        assert folder in layer_names

    # Panels carry 45% transparency material; objects carry MemberID UserStrings
    assert any(abs(m.Transparency - 0.45) < 1e-4 for m in model.Materials)
    names = {obj.Attributes.Name for obj in model.Objects}
    assert spec.bodies[0].member_id in names
    assert model.Strings.GetValue("JobNo") == "PHASE2-CLOSED"

    raw_bytes = render_rhino_3dm_bytes(design, units="mm")
    assert len(raw_bytes) > 512


# ---------- Fake COM harness for Inventor / Solid Edge / AutoCAD ----------

class _FakeInvCollection:
    def __init__(self, items=None):
        self._items = list(items or [])

    @property
    def Count(self):
        return len(self._items)

    def Item(self, idx_or_name):
        if isinstance(idx_or_name, int):
            return self._items[idx_or_name - 1]
        for it in self._items:
            if getattr(it, "Name", None) == idx_or_name:
                return it
        raise KeyError(idx_or_name)


class _FakeInventorApp:
    def __init__(self, fail_save: bool = False):
        self.Visible = False
        self.fail_save = fail_save
        self.saved_paths: list[str] = []
        self.closed_docs: list[str] = []
        self.extrude_calls: list[dict] = []
        self.TransientObjects = types.SimpleNamespace(CreateColor=lambda r, g, b, a: (r, g, b, a))
        self.TransientGeometry = types.SimpleNamespace(
            CreatePoint=lambda x, y, z: (x, y, z),
            CreatePoint2d=lambda u, v: (u, v),
        )
        self.SoftwareVersion = types.SimpleNamespace(DisplayName="2025.2", Major=29)
        self.Documents = self

        # Seed an already-open matching doc to test close-if-loaded
        self._open_docs: list[types.SimpleNamespace] = []

    @property
    def Count(self):
        return len(self._open_docs)

    def Item(self, i):
        return self._open_docs[i - 1]

    def Add(self, doc_type, template="", create_visible=True):
        if doc_type == 12292:  # Drawing
            views = types.SimpleNamespace(
                AddBaseView=lambda *a: types.SimpleNamespace(Name="Front"),
                AddProjectedView=lambda *a: types.SimpleNamespace(Name="Proj"),
            )
            return types.SimpleNamespace(
                ActiveSheet=types.SimpleNamespace(Width=43.18, Height=27.94, DrawingViews=views),
                SaveAs=lambda p, _copy: self.saved_paths.append(p),
            )

        app = self
        base_planes = _FakeInvCollection([
            types.SimpleNamespace(Name="YZ Plane", Plane=types.SimpleNamespace(Normal=types.SimpleNamespace(X=1, Y=0, Z=0))),
            types.SimpleNamespace(Name="XZ Plane", Plane=types.SimpleNamespace(Normal=types.SimpleNamespace(X=0, Y=1, Z=0))),
            types.SimpleNamespace(Name="XY Plane", Plane=types.SimpleNamespace(Normal=types.SimpleNamespace(X=0, Y=0, Z=1))),
        ])
        base_planes.AddByPlaneAndOffset = lambda bp, off, _vis: types.SimpleNamespace(Visible=True, base=bp, off=off)

        def _add_sketch(_wp):
            lines: list = []
            return types.SimpleNamespace(
                SketchLines=types.SimpleNamespace(AddByTwoPoints=lambda p1, p2: lines.append((p1, p2))),
                Profiles=types.SimpleNamespace(AddForSolid=lambda: types.SimpleNamespace(lines=lines)),
            )

        surface_bodies: list = []

        def _add_extrude(prof, depth_cm, dir_k, op_k):
            app.extrude_calls.append({"depth_cm": depth_cm, "edges": len(prof.lines), "dir": dir_k, "op": op_k})
            sb = types.SimpleNamespace(Name="", Appearance=None)
            surface_bodies.append(sb)
            return types.SimpleNamespace(SurfaceBodies=_FakeInvCollection(surface_bodies))

        user_props = _FakeInvCollection()
        props_dict: dict[str, str] = {}
        user_props.Add = lambda val, key: props_dict.__setitem__(key, val)

        def _save_as(path_str, _copy):
            if app.fail_save:
                raise RuntimeError("Disk locked")
            app.saved_paths.append(path_str)

        return types.SimpleNamespace(
            UnitsOfMeasure=types.SimpleNamespace(LengthUnits=0),
            ComponentDefinition=types.SimpleNamespace(
                WorkPlanes=base_planes,
                Sketches=types.SimpleNamespace(Add=_add_sketch),
                Features=types.SimpleNamespace(ExtrudeFeatures=types.SimpleNamespace(AddByDistanceExtent=_add_extrude)),
            ),
            PropertySets=_FakeInvCollection([types.SimpleNamespace(Name="Inventor User Defined Properties", Item=user_props.Item, Add=user_props.Add, _props=props_dict)]),
            Update2=lambda _force: True,
            SaveAs=_save_as,
            FullFileName="",
            _props_dict=props_dict,
        )

    def Open(self, path_str, _open_vis=True):
        return types.SimpleNamespace(
            PropertySets=None,
            SaveAs=lambda p, _copy: self.saved_paths.append(p),
        )


def test_inventor_com_mock_part_and_assembly_and_failure(tmp_path: Path):
    design = _sample_notched_diagonal_design()
    spec = build_cad_spec(design, sw_y_up=False)

    out_ipt = tmp_path / "crate.ipt"
    fake_app = _FakeInventorApp()
    # Pre-seed already-open doc matching target path
    fake_app._open_docs.append(
        types.SimpleNamespace(
            FullFileName=str(out_ipt.resolve()),
            Close=lambda _skip: fake_app.closed_docs.append(str(out_ipt.resolve())),
        )
    )
    tpl = tmp_path / "std.idw"
    tpl.write_text("dummy", encoding="utf-8")

    res = export_inventor(design, output_path=out_ipt, mode="part", drawing_template=tpl, inv_app=fake_app)
    assert isinstance(res, InventorResult)
    assert res.ok
    assert res.bodies_created == len(spec.bodies)
    assert str(out_ipt.resolve()) in fake_app.closed_docs
    assert str(out_ipt.resolve()) in fake_app.saved_paths
    assert res.drawing_path.endswith(".idw")

    # Verify assembly mode writes STEP and saves .iam
    out_iam = tmp_path / "crate.iam"
    res_iam = export_inventor(design, output_path=out_iam, mode="assembly", inv_app=fake_app)
    assert res_iam.ok and (tmp_path / "crate.step").is_file()

    # Verify SaveAs failure sets ok=False
    bad_app = _FakeInventorApp(fail_save=True)
    res_bad = export_inventor(design, output_path=tmp_path / "fail.ipt", inv_app=bad_app)
    assert not res_bad.ok and res_bad.errors


class _FakeSolidEdgeApp:
    def __init__(self):
        self.Visible = False
        self.Version = "224.00.01"
        self.saved_paths: list[str] = []
        self.protrusions: list[dict] = []
        self.Documents = self
        self._docs: list = []

    @property
    def Count(self):
        return len(self._docs)

    def Item(self, i):
        return self._docs[i - 1]

    def Add(self, progid, tpl=""):
        app = self
        if "DraftDocument" in progid:
            return types.SimpleNamespace(
                ModelLinks=types.SimpleNamespace(Add=lambda path: path),
                ActiveSheet=types.SimpleNamespace(DrawingViews=types.SimpleNamespace(AddPartView=lambda *a: None)),
                SaveAs=lambda p: app.saved_paths.append(p),
            )

        ref_planes = _FakeInvCollection([types.SimpleNamespace(id=1), types.SimpleNamespace(id=2), types.SimpleNamespace(id=3)])
        ref_planes.AddParallelByDistance = lambda bp, d_m, side, _n: types.SimpleNamespace(Visible=True, base=bp, dist_m=d_m)

        def _add_pset():
            def _add_prof(_rp):
                segs: list = []
                return types.SimpleNamespace(
                    Lines2d=types.SimpleNamespace(AddBy2Points=lambda *a: segs.append(a)),
                    End=lambda _c: True,
                    _segs=segs,
                )
            return types.SimpleNamespace(Profiles=types.SimpleNamespace(Add=_add_prof))

        def _add_protrusion(_n, profs, _side, depth_m):
            app.protrusions.append({"depth_m": depth_m, "segs": len(profs[0]._segs)})
            return types.SimpleNamespace(Style=None)

        custom_props: dict[str, str] = {}
        custom_set = _FakeInvCollection()
        custom_set.Add = lambda k, v: custom_props.__setitem__(k, v)

        doc = types.SimpleNamespace(
            FullName=str(Path("crate.par").resolve()),
            RefPlanes=ref_planes,
            ProfileSets=types.SimpleNamespace(Add=_add_pset),
            Models=types.SimpleNamespace(AddFiniteExtrudedProtrusion=_add_protrusion),
            Properties=_FakeInvCollection([types.SimpleNamespace(Name="Custom", Item=custom_set.Item, Add=custom_set.Add)]),
            SaveAs=lambda p: app.saved_paths.append(p),
            _custom=custom_props,
        )
        return doc


def test_solidedge_com_mock_with_draft(tmp_path: Path):
    design = _sample_notched_diagonal_design()
    spec = build_cad_spec(design, sw_y_up=False)
    fake_se = _FakeSolidEdgeApp()
    tpl = tmp_path / "ansi.dft"
    tpl.write_text("draft", encoding="utf-8")

    out_par = tmp_path / "crate.par"
    res = export_solidedge(design, output_path=out_par, drawing_template=tpl, se_app=fake_se)
    assert isinstance(res, SolidEdgeResult)
    assert res.ok
    assert res.bodies_created == len(spec.bodies)
    assert len(fake_se.protrusions) == len(spec.bodies)
    assert res.drawing_path.endswith(".dft")
    assert str(out_par.resolve()) in fake_se.saved_paths


class _FakeAutoCADApp:
    def __init__(self, region_fail: bool = False):
        self.Visible = False
        self.Name = "AutoCAD"
        self.Version = "24.3"
        self.region_fail = region_fail
        self.boxes: list = []
        self.extruded: list = []
        self.faces_3d: list = []
        self.layers: list[str] = []
        self.summary_info: dict[str, str] = {}
        self.saved_paths: list[str] = []
        self.Documents = types.SimpleNamespace(Count=0, Add=self._add_doc)

    def ZoomExtents(self):
        return None

    def _add_doc(self):
        app = self

        def _add_layer(name):
            app.layers.append(name)
            return types.SimpleNamespace(TrueColor=types.SimpleNamespace(SetRGB=lambda r, g, b: None))

        def _add_box(c, dx, dy, dz):
            s = types.SimpleNamespace(Layer="", kind="box", dims=(dx, dy, dz))
            app.boxes.append(s)
            return s

        def _add_line(p1, p2):
            return types.SimpleNamespace(Delete=lambda: None)

        def _add_region(lines):
            if app.region_fail:
                raise RuntimeError("Region failed")
            return [types.SimpleNamespace(Normal=(0, 0, 1), Delete=lambda: None)]

        def _add_extrude(reg, h, _taper):
            s = types.SimpleNamespace(Layer="", kind="extrude", h=h)
            app.extruded.append(s)
            return s

        def _add_3dface(p1, p2, p3, p4):
            f = types.SimpleNamespace(Layer="")
            app.faces_3d.append(f)
            return f

        return types.SimpleNamespace(
            SetVariable=lambda k, v: None,
            Layers=types.SimpleNamespace(Add=_add_layer),
            ModelSpace=types.SimpleNamespace(
                AddBox=_add_box,
                AddLine=_add_line,
                AddRegion=_add_region,
                AddExtrudedSolid=_add_extrude,
                Add3DFace=_add_3dface,
            ),
            SummaryInfo=types.SimpleNamespace(AddCustomInfo=lambda k, v: app.summary_info.__setitem__(k, v)),
            SaveAs=lambda p: app.saved_paths.append(p),
        )


def test_autocad_com_mock_solids_and_3dface_fallback(tmp_path: Path):
    design = _sample_notched_diagonal_design()
    spec = build_cad_spec(design, sw_y_up=False)

    fake_acad = _FakeAutoCADApp(region_fail=False)
    out_dwg = tmp_path / "crate.dwg"
    res = export_autocad(design, output_path=out_dwg, units="in", acad_app=fake_acad)
    assert isinstance(res, AutoCADResult)
    assert res.ok
    assert res.bodies_created == len(spec.bodies)
    assert res.layers_created == len(spec.folders)
    assert len(fake_acad.boxes) > 0 and len(fake_acad.extruded) > 0
    assert fake_acad.summary_info.get("JobNo") == "PHASE2-CAD"

    # Trigger 3DFace fallback for non-box bodies (notched skids + diagonals)
    fake_fallback = _FakeAutoCADApp(region_fail=True)
    res_fb = export_autocad(design, output_path=tmp_path / "crate_fb.dwg", acad_app=fake_fallback)
    assert res_fb.ok
    assert len(fake_fallback.faces_3d) > 0
    assert any("3DFace" in w for w in res_fb.warnings)


def test_registry_api_and_cli_phase2(tmp_path: Path, capsys):
    backends = {b.id: b for b in list_cad_backends()}
    assert set(backends.keys()) == {
        "solidworks",
        "freecad",
        "inventor",
        "solidedge",
        "autocad",
        "rhino_3dm",
        "step_assembly",
        "dxf_3d",
    }
    assert backends["rhino_3dm"].available is True
    assert backends["step_assembly"].available is True
    assert backends["dxf_3d"].available is True

    app = create_app(workspace_dir=tmp_path)
    client = TestClient(app)

    r_idx = client.get("/")
    assert r_idx.status_code == 200
    assert 'id="cad-hub-dialog"' in r_idx.text
    assert 'id="btn-open-cad-hub"' in r_idx.text
    assert 'id="btn-cad-primary"' in r_idx.text
    assert 'id="btn-cad-menu"' in r_idx.text
    assert 'id="menu-cad-picker"' in r_idx.text

    r_pref = client.post("/api/preferences", json={"preferred_cad": "freecad"})
    assert r_pref.status_code == 200 and r_pref.json()["preferred_cad"] == "freecad"
    r_pref_get = client.get("/api/preferences")
    assert r_pref_get.status_code == 200 and r_pref_get.json()["preferred_cad"] == "freecad"

    r_list = client.get("/api/cad/backends")
    assert r_list.status_code == 200
    assert len(r_list.json()["backends"]) == 8

    job_payload = {"job": {"job_no": "API-P2", "product_length_in": 48, "product_width_in": 36, "product_height_in": 30}}
    r_rhino = client.post("/api/export/rhino", json=job_payload)
    assert r_rhino.status_code == 200 and len(r_rhino.content) > 512

    r_dxf3d = client.post("/api/export/dxf3d", json=job_payload)
    assert r_dxf3d.status_code == 200 and "3DFACE" in r_dxf3d.text

    for bid in ("rhino_3dm", "dxf_3d", "step_assembly"):
        rb = client.post(f"/api/cad/build/{bid}", json=job_payload)
        assert rb.status_code == 200
        body = rb.json()
        assert body["ok"] is True and Path(body["path"]).is_file()

    assert client.post("/api/cad/build/nonexistent", json=job_payload).status_code == 404

    with mock.patch("crate_engine.cad.inventor_com.is_inventor_available", return_value=False):
        assert client.post("/api/cad/build/inventor", json=job_payload).status_code == 503

    # CLI smoke checks
    assert cli_main(["list-cad", "--json"]) == 0
    captured = json.loads(capsys.readouterr().out)
    assert len(captured) == 8

    rhino_out = tmp_path / "cli.3dm"
    dxf_out = tmp_path / "cli_3d.dxf"
    assert cli_main(["export-rhino", "-L", "40", "-W", "30", "-H", "24", "--out", str(rhino_out)]) == 0
    assert rhino_out.is_file()
    assert cli_main(["export-dxf3d", "-L", "40", "-W", "30", "-H", "24", "--out", str(dxf_out)]) == 0
    assert "3DFACE" in dxf_out.read_text(encoding="utf-8")


# ---------- Regression tests for 10 Multi-CAD & Build audit fixes ----------

def test_hub_api_solidworks_freecad_booleans_and_extensions(tmp_path: Path, monkeypatch):
    from crate_engine.cad.freecad_builder import FreeCADResult
    from crate_engine.cad.solidworks_com import SolidWorksResult

    app = create_app(workspace_dir=tmp_path)
    client = TestClient(app)
    job_payload = {"job": {"job_no": "HUB-FIX", "product_length_in": 48, "product_width_in": 36, "product_height_in": 30}}

    sw_calls: list[dict] = []
    def _fake_sw(design, output_path=None, drawing_template=None, visible=True):
        sw_calls.append({"output_path": str(output_path), "visible": visible})
        p = Path(output_path)
        p.write_text("mock-sldprt", encoding="utf-8")
        return SolidWorksResult(ok=True, status="OK", sw_version="2024", part_path=str(p), built_count=40)

    fc_calls: list[dict] = []
    def _fake_fc(design, output_path=None, create_groups=True, include_bom_sheet=True, include_drawing=True, drawing_template=None, open_in_gui=False):
        fc_calls.append({"output_path": str(output_path), "open_in_gui": open_in_gui, "include_drawing": include_drawing})
        p = Path(output_path)
        p.write_text("mock-fcstd", encoding="utf-8")
        return FreeCADResult(ok=True, status="OK", freecad_version="1.1", fcstd_path=str(p), built_count=40, notes=["Mock note"])

    monkeypatch.setattr("crate_engine.cad.solidworks_com.export_solidworks", _fake_sw)
    monkeypatch.setattr("crate_engine.cad.solidworks_com.is_solidworks_available", lambda: True)
    monkeypatch.setattr("crate_engine.cad.freecad_builder.export_freecad", _fake_fc)
    monkeypatch.setattr("crate_engine.cad.freecad_builder.is_freecad_available", lambda: True)

    r_sw = client.post("/api/cad/build/solidworks", json={**job_payload, "units": "in", "mode": "part", "open_in_gui": "false", "visible": "false"})
    assert r_sw.status_code == 200
    assert sw_calls and sw_calls[0]["visible"] is False

    r_fc = client.post("/api/cad/build/freecad", json={**job_payload, "units": "mm", "mode": "part", "open_in_gui": "false", "visible": "true", "include_drawing": "false"})
    assert r_fc.status_code == 200
    assert fc_calls and fc_calls[0]["open_in_gui"] is False and fc_calls[0]["include_drawing"] is False
    assert r_fc.json()["notes"] == ["Mock note"]

    # 3D DXF must default to <stem>_3d.dxf so it doesn't collide with 2D sheet nesting <stem>.dxf
    r_dxf3 = client.post("/api/cad/build/dxf_3d", json=job_payload)
    assert r_dxf3.status_code == 200
    assert r_dxf3.json()["path"].endswith("HUB-FIX_3d.dxf")

    # Inventor assembly mode must emit .iam even when output_path lacked extension or had .ipt
    inv_calls: list[dict] = []
    def _fake_inv(design, output_path=None, mode="part", drawing_template=None, visible=True):
        inv_calls.append({"output_path": str(output_path), "mode": mode, "visible": visible})
        p = Path(output_path)
        p.write_text("mock-iam", encoding="utf-8")
        return InventorResult(ok=True, mode=mode, part_path=str(p), bodies_created=40)

    monkeypatch.setattr("crate_engine.cad.inventor_com.export_inventor", _fake_inv)
    monkeypatch.setattr("crate_engine.cad.inventor_com.is_inventor_available", lambda: True)
    r_inv = client.post("/api/cad/build/inventor", json={**job_payload, "mode": "assembly", "output_path": "Exports/HUB-FIX.ipt"})
    assert r_inv.status_code == 200
    assert r_inv.json()["path"].endswith(".iam")


def test_solidworks_imported_coloring_save3_and_notch_no_double_count(tmp_path: Path):
    from crate_engine.cad.solidworks_com import export_solidworks

    d = _sample_notched_diagonal_design()
    notched_ids = {r.splice_id.strip() for r in d.placement_rows if r.group.lower() == "notch" and r.splice_id.strip()}
    total_notches = sum(1 for r in d.placement_rows if r.group.lower() == "notch")
    assert len(notched_ids) >= 1 and total_notches >= 2

    class _FakeSwBody:
        def __init__(self, name, vol=0.05):
            self.Name = name
            self.vol = vol
            self.MaterialPropertyValues2 = None

        def GetBodyBox(self):
            return (0.0, 0.0, 0.0, 0.2, 0.2, 1.0)

        def ApplyTransform(self, _x):
            return True

        def GetMassProperties(self, _o):
            return (0.0, 0.0, 0.0, 0.0, 0.0, self.vol)

        def Operations2(self, _op, _tool, _err):
            # Intentionally force notch boolean fail to verify no double-counting on fallback
            return None

    class _FakeSwFeat:
        def __init__(self, bodies):
            self.Name = "Feat"
            self._bodies = list(bodies)

        def GetBodies(self):
            return list(self._bodies)

    class _FakeSwPart:
        def __init__(self):
            self.all_bodies: list[_FakeSwBody] = []
            self.custom_props: dict[str, str] = {}
            self.extrude_bodies: list[_FakeSwBody] = []
            self.idx = 0
            self.SketchManager = types.SimpleNamespace(
                AddToDB=False,
                DisplayWhenAdded=True,
                InsertSketch=lambda _v: None,
                CreateCornerRectangle=lambda *a: None,
                CreateLine=lambda *a: None,
            )

            def _extrude(*_a):
                b = _FakeSwBody(f"Fallback_{len(self.extrude_bodies) + 1}")
                self.extrude_bodies.append(b)
                self.all_bodies.append(b)
                return _FakeSwFeat([b])

            self.FeatureManager = types.SimpleNamespace(
                FeatureExtrusion3=_extrude,
                InsertWeldmentFeature=lambda: None,
                InsertFeatureTreeFolder2=lambda _k: types.SimpleNamespace(Name="Folder"),
            )
            self.Extension = types.SimpleNamespace(
                SelectByID2=lambda *a: True,
                SaveAs3=lambda *a: True,
                CustomPropertyManager=lambda *a: types.SimpleNamespace(Add3=lambda k, _t, v, _o: self.custom_props.__setitem__(k, v) or 0),
            )

        def ClearSelection2(self, *_):
            return None

        def ForceRebuild3(self, *_):
            return True

        def FirstFeature(self):
            return None

        def CreateFeatureFromBody3(self, body, _u, _o):
            self.idx += 1
            # Fail CreateFeatureFromBody3 on the 1st body (a skid with notches) to force extrude fallback
            if self.idx == 1:
                return None
            # All remaining bodies get SolidWorks-style "ImportedN" body names (NOT feat.Name!)
            imp = _FakeSwBody(f"Imported{self.idx}")
            self.all_bodies.append(imp)
            return _FakeSwFeat([imp])

        def GetBodies2(self, *_):
            return list(self.all_bodies)

        def Save3(self, *_):
            # Force post-coloring Save3 failure to verify warning emission
            return False

    part = _FakeSwPart()
    other_folder_doc = types.SimpleNamespace(
        GetPathName=lambda: str(tmp_path / "other" / "crate_sw.SLDPRT"),
        GetTitle=lambda: "crate_sw.SLDPRT",
    )
    closed: list[str] = []
    sw_app = types.SimpleNamespace(
        Visible=False,
        UserControl=False,
        RevisionNumber=lambda: "32.1",
        GetModeler=lambda: types.SimpleNamespace(
            CreateBodyFromBox3=lambda _b: _FakeSwBody("box")
        ),
        GetMathUtility=lambda: types.SimpleNamespace(CreateTransform=lambda arr: arr),
        GetUserPreferenceStringValue=lambda _k: "",
        NewDocument=lambda *a: part,
        NewPart=lambda: part,
        GetOpenDocumentByName=lambda _n: None,
        GetDocuments=lambda: [other_folder_doc],
        CloseDoc=lambda name: closed.append(name),
    )

    out_sldprt = tmp_path / "crate_sw.SLDPRT"
    res = export_solidworks(d, output_path=out_sldprt, sw_app=sw_app)
    assert res.ok
    # Same-basename doc from another folder was closed before SaveAs
    assert "crate_sw.SLDPRT" in closed
    # ALL bodies (both Imported* and Fallback*) must be colored!
    assert len(part.all_bodies) == res.built_count
    assert all(b.MaterialPropertyValues2 is not None for b in part.all_bodies)
    # Post-coloring Save3=False must surface a warning
    assert any("Save3" in w for w in res.warnings)
    # Notch fail count must not exceed total notches (no double-counting when fallback runs)
    assert res.notch_fail_count == total_notches


def test_inventor_enum_zero_offset_iam_and_scale(tmp_path: Path):
    from crate_engine.cad.inventor_com import K_ASSET_TYPE_APPEARANCE

    assert K_ASSET_TYPE_APPEARANCE == 104193

    d_small = design_crate(JobSpec(job_no="INV-S", product_length_in=40, product_width_in=30, product_height_in=24))
    d_large = design_crate(JobSpec(job_no="INV-L", product_length_in=120, product_width_in=60, product_height_in=72))

    recorded_assets: list[tuple[int, str, str]] = []
    recorded_offsets: list[float] = []
    recorded_scales: list[float] = []
    recorded_tpls: list[str] = []

    class _FakeInvBugCheck(_FakeInventorApp):
        def __init__(self):
            super().__init__()
            self.AssetLibraries = True
            self.FileManager = types.SimpleNamespace(GetTemplateFile=lambda dt: f"tpl_{dt}.ipt")

        def Add(self, doc_type, template="", create_visible=True):
            recorded_tpls.append(template)
            doc = super().Add(doc_type, template, create_visible)
            if doc_type == 12292:
                orig_base = doc.ActiveSheet.DrawingViews.AddBaseView
                def _cap_base(m, pt, sc, ori, st):
                    recorded_scales.append(sc)
                    return orig_base(m, pt, sc, ori, st)
                doc.ActiveSheet.DrawingViews.AddBaseView = _cap_base
                return doc

            wp = doc.ComponentDefinition.WorkPlanes
            orig_add_wp = wp.AddByPlaneAndOffset
            def _cap_wp(bp, off, vis):
                recorded_offsets.append(off)
                return orig_add_wp(bp, off, vis)
            wp.AddByPlaneAndOffset = _cap_wp

            doc.Assets = types.SimpleNamespace(
                Item=lambda _n: (_ for _ in ()).throw(KeyError("new")),
                Add=lambda atype, lib, name: (
                    recorded_assets.append((atype, lib, name))
                    or {
                        "generic_diffuse": types.SimpleNamespace(Value=None),
                        "generic_transparency": types.SimpleNamespace(Value=None),
                    }
                ),
            )
            return doc

    app = _FakeInvBugCheck()
    tpl = tmp_path / "d.idw"
    tpl.write_text("idw", encoding="utf-8")

    # Even if .ipt passed with mode='assembly', output enforces .iam
    res_iam = export_inventor(d_small, output_path=tmp_path / "wrong.ipt", mode="assembly", inv_app=app)
    assert res_iam.ok and res_iam.part_path.endswith(".iam")

    res_s = export_inventor(d_small, output_path=tmp_path / "small.ipt", drawing_template=tpl, inv_app=app)
    assert res_s.ok
    assert any(a[0] == 104193 for a in recorded_assets)
    assert not any(abs(off) < 1e-6 for off in recorded_offsets), "Zero-offset WorkPlane should reuse base_plane"
    assert "tpl_12290.ipt" in recorded_tpls

    res_l = export_inventor(d_large, output_path=tmp_path / "large.ipt", drawing_template=tpl, inv_app=app)
    assert res_l.ok
    assert len(recorded_scales) >= 4
    assert recorded_scales[0] > recorded_scales[2]


def test_solidedge_refplanes_zero_neg_offset_and_scale(tmp_path: Path):
    from crate_engine.cad.solidedge_com import _extrude_body_solidedge
    from crate_engine.cad.spec import ExtrusionProfile, CadBodySpec

    d = _sample_notched_diagonal_design()
    d_large = design_crate(JobSpec(job_no="SE-L", product_length_in=120, product_width_in=60, product_height_in=72))

    rp_calls: list[tuple[int, float, int]] = []
    view_scales: list[float] = []

    class _FakeSECheck(_FakeSolidEdgeApp):
        def Add(self, progid, tpl=""):
            doc = super().Add(progid, tpl)
            if "DraftDocument" in progid:
                doc.ActiveSheet.DrawingViews.AddPartView = lambda _l, _v, sc, *_r: view_scales.append(sc)
                return doc
            orig_rp = doc.RefPlanes.AddParallelByDistance
            def _cap_rp(bp, d_m, side, n):
                rp_calls.append((bp.id, d_m, side))
                return orig_rp(bp, d_m, side, n)
            doc.RefPlanes.AddParallelByDistance = _cap_rp
            return doc

    se = _FakeSECheck()
    tpl = tmp_path / "ansi.dft"
    tpl.write_text("dft", encoding="utf-8")
    res = export_solidedge(d, output_path=tmp_path / "se.par", drawing_template=tpl, se_app=se)
    assert res.ok
    # No zero-distance parallel refplane calls; all distances positive
    assert rp_calls and all(d_m > 0.0 for _, d_m, _ in rp_calls)

    res_l = export_solidedge(d_large, output_path=tmp_path / "se_l.par", drawing_template=tpl, se_app=se)
    assert res_l.ok
    assert view_scales[0] > view_scales[4]

    # Verify exact RefPlane indices (Z=1, X=2, Y=3) and negative offset side=2
    test_doc = se.Add("SolidEdge.PartDocument")
    rp_calls.clear()
    for axis, start_in, exp_idx, exp_side in [("X", 5.0, 2, 1), ("Y", -4.0, 3, 2), ("Z", 0.0, 1, 0)]:
        prof = ExtrusionProfile(axis=axis, start_in=start_in, depth_in=1.5, loop_2d_in=[(0, 0), (1, 0), (1, 1), (0, 1)])
        body = CadBodySpec(member_id=f"T-{axis}", group="Skid", folder="Skids", vertices_in=[], faces=[], normals=[], color_rgb=(200, 150, 100), is_panel=False, transparency=0.0, profile="2x4", cut_length_in=1.5, description="test")
        _extrude_body_solidedge(test_doc, body, prof)
    assert (2, pytest.approx(5.0 * 0.0254), 1) in rp_calls
    assert (3, pytest.approx(4.0 * 0.0254), 2) in rp_calls
    assert len(rp_calls) == 2  # Z=0.0 reused base_rp!


def test_autocad_positive_extrude_measurement_and_iso_view(tmp_path: Path):
    d = _sample_notched_diagonal_design()
    vars_set: dict[str, int] = {}
    moves: list = []
    vp_dirs: list = []

    fake = _FakeAutoCADApp(region_fail=False)
    orig_add_doc = fake._add_doc

    def _wrapped_doc():
        doc = orig_add_doc()
        doc.SetVariable = lambda k, v: vars_set.__setitem__(k, v)
        doc.ActiveViewport = types.SimpleNamespace(Direction=None)
        orig_ext = doc.ModelSpace.AddExtrudedSolid
        def _cap_ext(reg, h, taper):
            s = orig_ext(reg, h, taper)
            s.Move = lambda p1, p2: moves.append((p1, p2))
            return s
        doc.ModelSpace.AddExtrudedSolid = _cap_ext
        # Return negative Y normal so Move triggers too
        doc.ModelSpace.AddRegion = lambda _l: [types.SimpleNamespace(Normal=(0, -1, 0), Delete=lambda: None)]
        orig_save = doc.SaveAs
        def _cap_save(p):
            vp_dirs.append(doc.ActiveViewport.Direction)
            return orig_save(p)
        doc.SaveAs = _cap_save
        return doc

    fake._add_doc = _wrapped_doc
    fake.Documents.Add = _wrapped_doc
    res = export_autocad(d, output_path=tmp_path / "acad_mm.dwg", units="mm", acad_app=fake)
    assert res.ok
    assert vars_set.get("INSUNITS") == 4
    assert vars_set.get("MEASUREMENT") == 1
    assert fake.extruded and all(s.h > 0.0 for s in fake.extruded)
    assert moves  # negative normal triggered translation
    assert vp_dirs and tuple(getattr(vp_dirs[0], "value", vp_dirs[0])) == (1.0, -1.0, 1.0)


def test_rhino_v7_bytes_and_brep_extrusions(tmp_path: Path):
    d = _sample_notched_diagonal_design()
    raw_v7 = render_rhino_3dm_bytes(d, units="in")
    loaded = rhino3dm.File3dm.FromByteArray(raw_v7)
    assert loaded.ArchiveVersion == 70

    out = tmp_path / "solid_skids.3dm"
    res = export_rhino_3dm(d, output_path=out, units="in")
    assert res.ok
    model = rhino3dm.File3dm.Read(str(out))
    # Every body (including notched skids and mitered diagonals) should be a valid Brep, not Mesh
    assert all(isinstance(obj.Geometry, rhino3dm.Brep) for obj in model.Objects)


def test_freecad_macro_pruning_sanitized_names_and_notes(tmp_path: Path):
    import os
    import time
    from crate_engine.cad.freecad_builder import _prune_stale_open_macros, export_freecad

    stale = tmp_path / "crate_designer_open_old123.FCMacro"
    fresh = tmp_path / "crate_designer_open_new123.FCMacro"
    stale.write_text("# stale", encoding="utf-8")
    fresh.write_text("# fresh", encoding="utf-8")
    old_ts = time.time() - 48 * 3600
    os.utime(stale, (old_ts, old_ts))
    assert _prune_stale_open_macros(tmp_path, max_age_hours=24.0) == 1
    assert not stale.exists() and fresh.exists()

    worker_src = (Path(__file__).resolve().parent.parent / "crate_engine" / "cad" / "_freecad_worker.py").read_text(encoding="utf-8")
    assert 're.sub(r"[^A-Za-z0-9_]", "_"' in worker_src

    d = design_crate(JobSpec(job_no="FC-NOTE"))
    def _runner(argv):
        Path(argv[3]).write_bytes(b"PK\x03\x04mock")
        res = {"ok": True, "status": "OK", "freecad_version": "1.1", "fcstd_path": argv[3], "built_count": 50, "failed_count": 0, "bom_sheet_created": True, "drawing_created": True, "warnings": [], "errors": []}
        return 0, f"FREECAD_RESULT:{json.dumps(res)}\n", ""

    res = export_freecad(d, output_path=tmp_path / "note.FCStd", runner=_runner)
    assert res.ok and res.status == "OK" and res.warnings == []
    assert any("Keep Updated" in n for n in res.notes)


def test_obj_translucent_panels_and_step_distinct_axes(tmp_path: Path):
    import re
    from crate_engine.cad import export_obj, render_step_text

    d = _sample_stackable_closed_design()
    obj_p, mtl_p = export_obj(d, tmp_path / "crate_closed.obj")
    mtl_txt = mtl_p.read_text(encoding="utf-8")
    assert "d 0.5500" in mtl_txt
    assert "d 1.0000" in mtl_txt
    assert obj_p.is_file()

    step_txt = render_step_text(d, units="mm", assembly=True)
    idts = re.findall(r"ITEM_DEFINED_TRANSFORMATION\('','',#(\d+),#(\d+)\)", step_txt)
    assert idts
    for g_ax, root_ax in idts:
        assert g_ax != root_ax
