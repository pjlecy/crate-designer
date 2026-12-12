"""Tests for 3D B-rep geometry, STEP/DXF/STL/OBJ/XLSX exporters, CLI, and SolidWorks COM."""
from __future__ import annotations

import json
import re
import struct
from pathlib import Path

from openpyxl import load_workbook

from crate_engine import JobSpec, design_crate
from crate_engine.cad import (
    build_solid_primitives,
    export_dxf,
    export_obj,
    export_solidworks,
    export_step,
    export_stl,
    render_step_text,
)
from crate_engine.cli import main as cli_main
from crate_engine.io_xlsx import export_xlsx, import_sw_bom


def _euler_characteristic(body) -> int:
    edges = set()
    for loop in body.faces:
        for i in range(len(loop)):
            a, b = loop[i], loop[(i + 1) % len(loop)]
            edges.add((min(a, b), max(a, b)))
    return len(body.vertices) - len(edges) + len(body.faces)


def test_geometry3d_ref_a_and_notched_skid():
    d = design_crate(JobSpec())
    bodies = build_solid_primitives(d, sw_y_up=True)
    non_notch = [r for r in d.placement_rows if r.group.lower() != "notch"]
    assert len(bodies) == len(non_notch)
    assert len(bodies) > 40

    xs = [v[0] for b in bodies for v in b.vertices]
    ys = [v[1] for b in bodies for v in b.vertices]
    zs = [v[2] for b in bodies for v in b.vertices]
    assert abs((max(xs) - min(xs)) - d.geom.od_l) < 1e-3
    assert abs((max(ys) - min(ys)) - d.geom.od_h) < 1e-3
    assert abs((max(zs) - min(zs)) - d.geom.od_w) < 1e-3
    assert abs(min(ys)) < 1e-4
    assert abs(min(zs) + d.geom.od_w) < 1e-4

    # 4-way solid skid notch geometry + Euler topology check
    d4 = design_crate(
        JobSpec(
            product_length_in=84.0,
            product_width_in=42.0,
            product_height_in=48.0,
            opt_skid="4x4",
            opt_fork_entry="4-way",
        )
    )
    bodies4 = build_solid_primitives(d4, sw_y_up=True)
    skids4 = [b for b in bodies4 if b.group.lower() == "skid"]
    assert skids4
    # A 4-way solid 4x4 skid has 2 fork notches -> 2 end 12-gons + 12 quads = 14 faces
    assert len(skids4[0].faces) == 14
    for b in bodies4:
        assert _euler_characteristic(b) == 2
        tris = b.triangles()
        assert len(tris) >= 12
    # Volume of notched skid equals un-notched box minus 2 notches (9.0 x 1.5 x 3.5 each)
    bmin, bmax = skids4[0].bbox()
    box_vol = (bmax[0] - bmin[0]) * (bmax[1] - bmin[1]) * (bmax[2] - bmin[2])
    expected_notch_vol = 2.0 * (d4.config.notch_width or 9.0) * (d4.config.notch_depth or 1.5) * 3.5
    assert abs((box_vol - skids4[0].signed_volume()) - expected_notch_vol) < 0.05


def test_step_export_ap214_valid(tmp_path: Path):
    d4 = design_crate(
        JobSpec(
            product_length_in=84.0,
            product_width_in=42.0,
            product_height_in=48.0,
            opt_skid="4x4",
            opt_fork_entry="4-way",
        )
    )
    step_path = tmp_path / "crate_4way.step"
    export_step(d4, step_path, units="mm")
    txt = step_path.read_text(encoding="utf-8")

    assert txt.startswith("ISO-10303-21;")
    assert txt.strip().endswith("END-ISO-10303-21;")
    assert "AUTOMOTIVE_DESIGN" in txt
    assert "SI_UNIT(.MILLI.,.METRE.)" in txt
    assert "COLOUR_RGB(" in txt
    assert "NEXT_ASSEMBLY_USAGE_OCCURRENCE(" in txt
    assert "CONTEXT_DEPENDENT_SHAPE_REPRESENTATION(" in txt
    assert "SURFACE_STYLE_TRANSPARENT(0.45)" in txt
    assert "PRODUCT('Skids','Skids'" in txt
    assert "PRODUCT('Panels','Panels'" in txt

    non_notch = [r for r in d4.placement_rows if r.group.lower() != "notch"]
    assert txt.count("MANIFOLD_SOLID_BREP(") == len(non_notch)

    # Every referenced #id is defined
    defined = set(int(m) for m in re.findall(r"^#(\d+)=", txt, flags=re.MULTILINE))
    referenced = set(int(m) for m in re.findall(r"#(\d+)\b", txt))
    assert referenced.issubset(defined)

    # Inch mode + flat single-part mode work cleanly too
    txt_in = render_step_text(d4, units="in", assembly=False)
    assert "CONVERSION_BASED_UNIT('INCH'" in txt_in
    assert "NEXT_ASSEMBLY_USAGE_OCCURRENCE(" not in txt_in
    assert txt_in.count("MANIFOLD_SOLID_BREP(") == len(non_notch)


def test_dxf_export_sheets_and_pallet_only(tmp_path: Path):
    d = design_crate(JobSpec())
    dxf_path = tmp_path / "sheets.dxf"
    export_dxf(d, dxf_path)
    txt = dxf_path.read_text(encoding="utf-8")
    assert "SECTION" in txt and "ENTITIES" in txt and txt.strip().endswith("EOF")

    total_sheets = sum(r.sheets_count for r in d.panel_nest.values())
    total_cuts = sum(len(s.cuts) for r in d.panel_nest.values() for s in r.sheets)
    assert txt.count("\nSHEET_OUTLINE\n") >= total_sheets + 1  # layer def + polylines/vertices
    assert txt.count("\nCUT_PIECES\n") >= total_cuts + 1

    # Pallet only (no panels) writes valid DXF note
    dp = design_crate(JobSpec(product_length_in=48, product_width_in=40, product_height_in=36, wall_material="(none)", lid_material="(none)"))
    dxf_p = tmp_path / "pallet.dxf"
    export_dxf(dp, dxf_p)
    assert "No sheet panels" in dxf_p.read_text(encoding="utf-8")


def test_stl_and_obj_exports(tmp_path: Path):
    d = design_crate(JobSpec())
    bodies = build_solid_primitives(d)
    expected_tris = sum(len(b.triangles()) for b in bodies)

    stl_bin = tmp_path / "crate.stl"
    export_stl(d, stl_bin, binary=True)
    raw = stl_bin.read_bytes()
    tri_cnt = struct.unpack("<I", raw[80:84])[0]
    assert tri_cnt == expected_tris
    assert len(raw) == 84 + 50 * tri_cnt

    stl_asc = tmp_path / "crate_ascii.stl"
    export_stl(d, stl_asc, binary=False, units="mm")
    asc_txt = stl_asc.read_text(encoding="utf-8")
    assert asc_txt.startswith("solid ")
    assert asc_txt.count("facet normal ") == expected_tris
    assert asc_txt.strip().endswith("endsolid crate_ascii")

    obj_path = tmp_path / "crate.obj"
    obj_out, mtl_out = export_obj(d, obj_path)
    assert obj_out.is_file() and mtl_out.is_file()
    obj_txt = obj_out.read_text(encoding="utf-8")
    mtl_txt = mtl_out.read_text(encoding="utf-8")
    assert "mtllib crate.mtl" in obj_txt
    assert "newmtl mat_" in mtl_txt


def test_xlsx_export_and_sw_bom_import(tmp_path: Path):
    d = design_crate(JobSpec(job_no="J-900", customer="Acme", product="Pump"))
    xlsx_path = tmp_path / "crate.xlsx"
    export_xlsx(d, xlsx_path)

    wb = load_workbook(xlsx_path, data_only=True)
    assert wb.sheetnames == ["Summary", "BOM", "Cut Plan", "Purchase Summary"]
    summary_vals = [str(c or "") for row in wb["Summary"].iter_rows(values_only=True) for c in row]
    assert "J-900" in summary_vals
    wb.close()

    # Round-trip SW BOM CSV import
    bom_csv = tmp_path / "sw_bom.csv"
    bom_csv.write_text(
        "Description,Profile,Length,Width,Height,Qty\n"
        "Skid,2x6,40.0,,,3\n"
        "Side panel,OSB 7/16,,48.0,32.0,2\n",
        encoding="utf-8",
    )
    lum, pan = import_sw_bom(bom_csv)
    assert len(lum) == 1 and lum[0].profile == "2x6" and lum[0].qty == 3
    assert len(pan) == 1 and pan[0].material == "OSB 7/16" and pan[0].qty == 2


# --- Mock SolidWorks COM Harness (Happy Path + SW 2024 Fallback + Save Fail) ---


class _MockBody:
    def __init__(self, dims=(1.0, 1.0, 1.0), vol_m3=0.01, name=""):
        self.dims = dims
        self.vol_m3 = vol_m3
        self.Name = name
        self.MaterialPropertyValues2 = None

    def GetBodyBox(self):
        return (0.0, 0.0, 0.0, self.dims[0], self.dims[1], self.dims[2])

    def ApplyTransform(self, _xform):
        return True

    def GetMassProperties(self, _opts):
        return (0.0, 0.0, 0.0, 0.0, 0.0, self.vol_m3)

    def Operations2(self, _op, tool, _err):
        new_vol = max(1e-6, self.vol_m3 - (tool.vol_m3 * 0.5))
        return (_MockBody(self.dims, vol_m3=new_vol, name=self.Name),)


class _MockModeler:
    def __init__(self, fail_box=False):
        self.fail_box = fail_box

    def CreateBodyFromBox3(self, bd):
        if self.fail_box:
            return None
        vals = getattr(bd, "value", bd)
        vol = vals[6] * vals[7] * vals[8]
        return _MockBody((vals[6], vals[7], vals[8]), vol_m3=vol)


class _MockMath:
    def CreateTransform(self, arr):
        return arr


class _MockFeat:
    def __init__(self, name="Feat"):
        self.Name = name
        self._body = _MockBody(name=name)

    def GetBodies(self):
        return [self._body]


class _MockPart:
    def __init__(self, save_ok=True):
        self.save_ok = save_ok
        self.saved_paths = []
        self.cfb_opts = []
        self.extrude_calls = []
        self.sketch_lines = []
        self.live_bodies: list[_MockBody] = []
        self.zoom_called = False
        self.view_called = False
        self.redraw_called = False
        self.custom_props = {}
        self.folders_created = []
        self.cut_list_updated = False
        self.sketch_events = []

        extrude_calls = self.extrude_calls
        sketch_lines = self.sketch_lines
        saved_paths = self.saved_paths
        custom_props = self.custom_props
        folders_created = self.folders_created
        sketch_events = self.sketch_events

        class _SkMgr:
            def __init__(self):
                self.AddToDB = False
                self.DisplayWhenAdded = True

            def InsertSketch(self, val):
                sketch_events.append(("InsertSketch", self.AddToDB, self.DisplayWhenAdded, val))

            def CreateCornerRectangle(self, *a):
                sketch_events.append(("Rect", self.AddToDB, self.DisplayWhenAdded))

            def CreateLine(self, *coords):
                sketch_lines.append(coords)

        self.SketchManager = _SkMgr()

        def _ext3(*args):
            extrude_calls.append(args)
            return _MockFeat("Extrude")

        def _make_folder(_kind):
            f = _MockFeat(f"Folder_{len(folders_created) + 1}")
            folders_created.append(f)
            return f

        self.FeatureManager = type(
            "FM",
            (),
            {
                "FeatureExtrusion3": staticmethod(_ext3),
                "InsertWeldmentFeature": lambda *a: None,
                "InsertFeatureTreeFolder2": staticmethod(_make_folder),
            },
        )()

        def _ext_save3(_s, p, *_):
            if save_ok:
                saved_paths.append(p)
            return save_ok

        def _add_prop(_s, k, _t, v, _o):
            custom_props[k] = v
            return 0

        self.Extension = type(
            "Ext",
            (),
            {
                "SelectByID2": lambda *a: True,
                "SaveAs3": _ext_save3,
                "CustomPropertyManager": lambda *a: type("CPM", (), {"Add3": _add_prop})(),
            },
        )()

    def ClearSelection2(self, *_):
        return None

    def FirstFeature(self):
        part = self
        return type(
            "SolidFolder",
            (),
            {
                "GetTypeName2": lambda *_: "SolidBodyFolder",
                "GetSpecificFeature2": lambda *_: type(
                    "IBF",
                    (),
                    {
                        "SetAutomaticCutList": lambda *_: None,
                        "UpdateCutList": lambda *_: setattr(part, "cut_list_updated", True),
                    },
                )(),
                "GetNextFeature": lambda *_: None,
            },
        )()

    def ForceRebuild3(self, *_):
        return True

    def CreateFeatureFromBody3(self, _body, _upd, opt):
        self.cfb_opts.append(opt)
        feat = _MockFeat("Body")
        # Return a NEW distinct live body handle so tests verify GetBodies2 vs temp body
        self.live_bodies.append(_MockBody(name=f"Body_{len(self.live_bodies) + 1}"))
        return feat

    def GetBodies2(self, *_):
        # Assign feature names onto live bodies after SaveAs simulation
        for idx, bd in enumerate(self.live_bodies):
            if idx < len(self._feat_names):
                bd.Name = self._feat_names[idx]
        return list(self.live_bodies)

    def GraphicsRedraw2(self):
        self.redraw_called = True

    def ShowNamedView2(self, *_):
        self.view_called = True

    def ViewZoomtofit2(self):
        self.zoom_called = True

    def SaveAs4(self, path, *_):
        if self.save_ok:
            self.saved_paths.append(path)
        return self.save_ok

    def Save3(self, *_):
        return self.save_ok


class _MockSwApp:
    def __init__(self, fail_box=False, save_ok=True, draw_save_ok=True, pref_part="", pref_draw=""):
        self.Visible = False
        self.modeler = _MockModeler(fail_box=fail_box)
        self.math = _MockMath()
        self.part = _MockPart(save_ok=save_ok)
        self.part._feat_names = []
        self.draw_saves = []
        self.draw_views_requested = []
        self.closed_docs = []
        self.setup_sheet_calls = []
        self.new_doc_calls = []
        self.draw_save_ok = draw_save_ok
        self.pref_part = pref_part
        self.pref_draw = pref_draw

        orig_cfb3 = self.part.CreateFeatureFromBody3

        def _tracked_cfb3(body, upd, opt):
            f = orig_cfb3(body, upd, opt)
            self.part._feat_names.append(None)
            part = self.part

            class _NamedFeat(_MockFeat):
                def __init__(self, inner):
                    self._idx = len(part._feat_names) - 1
                    super().__init__(inner.Name)

                @property
                def Name(self):
                    return part._feat_names[self._idx] or "Body"

                @Name.setter
                def Name(self, val):
                    part._feat_names[self._idx] = val

                def Select2(self, *_):
                    return True

            return _NamedFeat(f)

        self.part.CreateFeatureFromBody3 = _tracked_cfb3

    def GetOpenDocumentByName(self, path):
        return type("OpenDoc", (), {"GetTitle": lambda *_: Path(path).name})()

    def CloseDoc(self, title):
        self.closed_docs.append(title)

    def RevisionNumber(self):
        return "32.1.0"  # SW 2024

    def GetUserPreferenceStringValue(self, pref_id):
        if pref_id == 8:
            return self.pref_part
        if pref_id == 10:
            return self.pref_draw
        return ""

    def NewPart(self):
        return self.part

    def NewDocument(self, tpl, *_):
        self.new_doc_calls.append(tpl)
        draw_saves = self.draw_saves
        setup_sheet_calls = self.setup_sheet_calls
        draw_save_ok = self.draw_save_ok
        use_sheet_scales = []
        rebuilt = []
        return type(
            "DrawDoc",
            (),
            {
                "GetCurrentSheet": lambda *_: type(
                    "Sh",
                    (),
                    {
                        "GetProperties": lambda *__: [0, 0, 0, 0, 0, 0.4318, 0.2794],
                        "GetName": lambda *__: "Sheet1",
                    },
                )(),
                "SetupSheet6": lambda _s, *args: setup_sheet_calls.append(args) or True,
                "CreateDrawViewFromModelView3": lambda _s, _p, view_name, *_rest: (
                    self.draw_views_requested.append(view_name),
                    type(
                        "V",
                        (),
                        {
                            "Position": None,
                            "UseSheetScale": 1,
                            "ScaleDecimal": 1.0,
                            "GetOutline": lambda *__: [0, 0, 0.2, 0.15],
                        },
                    )(),
                )[1],
                "ForceRebuild3": lambda *_: rebuilt.append(True) or True,
                "Extension": type("Ext", (), {"SaveAs3": lambda _s, p, *_: (draw_saves.append(p) or True) if draw_save_ok else False})(),
                "_rebuilt": rebuilt,
                "_scales": use_sheet_scales,
            },
        )()

    def GetModeler(self):
        return self.modeler

    def GetMathUtility(self):
        return self.math


def test_solidworks_com_happy_2024_fallback_and_drawing(tmp_path: Path, monkeypatch):
    from fastapi.testclient import TestClient
    from crate_app.server import create_app

    d4 = design_crate(
        JobSpec(
            product_length_in=84.0,
            product_width_in=42.0,
            product_height_in=48.0,
            opt_skid="4x4",
            opt_fork_entry="4-way",
            diagonal_bracing="Yes",
        )
    )
    tpl = tmp_path / "crate.drwdot"
    tpl.write_text("mock", encoding="utf-8")

    # 1. Happy path with 4-way notches + mitered diagonals + drawing + stale .prtdot fallback
    sw_ok = _MockSwApp(fail_box=False, save_ok=True, pref_part=str(tmp_path / "missing.prtdot"))
    res_ok = export_solidworks(d4, output_path=tmp_path / "happy.SLDPRT", drawing_template=tpl, sw_app=sw_ok)
    assert res_ok.ok and res_ok.status == "OK"
    assert res_ok.notch_ok_count > 0 and res_ok.notch_fail_count == 0
    assert res_ok.drawing_path.endswith(".SLDDRW")
    assert len(sw_ok.draw_saves) == 1
    assert sw_ok.draw_views_requested == ["*Front", "*Top", "*Right", "*Isometric"]
    assert "happy.SLDPRT" in sw_ok.closed_docs and "happy.SLDDRW" in sw_ok.closed_docs
    assert len(sw_ok.part.folders_created) >= 5
    assert sw_ok.part.cut_list_updated is True
    assert all(opt == 0 for opt in sw_ok.part.cfb_opts)
    assert all(bd.MaterialPropertyValues2 is not None for bd in sw_ok.part.live_bodies)
    # Panels have 45% transparency (index 7); lumber bodies have 0.0
    panel_mats = [bd.MaterialPropertyValues2 for bd in sw_ok.part.live_bodies if str(bd.Name).lower().startswith("pan")]
    frame_mats = [bd.MaterialPropertyValues2 for bd in sw_ok.part.live_bodies if str(bd.Name).lower().startswith("ski")]
    assert panel_mats and all(abs(getattr(m, "value", m)[7] - 0.45) < 1e-6 for m in panel_mats)
    assert frame_mats and all(abs(getattr(m, "value", m)[7] - 0.0) < 1e-6 for m in frame_mats)
    assert sw_ok.part.redraw_called and sw_ok.part.view_called and sw_ok.part.zoom_called
    assert "ProductWeightInfo" in sw_ok.part.custom_props
    assert "TareWeightLb" not in sw_ok.part.custom_props

    # 2. SW 2024 CreateBodyFromBox3 returns None -> extrude fallback with AddToDB=True & open sketch for FeatureExtrusion3
    sw_fb = _MockSwApp(fail_box=True, save_ok=True)
    res_fb = export_solidworks(d4, output_path=tmp_path / "fb_diag.SLDPRT", sw_app=sw_fb)
    assert res_fb.ok and res_fb.failed_count == 0
    assert res_fb.extrude_fallback_count == res_fb.built_count
    assert any(args[20] == 0 for args in sw_fb.part.extrude_calls)
    assert len(sw_fb.part.sketch_lines) > 0  # diagonals extruded via CreateLine polygons
    # Each extruded body issues exactly 1 InsertSketch(True) (before extrude) with AddToDB=True & DisplayWhenAdded=False
    insert_ev = [e for e in sw_fb.part.sketch_events if e[0] == "InsertSketch"]
    assert len(insert_ev) == res_fb.built_count
    assert all(e[1] is True and e[2] is False for e in insert_ev)
    assert sw_fb.part.SketchManager.AddToDB is False
    assert sw_fb.part.SketchManager.DisplayWhenAdded is True

    # 3. .slddrt sheet format uses SetupSheet6 with default .drwdot, and warns when default .drwdot missing
    drt = tmp_path / "shop.slddrt"
    drt.write_text("mock-drt", encoding="utf-8")
    sw_drt = _MockSwApp(fail_box=False, save_ok=True, pref_draw=str(tpl))
    res_drt = export_solidworks(design_crate(JobSpec()), output_path=tmp_path / "drt.SLDPRT", drawing_template=drt, sw_app=sw_drt)
    assert res_drt.ok and res_drt.drawing_path.endswith(".SLDDRW")
    assert len(sw_drt.setup_sheet_calls) == 1

    sw_drt_nodrw = _MockSwApp(fail_box=False, save_ok=True, pref_draw="")
    res_nodrw = export_solidworks(design_crate(JobSpec()), output_path=tmp_path / "nodrw.SLDPRT", drawing_template=drt, sw_app=sw_drt_nodrw)
    assert res_nodrw.ok and res_nodrw.drawing_path == "" and res_nodrw.warnings

    # 4. Drawing SaveAs3 returning False yields empty drawing_path + warning
    sw_dsf = _MockSwApp(fail_box=False, save_ok=True, draw_save_ok=False)
    res_dsf = export_solidworks(design_crate(JobSpec()), output_path=tmp_path / "dsf.SLDPRT", drawing_template=tpl, sw_app=sw_dsf)
    assert res_dsf.ok and res_dsf.drawing_path == "" and any("Failed to save SolidWorks drawing" in w for w in res_dsf.warnings)

    # 5. Save failure marks FAILED (and does not call Save3 on unsaved doc)
    sw_fail = _MockSwApp(fail_box=False, save_ok=False)
    res_fail = export_solidworks(design_crate(JobSpec()), output_path=tmp_path / "fail.SLDPRT", sw_app=sw_fail)
    assert not res_fail.ok and res_fail.status == "FAILED"
    assert any("error=" in e for e in res_fail.errors)

    # 6. API /api/export/solidworks normalizes relative output_path & boolean string visible
    captured = {}

    def fake_export_sw(design, output_path=None, drawing_template=None, visible=True):
        captured["out"] = Path(output_path)
        captured["visible"] = visible
        from crate_engine.cad.solidworks_com import SolidWorksResult
        return SolidWorksResult(ok=True, status="OK", part_path=str(output_path), built_count=57)

    monkeypatch.setattr("crate_app.server.export_solidworks", fake_export_sw)
    client = TestClient(create_app(workspace_dir=tmp_path))
    r_api = client.post(
        "/api/export/solidworks",
        json={"job": {"product_length_in": 56.125, "product_width_in": 31.125, "product_height_in": 33}, "output_path": "Exports/my_part", "visible": "false"},
    )
    assert r_api.status_code == 200
    assert captured["out"].resolve() == (tmp_path / "Exports" / "my_part.SLDPRT").resolve()
    assert captured["visible"] is False


def test_solidworks_color_boundary_and_registry(tmp_path: Path):
    from fastapi.testclient import TestClient
    from crate_app.server import create_app
    from crate_engine.cad import build_cad_spec, get_cad_backend, list_cad_backends
    from crate_engine.cad.solidworks_com import _resolve_color_spec

    cmap = {
        "imported1": ((10, 20, 30), False),
        "imported10": ((200, 210, 220), True),
    }
    assert _resolve_color_spec("imported1", cmap) == ((10, 20, 30), False)
    assert _resolve_color_spec("imported10", cmap) == ((200, 210, 220), True)
    assert _resolve_color_spec("body[imported10]", cmap) == ((200, 210, 220), True)
    assert _resolve_color_spec("imported100", cmap) is None

    d_diag = design_crate(JobSpec(product_length_in=84, product_width_in=42, product_height_in=48, diagonal_bracing="Yes"))
    spec = build_cad_spec(d_diag, sw_y_up=False)
    diag_bom_cuts = {round(l.cut_in, 4) for l in d_diag.lumber_bom if "diagonal" in l.desc.lower()}
    diag_spec_cuts = {round(b.cut_length_in, 4) for b in spec.bodies if b.group == "Diag"}
    assert diag_spec_cuts.issubset(diag_bom_cuts)
    assert "Skids" in spec.folders and "Panels" in spec.folders

    backends = {b.id: b for b in list_cad_backends()}
    assert {"solidworks", "freecad", "step_assembly"}.issubset(backends)
    assert backends["step_assembly"].available is True
    step_res = get_cad_backend("step_assembly").build(d_diag, tmp_path / "reg.step")
    assert step_res["ok"] and Path(step_res["path"]).is_file()

    client = TestClient(create_app(workspace_dir=tmp_path))
    rb = client.get("/api/cad/backends")
    assert rb.status_code == 200
    assert len(rb.json()["backends"]) >= 3


def test_cli_subcommands(tmp_path: Path, capsys):
    job_out = tmp_path / "job.json"
    rc = cli_main(["design", "-L", "56.125", "-W", "31.125", "-H", "33", "--json", "--save-job", str(job_out)])
    assert rc == 0
    out_json = json.loads(capsys.readouterr().out)
    assert out_json["bodies"] > 40 and job_out.is_file()

    for cmd, ext in [
        ("export-step", "out.step"),
        ("export-dxf", "out.dxf"),
        ("export-stl", "out.stl"),
        ("export-obj", "out.obj"),
        ("export-xlsx", "out.xlsx"),
    ]:
        p = tmp_path / ext
        assert cli_main([cmd, "--job", str(job_out), "--out", str(p)]) == 0
        assert p.is_file() and p.stat().st_size > 100
