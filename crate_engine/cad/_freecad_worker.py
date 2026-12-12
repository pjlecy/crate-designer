"""Headless FreeCAD worker script executed by freecadcmd.exe.

Usage: freecadcmd.exe _freecad_worker.py <payload.json> <output.FCStd>
Prints one summary line: FREECAD_RESULT:{...}
"""
from __future__ import annotations

import json
import os
import re
import sys
from pathlib import Path


def _group_folder_name(group: str) -> str:
    g = (group or "").strip().lower()
    if g == "skid":
        return "Skids"
    if g == "stringer":
        return "Stringers"
    if g in ("deck", "deckfiller"):
        return "Deck"
    if g.startswith("panel"):
        return "Panels"
    if g.startswith("side"):
        return "Side_Walls"
    if g.startswith("end"):
        return "End_Walls"
    if g.startswith("lid"):
        return "Lid"
    return "Braces_Runners"


def _find_techdraw_template(FreeCAD, explicit: str) -> str | None:
    if explicit and Path(explicit).is_file():
        return explicit
    res_dir = Path(FreeCAD.getResourceDir()) / "Mod" / "TechDraw" / "Templates"
    for rel in (
        Path("ASME") / "ANSIB_Landscape.svg",
        Path("ASME") / "ANSIA_Landscape.svg",
        Path("Default_Template_A4_Landscape.svg"),
    ):
        cand = res_dir / rel
        if cand.is_file():
            return str(cand)
    for found in res_dir.rglob("*Landscape*.svg"):
        return str(found)
    return None


def _build_solid(FreeCAD, Part, body: dict):
    verts_mm = [FreeCAD.Vector(float(v[0]), float(v[1]), float(v[2])) for v in body["vertices"]]
    faces = []
    for loop in body["faces"]:
        pts = [verts_mm[int(i)] for i in loop]
        pts.append(pts[0])
        wire = Part.makePolygon(pts)
        faces.append(Part.Face(wire))
    shell = Part.makeShell(faces)
    if not shell.isClosed():
        try:
            shell.sewShape()
        except Exception:
            pass
    solid = Part.makeSolid(shell)
    if solid.Volume < 0:
        solid.reverse()
    if not solid.isValid():
        solid.fix(1e-4, 1e-4, 1e-4)
    return solid


def _sheet_cell_text(val: object) -> str:
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return str(val)
    s = "" if val is None else str(val)
    if s.startswith(("=", "+", "-", "@")):
        return "'" + s
    return s


def _populate_spreadsheet(doc, payload: dict) -> bool:
    sheet = doc.addObject("Spreadsheet::Sheet", "BOM_Cut_List")
    row = 1

    def put(vals):
        nonlocal row
        for c_idx, val in enumerate(vals):
            col = chr(ord("A") + c_idx)
            sheet.set(f"{col}{row}", _sheet_cell_text(val))
        row += 1

    job = payload.get("job") or {}
    od = payload.get("od_in") or [0, 0, 0]
    put(["CRATE DESIGNER - BOM & PURCHASE SUMMARY"])
    put(["Job No", job.get("job_no") or "(unassigned)", "Customer", job.get("customer") or "", "Product", job.get("product") or ""])
    put(["Outside Dims (in)", f"{od[0]:g} x {od[1]:g} x {od[2]:g}", "Status", payload.get("status_short") or ""])
    put([])

    put(["LUMBER BOM", "Profile", "Cut (in)", "Qty", "Notes"])
    for ln in payload.get("lumber_bom") or []:
        put([ln.get("desc", ""), ln.get("profile", ""), round(float(ln.get("cut_in", 0)), 4), ln.get("qty", 0), ln.get("note", "")])
    put([])

    put(["PANEL BOM", "Material", "W (in)", "H (in)", "Qty", "Notes"])
    for pn in payload.get("panel_bom") or []:
        put([pn.get("desc", ""), pn.get("material", ""), round(float(pn.get("w_in", 0)), 4), round(float(pn.get("h_in", 0)), 4), pn.get("qty", 0), pn.get("note", "")])
    put([])

    hw = payload.get("hardware_bom") or []
    if hw:
        put(["HARDWARE BOM", "Qty", "Notes"])
        for h in hw:
            put([h.get("item", ""), h.get("qty") if h.get("qty") is not None else "", h.get("note", "")])
        put([])

    purch = payload.get("purchase") or {}
    put(["PURCHASE ORDER", "Item", "Size", "Qty", "Unit Cost ($)", "Extended ($)"])
    for pl in purch.get("lines") or []:
        uc = "TBD" if (pl.get("is_tbd") or pl.get("unit_cost") is None) else f"{float(pl['unit_cost']):.2f}"
        ec = "TBD" if (pl.get("is_tbd") or pl.get("extended_cost") is None) else f"{float(pl['extended_cost']):.2f}"
        put([str(pl.get("kind", "")).title(), pl.get("item", ""), pl.get("size_label", ""), pl.get("qty", 0), uc, ec])
    put(["TOTAL", "", f"{float(purch.get('total_board_feet', 0)):.1f} BF", "", "", f"{float(purch.get('total_cost', 0)):.2f}"])
    return True


def _template_dims_mm(tpl_obj, tpl_path: str) -> tuple[float, float]:
    """Read template page width & height in mm (with SVG attribute fallback)."""
    try:
        w_val = float(getattr(getattr(tpl_obj, "Width", None), "Value", 0.0) or 0.0)
        h_val = float(getattr(getattr(tpl_obj, "Height", None), "Value", 0.0) or 0.0)
        if w_val > 50.0 and h_val > 50.0:
            return w_val, h_val
    except Exception:
        pass
    try:
        import re as _re

        txt = Path(tpl_path).read_text(encoding="utf-8", errors="ignore")[:2048]
        mw = _re.search(r'\bwidth=["\']([0-9.]+)\s*mm', txt, _re.I)
        mh = _re.search(r'\bheight=["\']([0-9.]+)\s*mm', txt, _re.I)
        if mw and mh:
            return float(mw.group(1)), float(mh.group(1))
    except Exception:
        pass
    return 431.8, 279.4


def _adaptive_techdraw_layout(page_w: float, page_h: float, od_in: list[float]) -> tuple[float, float, float, float, float]:
    """Compute proportional (scale, proj_x, proj_y, iso_x, iso_y) fitting any landscape sheet."""
    max_mm = max(254.0, max(float(x) for x in (od_in or [60.0, 40.0, 40.0])) * 25.4)
    scale = min(0.25, max(0.015, (0.30 * min(page_w, page_h)) / max_mm))
    proj_x = 0.34 * page_w
    proj_y = 0.50 * page_h
    iso_x = 0.77 * page_w
    iso_y = 0.62 * page_h
    return scale, proj_x, proj_y, iso_x, iso_y


def _add_techdraw_page(FreeCAD, doc, feature_objs: list, payload: dict, tpl_explicit: str) -> tuple[bool, list[str]]:
    warns: list[str] = []
    tpl_path = _find_techdraw_template(FreeCAD, tpl_explicit)
    if not tpl_path:
        return False, ["No TechDraw SVG template found in FreeCAD installation."]

    try:
        page = doc.addObject("TechDraw::DrawPage", "Drawing_Sheet")
        tpl = doc.addObject("TechDraw::DrawSVGTemplate", "Template")
        tpl.Template = tpl_path
        page.Template = tpl
        try:
            doc.recompute()
        except Exception:
            pass

        page_w, page_h = _template_dims_mm(tpl, tpl_path)
        od = payload.get("od_in") or [60.0, 40.0, 40.0]
        scale, proj_x, proj_y, iso_x, iso_y = _adaptive_techdraw_layout(page_w, page_h, od)

        proj = doc.addObject("TechDraw::DrawProjGroup", "Ortho_Views")
        page.addView(proj)
        proj.Source = feature_objs
        proj.ScaleType = "Custom"
        proj.Scale = scale
        proj.X = proj_x
        proj.Y = proj_y
        proj.addProjection("Front")
        proj.addProjection("Top")
        proj.addProjection("Right")

        iso = doc.addObject("TechDraw::DrawViewPart", "Iso_View")
        iso.Source = feature_objs
        iso.Direction = FreeCAD.Vector(1, -1, 1)
        iso.ScaleType = "Custom"
        iso.Scale = scale * 0.9
        iso.X = iso_x
        iso.Y = iso_y
        page.addView(iso)
        return True, warns
    except Exception as exc:
        warns.append(f"TechDraw sheet skipped: {exc}")
        return False, warns


def main() -> int:
    env_payload = os.environ.get("CRATE_FC_PAYLOAD", "").strip()
    env_output = os.environ.get("CRATE_FC_OUTPUT", "").strip()
    if env_payload and env_output:
        payload_path = Path(env_payload)
        out_fcstd = Path(env_output)
    else:
        args = [a for a in sys.argv[1:] if not a.startswith("-")]
        if len(args) < 2:
            args = sys.argv[-2:]
        payload_path = Path(args[0])
        out_fcstd = Path(args[1])

    payload = json.loads(payload_path.read_text(encoding="utf-8"))
    opts = payload.get("options") or {}
    create_groups = bool(opts.get("create_groups", True))
    include_bom = bool(opts.get("include_bom_sheet", True))
    include_drawing = bool(opts.get("include_drawing", True))
    tpl_explicit = str(opts.get("drawing_template") or "")

    import FreeCAD
    import Part

    fc_ver = ".".join(str(x) for x in FreeCAD.Version()[:3])
    doc = FreeCAD.newDocument("CrateDesign")

    folders = {}
    built = 0
    failed = 0
    solids = []
    feature_objs = []
    warnings: list[str] = []
    errors: list[str] = []

    for body in payload.get("bodies") or []:
        mid = str(body.get("id") or f"BODY_{built + 1}")
        grp = str(body.get("group") or "Crate")
        try:
            solid = _build_solid(FreeCAD, Part, body)
            safe_name = re.sub(r"[^A-Za-z0-9_]", "_", mid) or f"BODY_{built + 1}"
            if safe_name[0].isdigit():
                safe_name = f"M_{safe_name}"
            feat = doc.addObject("Part::Feature", safe_name)
            feat.Label = f"{mid} {body.get('desc', '')}".strip()
            feat.Shape = solid
            feat.addProperty("App::PropertyString", "MemberID", "Crate", "Member ID").MemberID = mid
            feat.addProperty("App::PropertyString", "CrateGroup", "Crate", "Group").CrateGroup = grp
            feat.addProperty("App::PropertyString", "Profile", "Crate", "Lumber/Sheet Profile").Profile = str(body.get("profile") or "")
            feat.addProperty("App::PropertyString", "Description", "Crate", "Description").Description = str(body.get("desc") or "")
            feat.addProperty("App::PropertyFloat", "CutLengthIn", "Crate", "Cut length (in)").CutLengthIn = float(body.get("length_in") or 0.0)
            rgb = body.get("color") or [205, 172, 122]
            feat.addProperty("App::PropertyString", "ColorRGB", "Crate", "RGB Color").ColorRGB = f"{rgb[0]},{rgb[1]},{rgb[2]}"
            feat.addProperty("App::PropertyBool", "IsPanel", "Crate", "Sheathing panel").IsPanel = bool(body.get("is_panel"))

            if getattr(FreeCAD, "GuiUp", False) and hasattr(feat, "ViewObject"):
                feat.ViewObject.ShapeColor = (rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0)
                if body.get("is_panel"):
                    feat.ViewObject.Transparency = 45

            if create_groups:
                fname = str(body.get("folder") or _group_folder_name(grp))
                if fname not in folders:
                    folders[fname] = doc.addObject("App::DocumentObjectGroup", fname)
                folders[fname].addObject(feat)

            solids.append(solid)
            feature_objs.append(feat)
            built += 1
        except Exception as exc:
            failed += 1
            errors.append(f"{mid}: {exc}")

    bom_ok = False
    if include_bom:
        try:
            bom_ok = _populate_spreadsheet(doc, payload)
        except Exception as exc:
            warnings.append(f"Spreadsheet skipped: {exc}")

    drw_ok = False
    if include_drawing and feature_objs:
        drw_ok, drw_warns = _add_techdraw_page(FreeCAD, doc, feature_objs, payload, tpl_explicit)
        warnings.extend(drw_warns)

    doc.recompute()
    for obj in doc.Objects:
        if obj.isDerivedFrom("TechDraw::DrawPage"):
            try:
                obj.KeepUpdated = False
            except Exception:
                pass
    out_fcstd.parent.mkdir(parents=True, exist_ok=True)
    doc.saveAs(str(out_fcstd))

    status = "FAILED" if built == 0 else ("PARTIAL" if (failed > 0 or warnings) else "OK")
    result = {
        "ok": status != "FAILED",
        "status": status,
        "freecad_version": fc_ver,
        "fcstd_path": str(out_fcstd),
        "built_count": built,
        "failed_count": failed,
        "bom_sheet_created": bom_ok,
        "drawing_created": drw_ok,
        "warnings": warnings,
        "errors": errors,
    }
    print("FREECAD_RESULT:" + json.dumps(result))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
elif os.environ.get("CRATE_FC_PAYLOAD"):
    main()
