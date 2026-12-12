"""Command-line interface for headless crate engineering and CAD/XLSX exports."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Sequence

from .cad import (
    export_autocad,
    export_dxf,
    export_dxf_3d,
    export_freecad,
    export_inventor,
    export_obj,
    export_rhino_3dm,
    export_solidedge,
    export_solidworks,
    export_step,
    export_stl,
    list_cad_backends,
)
from .catalog import num_txt
from .engine import design_crate
from .io_export import load_job_json, save_job_json, write_placement_csv
from .io_xlsx import export_xlsx
from .models import CrateDesign, JobSpec


def _add_design_args(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--job", type=Path, help="Load an existing Jobs/*.json file")
    parser.add_argument("-L", "--length", type=float, help="Product length (in)")
    parser.add_argument("-W", "--width", type=float, help="Product width (in)")
    parser.add_argument("-H", "--height", type=float, help="Product height (in)")
    parser.add_argument("--weight", type=str, help="Product weight (lb, or 'under 500' / '500-1500' / 'over 1500')")
    parser.add_argument("--air-gap", type=float, help="All-around air gap (in)")
    parser.add_argument("--top-gap", type=float, help="Top gap (in)")
    parser.add_argument("--bottom-gap", type=float, help="Bottom cushion gap (in)")
    parser.add_argument("--wall-mat", type=str, help="Wall sheathing material")
    parser.add_argument("--lid-mat", type=str, help="Lid sheathing material")
    parser.add_argument("--skid", type=str, help="Skid build option")
    parser.add_argument("--fork-entry", type=str, help="Fork entry ('2-way' or '4-way')")
    parser.add_argument("--runners", type=str, help="Runners ('No' or 'Yes')")
    parser.add_argument("--lay-down", action="store_true", help="Allow lay-down reorientation")


def _job_from_args(args: argparse.Namespace) -> JobSpec:
    job = load_job_json(args.job)[0] if getattr(args, "job", None) else JobSpec()
    if args.length is not None:
        job.product_length_in = args.length
    if args.width is not None:
        job.product_width_in = args.width
    if args.height is not None:
        job.product_height_in = args.height
    if args.weight is not None:
        job.product_weight_lb = args.weight
    if args.air_gap is not None:
        job.air_gap_in = args.air_gap
    if args.top_gap is not None:
        job.top_gap_in = args.top_gap
    if args.bottom_gap is not None:
        job.bottom_cushion_gap_in = args.bottom_gap
    if args.wall_mat is not None:
        job.wall_material = args.wall_mat
    if args.lid_mat is not None:
        job.lid_material = args.lid_mat
    if args.skid is not None:
        job.opt_skid = args.skid
    if args.fork_entry is not None:
        job.opt_fork_entry = args.fork_entry
    if args.runners is not None:
        job.opt_runners = args.runners
    if getattr(args, "lay_down", False):
        job.allow_lay_down = True
    return job


def _summary_payload(d: CrateDesign) -> dict:
    g = d.geom
    return {
        "failed": d.failed,
        "status": d.status_short,
        "t10_level": d.t10_level,
        "t10_message": d.t10_message,
        "od_in": [g.od_l, g.od_w, g.od_h],
        "internal_in": [g.l, g.w, g.h],
        "pallet_only": g.pallet_only,
        "tier": g.tier,
        "boards": d.purchase.total_boards,
        "sheets": d.purchase.total_sheets,
        "board_feet": round(d.purchase.total_board_feet, 2),
        "total_cost": round(d.purchase.total_cost, 2),
        "bodies": len([r for r in d.placement_rows if r.group.lower() != "notch"]),
    }


def _run_design_or_die(args: argparse.Namespace) -> CrateDesign:
    d = design_crate(_job_from_args(args))
    if d.failed:
        print(f"ERROR: {d.t10_message}", file=sys.stderr)
        raise SystemExit(2)
    return d


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="crate-designer",
        description="Crate Designer headless engine, CAD exporter, and studio launcher",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_des = sub.add_parser("design", help="Compute crate BOM, nesting, and cost summary")
    _add_design_args(p_des)
    p_des.add_argument("--json", action="store_true", help="Output JSON summary")
    p_des.add_argument("--save-job", type=Path, help="Save job JSON v4 to path")
    p_des.add_argument("--csv", type=Path, help="Write sw_placement.csv to path")

    p_step = sub.add_parser("export-step", help="Export universal multi-body AP214 STEP")
    _add_design_args(p_step)
    p_step.add_argument("--out", type=Path, required=True, help="Output .step file")
    p_step.add_argument("--units", choices=("mm", "in"), default="mm")
    p_step.add_argument("--z-up", action="store_true", help="Use crate Z-up coords instead of SW Y-up")

    p_dxf = sub.add_parser("export-dxf", help="Export 2D DXF R12 sheet nesting diagram")
    _add_design_args(p_dxf)
    p_dxf.add_argument("--out", type=Path, required=True, help="Output .dxf file")

    p_dxf3d = sub.add_parser("export-dxf3d", help="Export 3D layered DXF R12 solid mesh")
    _add_design_args(p_dxf3d)
    p_dxf3d.add_argument("--out", type=Path, required=True, help="Output .dxf file")
    p_dxf3d.add_argument("--units", choices=("in", "mm"), default="in")

    p_rhino = sub.add_parser("export-rhino", help="Export native Rhino 7/8 .3dm model")
    _add_design_args(p_rhino)
    p_rhino.add_argument("--out", type=Path, required=True, help="Output .3dm file")
    p_rhino.add_argument("--units", choices=("in", "mm"), default="in")
    p_rhino.add_argument("--open", action="store_true", help="Open the resulting .3dm in Rhino GUI")

    p_stl = sub.add_parser("export-stl", help="Export 3D STL mesh")
    _add_design_args(p_stl)
    p_stl.add_argument("--out", type=Path, required=True, help="Output .stl file")
    p_stl.add_argument("--ascii", action="store_true", help="Write ASCII STL instead of binary")
    p_stl.add_argument("--units", choices=("in", "mm"), default="in")

    p_obj = sub.add_parser("export-obj", help="Export 3D Wavefront OBJ + MTL")
    _add_design_args(p_obj)
    p_obj.add_argument("--out", type=Path, required=True, help="Output .obj file")
    p_obj.add_argument("--units", choices=("in", "mm"), default="in")

    p_xlsx = sub.add_parser("export-xlsx", help="Export Excel .xlsx workbook")
    _add_design_args(p_xlsx)
    p_xlsx.add_argument("--out", type=Path, required=True, help="Output .xlsx file")

    p_sw = sub.add_parser("export-sw", help="Build SolidWorks .SLDPRT (and optional .SLDDRW) via COM")
    _add_design_args(p_sw)
    p_sw.add_argument("--out", type=Path, required=True, help="Output .SLDPRT path")
    p_sw.add_argument("--drawing-template", type=Path, help="Optional .drwdot / .slddrt template")
    p_sw.add_argument("--headless", action="store_true", help="Keep SolidWorks window hidden")

    p_fc = sub.add_parser("export-freecad", help="Build native FreeCAD .FCStd assembly, BOM spreadsheet & drawing")
    _add_design_args(p_fc)
    p_fc.add_argument("--out", type=Path, required=True, help="Output .FCStd path")
    p_fc.add_argument("--no-groups", action="store_true", help="Do not create Tree View group folders")
    p_fc.add_argument("--no-bom", action="store_true", help="Skip embedded BOM_Cut_List spreadsheet")
    p_fc.add_argument("--no-drawing", action="store_true", help="Skip TechDraw 2D drawing page")
    p_fc.add_argument("--drawing-template", type=Path, help="Optional TechDraw .svg template")
    p_fc.add_argument("--open", action="store_true", help="Open the resulting .FCStd in FreeCAD GUI")

    p_inv = sub.add_parser("export-inventor", help="Build Autodesk Inventor .IPT / .IAM via COM")
    _add_design_args(p_inv)
    p_inv.add_argument("--out", type=Path, required=True, help="Output .ipt or .iam path")
    p_inv.add_argument("--mode", choices=("part", "assembly"), default="part")
    p_inv.add_argument("--drawing-template", type=Path, help="Optional .idw drawing template")
    p_inv.add_argument("--headless", action="store_true", help="Keep Inventor window hidden")

    p_se = sub.add_parser("export-solidedge", help="Build Siemens Solid Edge .PAR via COM")
    _add_design_args(p_se)
    p_se.add_argument("--out", type=Path, required=True, help="Output .par path")
    p_se.add_argument("--drawing-template", type=Path, help="Optional .dft draft template")
    p_se.add_argument("--headless", action="store_true", help="Keep Solid Edge window hidden")

    p_acad = sub.add_parser("export-autocad", help="Build AutoCAD / BricsCAD 3D .DWG via COM")
    _add_design_args(p_acad)
    p_acad.add_argument("--out", type=Path, required=True, help="Output .dwg path")
    p_acad.add_argument("--units", choices=("in", "mm"), default="in")
    p_acad.add_argument("--headless", action="store_true", help="Keep AutoCAD window hidden")

    p_lcad = sub.add_parser("list-cad", help="List available CAD auto-builders and universal formats")
    p_lcad.add_argument("--json", action="store_true", help="Output backend capabilities as JSON")

    p_srv = sub.add_parser("serve", help="Launch Crate Designer standalone web/desktop app")
    p_srv.add_argument("--host", default="127.0.0.1")
    p_srv.add_argument("--port", type=int, default=8765)
    p_srv.add_argument("--no-browser", action="store_true")
    p_srv.add_argument("--desktop", action="store_true", help="Use pywebview desktop window if installed")
    p_srv.add_argument("--workspace", type=Path, help="Workspace directory holding Jobs/ and Exports/")

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    if args.command == "serve":
        from crate_app.desktop import default_workspace_dir, load_preferences
        from crate_app.server import run_server

        ws = args.workspace
        if ws is None:
            base_ws = default_workspace_dir()
            saved_ws = str(load_preferences(base_ws).get("workspace_dir") or "").strip()
            ws = Path(saved_ws) if saved_ws and Path(saved_ws).is_dir() else base_ws

        run_server(
            host=args.host,
            port=args.port,
            open_browser=not args.no_browser,
            desktop=args.desktop,
            workspace_dir=ws,
        )
        return 0

    if args.command == "list-cad":
        backends = list_cad_backends()
        if args.json:
            from dataclasses import asdict

            print(json.dumps([asdict(b) for b in backends], indent=2))
        else:
            for b in backends:
                status = "READY" if b.available else "NOT DETECTED"
                print(f"{b.id:15s} {b.file_ext:8s} [{status:12s}] {b.name} — {b.mode}")
        return 0

    if args.command == "design":
        if args.json:
            d = design_crate(_job_from_args(args))
            if d.failed:
                print(json.dumps(_summary_payload(d), indent=2))
                return 2
        else:
            d = _run_design_or_die(args)
        if args.save_job:
            save_job_json(d, args.save_job)
        if args.csv:
            write_placement_csv(d.placement_rows, args.csv)
        if args.json:
            print(json.dumps(_summary_payload(d), indent=2))
        else:
            g = d.geom
            print(f"OD: {num_txt(g.od_l)} x {num_txt(g.od_w)} x {num_txt(g.od_h)} in")
            print(d.t10_message)
            print(f"Summary: {d.status_short}")
        return 0

    d = _run_design_or_die(args)
    if args.command == "export-step":
        out = export_step(d, args.out, units=args.units, y_up=not args.z_up)
        print(f"Wrote STEP: {out}")
        return 0
    if args.command == "export-dxf":
        out = export_dxf(d, args.out)
        print(f"Wrote DXF: {out}")
        return 0
    if args.command == "export-dxf3d":
        out = export_dxf_3d(d, args.out, units=args.units)
        print(f"Wrote 3D DXF: {out}")
        return 0
    if args.command == "export-rhino":
        res = export_rhino_3dm(d, output_path=args.out, units=args.units, open_in_gui=args.open)
        print(json.dumps(res.__dict__, indent=2))
        return 0 if res.ok else 1
    if args.command == "export-stl":
        out = export_stl(d, args.out, binary=not args.ascii, units=args.units)
        print(f"Wrote STL: {out}")
        return 0
    if args.command == "export-obj":
        obj_out, mtl_out = export_obj(d, args.out, units=args.units)
        print(f"Wrote OBJ+MTL: {obj_out}, {mtl_out}")
        return 0
    if args.command == "export-xlsx":
        out = export_xlsx(d, args.out)
        print(f"Wrote XLSX: {out}")
        return 0
    if args.command == "export-sw":
        res = export_solidworks(
            d,
            output_path=args.out,
            drawing_template=args.drawing_template,
            visible=not args.headless,
        )
        print(json.dumps(res.__dict__, indent=2))
        return 0 if res.ok else 1
    if args.command == "export-freecad":
        res = export_freecad(
            d,
            output_path=args.out,
            create_groups=not args.no_groups,
            include_bom_sheet=not args.no_bom,
            include_drawing=not args.no_drawing,
            drawing_template=args.drawing_template,
            open_in_gui=args.open,
        )
        print(json.dumps(res.__dict__, indent=2))
        return 0 if res.ok else 1
    if args.command == "export-inventor":
        res = export_inventor(
            d,
            output_path=args.out,
            mode=args.mode,
            drawing_template=args.drawing_template,
            visible=not args.headless,
        )
        print(json.dumps(res.__dict__, indent=2))
        return 0 if res.ok else 1
    if args.command == "export-solidedge":
        res = export_solidedge(
            d,
            output_path=args.out,
            drawing_template=args.drawing_template,
            visible=not args.headless,
        )
        print(json.dumps(res.__dict__, indent=2))
        return 0 if res.ok else 1
    if args.command == "export-autocad":
        res = export_autocad(
            d,
            output_path=args.out,
            units=args.units,
            visible=not args.headless,
        )
        print(json.dumps(res.__dict__, indent=2))
        return 0 if res.ok else 1

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
