"""FastAPI backend serving the offline Crate Designer SPA, Jobs, Stock, and CAD exports."""
from __future__ import annotations

import asyncio
import csv
import io
import json
import math
import re
import socket
import sys
import threading
import webbrowser
import zipfile
from dataclasses import asdict, fields
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import uvicorn
from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles

from crate_engine.cad.geometry3d import build_solid_primitives
from crate_engine.catalog import OPTION_LABELS, OPTION_LISTS
from crate_engine.engine import design_crate
from crate_engine.io_export import PLACEMENT_HEADERS, job_to_dict, load_job_json
from crate_engine.models import (
    CrateDesign,
    JobSpec,
    LumberStockItem,
    SheetStockItem,
    ShopConfig,
    StockCatalog,
)
from .desktop import (
    _append_ext_preserve_stem,
    _sanitize_stem,
    add_recent_job,
    atomic_write_json,
    default_workspace_dir,
    delete_saved_design,
    launch_desktop_app,
    load_branding,
    load_preferences,
    load_saved_designs,
    save_branding,
    save_preferences,
    save_saved_design,
)

_LAZY_CAD_EXPORTS: dict[str, tuple[str, str]] = {
    "export_solidworks": ("crate_engine.cad.solidworks_com", "export_solidworks"),
    "export_freecad": ("crate_engine.cad.freecad_builder", "export_freecad"),
    "open_in_freecad_gui": ("crate_engine.cad.freecad_builder", "open_in_freecad_gui"),
    "is_solidworks_available": ("crate_engine.cad.solidworks_com", "is_solidworks_available"),
    "is_freecad_available": ("crate_engine.cad.freecad_builder", "is_freecad_available"),
    "find_freecad_cmd": ("crate_engine.cad.freecad_builder", "find_freecad_cmd"),
}


def __getattr__(name: str) -> Any:
    spec = _LAZY_CAD_EXPORTS.get(name)
    if spec is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    from importlib import import_module

    mod = import_module(spec[0])
    val = getattr(mod, spec[1])
    globals()[name] = val
    return val


STATIC_DIR = (
    Path(getattr(sys, "_MEIPASS")) / "crate_app" / "static"
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS")
    else Path(__file__).resolve().parent / "static"
)


def _safe_filename(raw: str, default: str = "crate_design", ext: str = "") -> str:
    stem = _sanitize_stem(raw, default=default)
    if ext:
        return _append_ext_preserve_stem(Path(stem), ext).name
    return stem


def _parse_float(v: Any, name: str) -> float:
    try:
        num = float(v)
    except (TypeError, ValueError) as exc:
        raise HTTPException(status_code=422, detail=f"Invalid number for '{name}': {v!r}") from exc
    if not math.isfinite(num):
        raise HTTPException(status_code=422, detail=f"Non-finite number for '{name}': {v!r}")
    return num


def _parse_units(v: Any, default: str = "in") -> str:
    u = str(v or default).strip().lower()
    if u not in ("in", "mm"):
        raise HTTPException(status_code=422, detail=f"Unsupported units '{v}'; expected 'in' or 'mm'")
    return u


def _resolve_safe_output_path(
    raw_out: str,
    ws: Path,
    default_path: Path,
    allowed_exts: tuple[str, ...],
    remap_exts: dict[str, str] | None = None,
) -> Path:
    s = (raw_out or "").strip()
    if not s:
        return default_path
    if s in (".", ".."):
        raise HTTPException(status_code=400, detail="Invalid output_path")
    cand = Path(s)
    if not cand.name:
        raise HTTPException(status_code=400, detail="Invalid output_path: empty filename")
    ws_res = ws.resolve()
    if cand.is_absolute():
        target = cand.resolve()
    else:
        target = (ws_res / cand).resolve()
        try:
            target.relative_to(ws_res)
        except ValueError as exc:
            raise HTTPException(status_code=400, detail="Relative output_path cannot escape workspace") from exc

    sfx = target.suffix.lower()
    allowed_l = {e.lower() for e in allowed_exts}
    if remap_exts and sfx in remap_exts:
        target = target.with_suffix(remap_exts[sfx])
    elif not sfx or re.fullmatch(r"\.\d+", sfx):
        target = _append_ext_preserve_stem(target, allowed_exts[0])
    elif sfx not in allowed_l:
        raise HTTPException(
            status_code=400,
            detail=f"Invalid file extension '{target.suffix}'; expected {', '.join(allowed_exts)}",
        )
    return target


def _resolve_open_cad_path(raw_path: str, ws: Path, allowed_exts: tuple[str, ...]) -> Path:
    s = (raw_path or "").strip()
    if not s or s in (".", ".."):
        raise HTTPException(status_code=400, detail="Invalid file path")
    cand = Path(s)
    ws_res = ws.resolve()
    if cand.is_absolute():
        target = cand.resolve()
    else:
        target = (ws_res / cand).resolve()
        try:
            target.relative_to(ws_res)
        except ValueError as exc:
            raise HTTPException(status_code=400, detail="Relative path cannot escape workspace") from exc
    if allowed_exts and target.suffix.lower() not in {e.lower() for e in allowed_exts}:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{target.suffix}'; expected {', '.join(allowed_exts)}",
        )
    return target


def _parse_bool(v: Any) -> bool:
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(v)
    s = str(v).strip().lower()
    if s in ("false", "no", "n", "off", "0", ""):
        return False
    if s in ("true", "yes", "y", "on", "1"):
        return True
    raise HTTPException(status_code=422, detail=f"Invalid boolean value: {v!r}")


async def _read_json(request: Request) -> dict[str, Any]:
    ctype = (request.headers.get("content-type") or "").strip().lower()
    if ctype and "application/json" not in ctype:
        raise HTTPException(status_code=415, detail="Content-Type must be application/json")
    try:
        data = await request.json()
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Invalid JSON body: {exc}") from exc
    if not isinstance(data, dict):
        raise HTTPException(status_code=422, detail="JSON body must be an object")
    return data


def _job_from_payload(data: Any) -> JobSpec:
    if data is not None and not isinstance(data, dict):
        raise HTTPException(status_code=422, detail="'job' must be a JSON object")
    base = asdict(JobSpec())
    if data:
        valid = {f.name for f in fields(JobSpec)}
        for k, v in data.items():
            if k not in valid:
                continue
            if k in ("product_length_in", "product_width_in", "product_height_in", "air_gap_in", "bottom_cushion_gap_in", "kerf_in"):
                base[k] = _parse_float(v, k) if v not in ("", None) else 0.0
            elif k == "top_gap_in":
                base[k] = _parse_float(v, k) if v not in ("", None) else None
            elif k == "allow_lay_down":
                base[k] = _parse_bool(v)
            elif k == "product_weight_lb":
                base[k] = None if v in ("", None) else v
            else:
                base[k] = "" if v is None else str(v)
    return JobSpec(**base)


def _config_from_payload(data: Any) -> ShopConfig:
    if data is not None and not isinstance(data, dict):
        raise HTTPException(status_code=422, detail="'config' must be a JSON object")
    cfg = ShopConfig.rev_af_defaults()
    if not data:
        return cfg
    valid = {f.name: f for f in fields(ShopConfig)}
    for k, v in data.items():
        if k not in valid or k == "sw_colors":
            continue
        cur = getattr(cfg, k)
        if isinstance(cur, bool):
            setattr(cfg, k, _parse_bool(v))
        elif isinstance(cur, str):
            setattr(cfg, k, "" if v is None else str(v))
        else:
            if v in ("", None):
                setattr(cfg, k, None)
            else:
                setattr(cfg, k, _parse_float(v, k))
    if "sw_colors" in data and data["sw_colors"] is not None:
        if not isinstance(data["sw_colors"], dict):
            raise HTTPException(status_code=422, detail="'config.sw_colors' must be an object")
        cfg.sw_colors = {str(ck): str(cv) for ck, cv in data["sw_colors"].items()}
    return cfg


def _catalog_from_payload(data: Any, workspace_dir: Path, *, strict: bool = False) -> StockCatalog:
    if data is not None:
        if not isinstance(data, dict):
            raise HTTPException(status_code=422, detail="'catalog' must be a JSON object")
        raw_lum = data.get("lumber")
        raw_sh = data.get("sheets")
        if raw_lum is None:
            raw_lum = []
        if raw_sh is None:
            raw_sh = []
        if not isinstance(raw_lum, list) or not isinstance(raw_sh, list):
            raise HTTPException(status_code=422, detail="'catalog.lumber' and 'catalog.sheets' must be arrays")
        lum: list[LumberStockItem] = []
        for idx, r in enumerate(raw_lum):
            if not isinstance(r, dict):
                raise HTTPException(status_code=422, detail=f"'catalog.lumber[{idx}]' must be an object")
            prof = str(r.get("profile") or "").strip()
            length_in = _parse_float(r.get("length_in") or 0.0, "lumber.length_in")
            if strict:
                if not prof:
                    raise HTTPException(status_code=422, detail=f"Lumber row #{idx + 1}: profile cannot be blank")
                if length_in <= 0:
                    raise HTTPException(status_code=422, detail=f"Lumber row #{idx + 1}: length must be > 0")
            elif not prof or length_in <= 0:
                continue
            uc = _parse_float(r["unit_cost"], "lumber.unit_cost") if r.get("unit_cost") not in ("", None) else None
            if uc is not None:
                if uc < 0:
                    raise HTTPException(status_code=422, detail=f"Lumber row #{idx + 1}: unit_cost cannot be negative")
                if uc == 0:
                    uc = None
            lum.append(
                LumberStockItem(
                    profile=prof,
                    length_in=length_in,
                    active=_parse_bool(r.get("active", True)),
                    supplier=str(r.get("supplier") or ""),
                    notes=str(r.get("notes") or ""),
                    unit_cost=uc,
                    grade=str(r.get("grade") or ""),
                )
            )
        sh: list[SheetStockItem] = []
        for idx, r in enumerate(raw_sh):
            if not isinstance(r, dict):
                raise HTTPException(status_code=422, detail=f"'catalog.sheets[{idx}]' must be an object")
            mat = str(r.get("material") or "").strip()
            w_in = _parse_float(r.get("width_in") or 0.0, "sheets.width_in")
            h_in = _parse_float(r.get("height_in") or 0.0, "sheets.height_in")
            if strict:
                if not mat:
                    raise HTTPException(status_code=422, detail=f"Sheet row #{idx + 1}: material cannot be blank")
                if w_in <= 0 or h_in <= 0:
                    raise HTTPException(status_code=422, detail=f"Sheet row #{idx + 1}: width and height must be > 0")
            elif not mat or w_in <= 0 or h_in <= 0:
                continue
            uc = _parse_float(r["unit_cost"], "sheets.unit_cost") if r.get("unit_cost") not in ("", None) else None
            if uc is not None:
                if uc < 0:
                    raise HTTPException(status_code=422, detail=f"Sheet row #{idx + 1}: unit_cost cannot be negative")
                if uc == 0:
                    uc = None
            sh.append(
                SheetStockItem(
                    material=mat,
                    width_in=w_in,
                    height_in=h_in,
                    active=_parse_bool(r.get("active", True)),
                    supplier=str(r.get("supplier") or ""),
                    notes=str(r.get("notes") or ""),
                    unit_cost=uc,
                )
            )
        if strict and not lum and not sh:
            raise HTTPException(status_code=422, detail="Stock catalog cannot be empty; keep at least one item or reset defaults")
        return StockCatalog(lumber=lum, sheets=sh)

    override_path = workspace_dir / "stock_catalog.json"
    if override_path.is_file():
        try:
            raw = json.loads(override_path.read_text(encoding="utf-8"))
            return _catalog_from_payload(raw, workspace_dir)
        except Exception:
            pass
    return StockCatalog.rev_af_defaults()


def serialize_design(design: CrateDesign) -> dict[str, Any]:
    """Serialize a CrateDesign plus 3D viewer bodies for the SPA."""
    payload = asdict(design)
    # Trim oversized raw members/panels duplicates where placement_rows + BOM cover UI needs
    viewer_bodies = [
        b.to_viewer_dict() for b in build_solid_primitives(design.placement_rows, sw_y_up=True)
    ]
    dns_job = (design.job.do_not_stack or "").strip().lower() == "yes"
    dns_cfg = (design.config.do_not_stack or "").strip().lower() == "yes"
    dns_rule = "DO NOT" in (design.rules.stack_stat or "").upper()
    payload["viewer_bodies"] = viewer_bodies
    payload["do_not_stack_banner"] = bool(dns_job or dns_cfg or dns_rule)
    return payload


def design_from_payload(body: dict[str, Any], workspace_dir: Path) -> CrateDesign:
    job = _job_from_payload(body.get("job"))
    cfg = _config_from_payload(body.get("config"))
    cat = _catalog_from_payload(body.get("catalog"), workspace_dir)
    compute_eff = bool(body.get("compute_efficiency", True))
    return design_crate(job, config=cfg, catalog=cat, compute_efficiency=compute_eff)


_design_from_body = design_from_payload


def create_app(workspace_dir: Path | str | None = None) -> FastAPI:
    """Create the Crate Designer FastAPI application."""
    init_ws = Path(workspace_dir).resolve() if workspace_dir else default_workspace_dir()

    app = FastAPI(title="Crate Designer Studio", version="0.4.0")
    app.state.workspace_dir = init_ws
    app.state.on_workspace_change = None
    app.state.cad_backends_cache = None

    @app.middleware("http")
    async def _local_origin_guard(request: Request, call_next):
        if request.method in ("POST", "PUT", "PATCH", "DELETE"):
            origin = (request.headers.get("origin") or "").strip()
            if origin:
                host = (urlparse(origin).hostname or "").lower()
                if host not in ("127.0.0.1", "localhost", "::1"):
                    return Response(
                        content='{"detail":"Cross-origin request forbidden"}',
                        status_code=403,
                        media_type="application/json",
                    )
        return await call_next(request)

    if STATIC_DIR.is_dir():
        app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

    @app.get("/api/health")
    async def health_check() -> dict[str, bool]:
        return {"ok": True}

    def _ws() -> Path:
        return Path(app.state.workspace_dir)

    def _jobs_dir() -> Path:
        return _ws() / "Jobs"

    def _exports_dir() -> Path:
        return _ws() / "Exports"

    @app.get("/", include_in_schema=False)
    async def index() -> FileResponse:
        return FileResponse(STATIC_DIR / "index.html")

    def _summarize_cad_backends() -> dict[str, Any]:
        from crate_engine.cad.registry import list_cad_backends

        raw = list_cad_backends()
        dicts = [asdict(b) for b in raw]
        sw_avail = any(b.id == "solidworks" and b.available for b in raw)
        fc_info = next((b for b in raw if b.id == "freecad"), None)
        return {
            "backends": dicts,
            "sw_available": sw_avail,
            "fc_available": bool(fc_info and fc_info.available),
            "fc_cmd": str(fc_info.executable if fc_info else ""),
        }

    @app.get("/api/defaults")
    async def get_defaults() -> dict[str, Any]:
        ws = _ws()
        cat = _catalog_from_payload(None, ws)
        job_def = JobSpec()
        cfg_def = ShopConfig.rev_af_defaults()
        initial_des = serialize_design(
            design_crate(job_def, config=cfg_def, catalog=cat, compute_efficiency=True)
        )
        cad_cache = app.state.cad_backends_cache
        return {
            "job": asdict(job_def),
            "config": asdict(cfg_def),
            "catalog": asdict(cat),
            "option_lists": OPTION_LISTS,
            "option_labels": OPTION_LABELS,
            "sw_available": cad_cache["sw_available"] if cad_cache else False,
            "fc_available": cad_cache["fc_available"] if cad_cache else False,
            "fc_cmd": cad_cache["fc_cmd"] if cad_cache else "",
            "cad_backends": cad_cache["backends"] if cad_cache else [],
            "cad_probing": cad_cache is None,
            "branding": load_branding(ws),
            "preferences": load_preferences(ws),
            "saved_designs": load_saved_designs(ws),
            "workspace_dir": str(ws),
            "initial_design": initial_des,
        }

    @app.get("/api/cad/backends")
    async def get_cad_backends(refresh: bool = False) -> dict[str, Any]:
        if refresh or app.state.cad_backends_cache is None:
            app.state.cad_backends_cache = await asyncio.to_thread(_summarize_cad_backends)
        return app.state.cad_backends_cache

    @app.post("/api/workspace")
    async def set_workspace(request: Request) -> dict[str, Any]:
        body = await _read_json(request)
        raw_dir = str(body.get("workspace_dir") or "").strip()
        if not raw_dir:
            raise HTTPException(status_code=422, detail="workspace_dir is required")
        raw_path = Path(raw_dir)
        if ".." in raw_path.parts:
            raise HTTPException(status_code=400, detail="workspace_dir cannot contain '..' segments")
        new_ws = raw_path.resolve()
        new_ws.mkdir(parents=True, exist_ok=True)
        app.state.workspace_dir = new_ws
        hook = getattr(app.state, "on_workspace_change", None)
        if callable(hook):
            hook(new_ws)
        return {
            "workspace_dir": str(new_ws),
            "catalog": asdict(_catalog_from_payload(None, new_ws)),
            "branding": load_branding(new_ws),
            "preferences": load_preferences(new_ws),
            "saved_designs": load_saved_designs(new_ws),
        }

    @app.get("/api/branding")
    async def get_branding() -> dict[str, Any]:
        return load_branding(_ws())

    @app.post("/api/branding")
    async def post_branding(request: Request) -> dict[str, Any]:
        body = await _read_json(request)
        try:
            return save_branding(_ws(), body)
        except ValueError as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc

    @app.get("/api/preferences")
    async def get_preferences() -> dict[str, Any]:
        return load_preferences(_ws())

    @app.post("/api/preferences")
    async def post_preferences(request: Request) -> dict[str, Any]:
        body = await _read_json(request)
        try:
            return save_preferences(_ws(), body)
        except (TypeError, ValueError) as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc

    @app.get("/api/saved-designs")
    async def get_saved_designs() -> dict[str, Any]:
        return {"designs": load_saved_designs(_ws())}

    @app.post("/api/saved-designs")
    async def post_saved_design(request: Request) -> dict[str, Any]:
        body = await _read_json(request)
        raw_name = str(body.get("name") or "").strip()
        if not raw_name:
            raise HTTPException(status_code=422, detail="Design name is required")
        job = _job_from_payload(body.get("job"))
        entry, designs = save_saved_design(_ws(), raw_name, asdict(job))
        return {"design": entry, "designs": designs}

    @app.delete("/api/saved-designs/{design_id}")
    async def remove_saved_design(design_id: str) -> dict[str, Any]:
        ok, designs = delete_saved_design(_ws(), design_id)
        if not ok:
            raise HTTPException(status_code=404, detail="Saved design not found")
        return {"ok": True, "designs": designs}

    @app.post("/api/design")
    async def post_design(request: Request) -> dict[str, Any]:
        body = await _read_json(request)
        design = _design_from_body(body, _ws())
        return serialize_design(design)

    @app.get("/api/jobs")
    async def list_jobs() -> dict[str, Any]:
        jdir = _jobs_dir()
        if not jdir.is_dir():
            return {"jobs": []}
        items: list[dict[str, Any]] = []
        files = sorted(jdir.glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
        for p in files:
            info: dict[str, Any] = {"filename": p.name, "job_no": "", "customer": "", "product": "", "dims": "", "saved": ""}
            try:
                job, raw = load_job_json(p)
                info["job_no"] = job.job_no
                info["customer"] = job.customer
                info["product"] = job.product
                info["dims"] = f"{job.product_length_in:g}x{job.product_width_in:g}x{job.product_height_in:g}"
                info["saved"] = str(raw.get("saved") or "")
            except Exception:
                pass
            items.append(info)
        return {"jobs": items}

    @app.get("/api/jobs/{filename}")
    async def get_job(filename: str) -> dict[str, Any]:
        jdir = _jobs_dir()
        if "/" in filename or "\\" in filename or ".." in filename:
            raise HTTPException(status_code=400, detail="Invalid job filename")
        target = (jdir / filename).resolve()
        try:
            target.relative_to(jdir.resolve())
        except ValueError as exc:
            raise HTTPException(status_code=400, detail="Invalid job path") from exc
        if not target.is_file():
            raise HTTPException(status_code=404, detail="Job file not found")
        try:
            job, raw = load_job_json(target)
        except Exception as exc:
            raise HTTPException(status_code=422, detail=f"Invalid job JSON: {exc}") from exc
        return {"filename": target.name, "job": asdict(job), "raw": raw}

    @app.post("/api/jobs")
    async def save_job(request: Request) -> dict[str, Any]:
        ws = _ws()
        jdir = _jobs_dir()
        body = await _read_json(request)
        design = _design_from_body(body, ws)
        req_name = str(body.get("filename") or design.job.job_no or "crate_job")
        fname = _safe_filename(req_name, default="crate_job", ext=".json")
        jdir.mkdir(parents=True, exist_ok=True)
        target = (jdir / fname).resolve()
        data = job_to_dict(design)
        atomic_write_json(target, data, ensure_ascii=False)
        recents = add_recent_job(ws, target, asdict(design.job))
        return {"filename": target.name, "path": str(target), "saved": data["saved"], "recent_jobs": recents}

    @app.get("/api/stock")
    async def get_stock() -> dict[str, Any]:
        return asdict(_catalog_from_payload(None, _ws()))

    @app.post("/api/stock")
    async def save_stock(request: Request) -> dict[str, Any]:
        ws = _ws()
        body = await _read_json(request)
        cat = _catalog_from_payload(body, ws, strict=True)
        atomic_write_json(ws / "stock_catalog.json", asdict(cat), ensure_ascii=False)
        return asdict(cat)

    @app.post("/api/stock/reset")
    async def reset_stock() -> dict[str, Any]:
        override_path = _ws() / "stock_catalog.json"
        if override_path.is_file():
            override_path.unlink()
        return asdict(StockCatalog.rev_af_defaults())

    @app.post("/api/export/{fmt}")
    async def export_artifact(fmt: str, request: Request) -> Response:
        ws = _ws()
        exports_dir = _exports_dir()
        body = await _read_json(request)
        design = _design_from_body(body, ws)
        if design.failed:
            raise HTTPException(status_code=422, detail=design.t10_message or "Design failed")

        stem = _safe_filename(design.job.job_no or design.job.product or "crate_design", default="crate_design")
        f = fmt.strip().lower()

        if f == "csv":
            buf = io.StringIO()
            w = csv.writer(buf)
            w.writerow(PLACEMENT_HEADERS)
            for r in design.placement_rows:
                w.writerow([
                    r.member_id, r.group, r.profile_key, r.qty_instance,
                    r.x1, r.y1, r.z1, r.x2, r.y2, r.z2,
                    r.length, r.description, r.face_in, r.thick_in, r.thick_axis,
                    r.splice_id, r.color,
                ])
            return Response(
                content=buf.getvalue().encode("utf-8"),
                media_type="text/csv; charset=utf-8",
                headers={"Content-Disposition": f'attachment; filename="{stem}_placement.csv"'},
            )

        if f == "step":
            from crate_engine.cad.step_export import render_step_text

            units = _parse_units(body.get("units"), default="mm")
            txt = render_step_text(design, units=units, y_up=True, name=stem)
            return Response(
                content=txt.encode("utf-8"),
                media_type="application/step",
                headers={"Content-Disposition": f'attachment; filename="{stem}.step"'},
            )

        if f == "dxf":
            from crate_engine.cad.dxf_export import render_dxf_text

            txt = render_dxf_text(design)
            return Response(
                content=txt.encode("utf-8"),
                media_type="application/dxf",
                headers={"Content-Disposition": f'attachment; filename="{stem}_sheets.dxf"'},
            )

        if f == "dxf3d":
            from crate_engine.cad.dxf_export import render_dxf_3d_text

            units = _parse_units(body.get("units"), default="in")
            txt = render_dxf_3d_text(design, units=units)
            return Response(
                content=txt.encode("utf-8"),
                media_type="application/dxf",
                headers={"Content-Disposition": f'attachment; filename="{stem}_3d.dxf"'},
            )

        if f in ("rhino", "3dm"):
            from crate_engine.cad.rhino_export import is_rhino_3dm_available, render_rhino_3dm_bytes

            if not is_rhino_3dm_available():
                raise HTTPException(
                    status_code=503,
                    detail="rhino3dm library is not installed; install with pip install rhino3dm",
                )
            units = _parse_units(body.get("units"), default="in")
            data = render_rhino_3dm_bytes(design, units=units)
            return Response(
                content=data,
                media_type="application/octet-stream",
                headers={"Content-Disposition": f'attachment; filename="{stem}.3dm"'},
            )

        if f == "stl":
            from crate_engine.cad.mesh_export import render_stl_bytes

            units = _parse_units(body.get("units"), default="in")
            data = render_stl_bytes(design, binary=True, units=units, y_up=True, name=stem)
            return Response(
                content=data,
                media_type="model/stl",
                headers={"Content-Disposition": f'attachment; filename="{stem}.stl"'},
            )

        if f == "obj":
            from crate_engine.cad.mesh_export import render_obj_mtl

            units = _parse_units(body.get("units"), default="in")
            obj_txt, mtl_txt = render_obj_mtl(design, mtl_filename=f"{stem}.mtl", units=units, y_up=True)
            zbuf = io.BytesIO()
            with zipfile.ZipFile(zbuf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr(f"{stem}.obj", obj_txt)
                zf.writestr(f"{stem}.mtl", mtl_txt)
            return Response(
                content=zbuf.getvalue(),
                media_type="application/zip",
                headers={"Content-Disposition": f'attachment; filename="{stem}_obj.zip"'},
            )

        if f == "xlsx":
            from crate_engine.io_xlsx import render_xlsx_bytes

            data = render_xlsx_bytes(design)
            return Response(
                content=data,
                media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                headers={"Content-Disposition": f'attachment; filename="{stem}.xlsx"'},
            )

        if f == "solidworks":
            mod_self = sys.modules[__name__]
            sw_export_fn = getattr(mod_self, "export_solidworks")
            sw_avail_fn = getattr(mod_self, "is_solidworks_available")

            exports_dir.mkdir(parents=True, exist_ok=True)
            req_out = str(body.get("output_path") or "").strip()
            out_part = _resolve_safe_output_path(
                req_out, ws, exports_dir / f"{stem}.SLDPRT", (".sldprt",)
            )
            prefs = load_preferences(ws)
            tpl = body.get("drawing_template")
            if tpl is None:
                tpl = prefs.get("drawing_template") or None
            visible = _parse_bool(body.get("visible", prefs.get("sw_visible", True)))
            res = await asyncio.to_thread(
                sw_export_fn,
                design,
                output_path=out_part,
                drawing_template=tpl or None,
                visible=visible,
            )
            if not res.ok:
                raise HTTPException(
                    status_code=503 if not sw_avail_fn() else 500,
                    detail="; ".join(res.errors) or "SolidWorks build failed",
                )
            return Response(content=json.dumps(res.__dict__), media_type="application/json")

        if f == "freecad":
            mod_self = sys.modules[__name__]
            fc_export_fn = getattr(mod_self, "export_freecad")
            fc_avail_fn = getattr(mod_self, "is_freecad_available")

            exports_dir.mkdir(parents=True, exist_ok=True)
            req_out = str(body.get("output_path") or "").strip()
            out_fc = _resolve_safe_output_path(
                req_out, ws, exports_dir / f"{stem}.FCStd", (".fcstd",)
            )
            res = await asyncio.to_thread(
                fc_export_fn,
                design,
                output_path=out_fc,
                create_groups=_parse_bool(body.get("create_groups", True)),
                include_bom_sheet=_parse_bool(body.get("include_bom_sheet", True)),
                include_drawing=_parse_bool(body.get("include_drawing", True)),
                drawing_template=body.get("drawing_template") or None,
                open_in_gui=_parse_bool(body.get("open_in_gui", False)),
            )
            if not res.ok:
                raise HTTPException(
                    status_code=503 if not fc_avail_fn() else 500,
                    detail="; ".join(res.errors) or "FreeCAD build failed",
                )
            return Response(content=json.dumps(res.__dict__), media_type="application/json")

        raise HTTPException(status_code=404, detail=f"Unsupported export format '{fmt}'")

    @app.post("/api/cad/build/{backend_id}")
    async def build_cad_backend(backend_id: str, request: Request) -> dict[str, Any]:
        from crate_engine.cad.registry import get_cad_backend

        backend = get_cad_backend(backend_id)
        if backend is None:
            raise HTTPException(status_code=404, detail=f"Unknown CAD backend '{backend_id}'")
        info = backend.info()
        if not info.available:
            raise HTTPException(
                status_code=503,
                detail=f"{info.name} is not available on this machine ({info.mode}).",
            )

        body = await _read_json(request)
        ws = _ws()
        exports_dir = _exports_dir()
        exports_dir.mkdir(parents=True, exist_ok=True)
        design = _design_from_body(body, ws)
        if design.failed:
            raise HTTPException(status_code=422, detail=design.t10_message or "Crate design failed")

        bool_keys = {
            "visible",
            "create_groups",
            "include_bom_sheet",
            "include_drawing",
            "open_in_gui",
            "assembly",
            "y_up",
        }
        opts: dict[str, Any] = {}
        for key in (
            "units",
            "mode",
            "drawing_template",
            "visible",
            "create_groups",
            "include_bom_sheet",
            "include_drawing",
            "open_in_gui",
            "assembly",
            "y_up",
        ):
            if key in body and body[key] is not None:
                opts[key] = _parse_bool(body[key]) if key in bool_keys else body[key]

        eff_ext = info.file_ext
        inv_mode = str(opts.get("mode") or "part").strip().lower()
        if backend_id == "inventor" and inv_mode == "assembly":
            eff_ext = ".iam"

        stem = _safe_filename(
            design.job.job_no or design.job.product or "crate_design",
            default="crate_design",
        )
        if "units" in opts:
            opts["units"] = _parse_units(opts["units"])
        default_path = (
            exports_dir / f"{stem}_3d.dxf"
            if backend_id == "dxf_3d"
            else exports_dir / f"{stem}{eff_ext}"
        )
        allowed_exts = (
            (".step", ".stp")
            if backend_id == "step_assembly"
            else ((".iam", ".ipt") if backend_id == "inventor" else (eff_ext,))
        )
        remap_exts = {".ipt": ".iam"} if (backend_id == "inventor" and inv_mode == "assembly") else None
        req_out = str(body.get("output_path") or "").strip()
        out_path = _resolve_safe_output_path(
            req_out, ws, default_path, allowed_exts, remap_exts=remap_exts
        )

        raw_res = await asyncio.to_thread(backend.build, design, output_path=out_path, **opts)
        res_dict = raw_res if isinstance(raw_res, dict) else dict(getattr(raw_res, "__dict__", {}))
        ok = bool(res_dict.get("ok", False))
        errors = list(res_dict.get("errors") or [])
        if not ok:
            raise HTTPException(
                status_code=500,
                detail="; ".join(errors) or f"{info.name} build failed",
            )

        resolved_path = str(
            res_dict.get("path")
            or res_dict.get("part_path")
            or res_dict.get("fcstd_path")
            or res_dict.get("dwg_path")
            or out_path
        )
        bodies_created = int(
            res_dict.get("bodies_created")
            or res_dict.get("built_count")
            or 0
        )
        cad_version = str(
            res_dict.get("cad_version")
            or res_dict.get("sw_version")
            or res_dict.get("freecad_version")
            or ""
        )
        return {
            "ok": True,
            "backend_id": info.id,
            "backend_name": info.name,
            "path": resolved_path,
            "drawing_path": str(res_dict.get("drawing_path") or ""),
            "bodies_created": bodies_created,
            "warnings": list(res_dict.get("warnings") or []),
            "notes": list(res_dict.get("notes") or []),
            "errors": errors,
            "cad_version": cad_version,
            "can_open": bool(info.capabilities.native_live and resolved_path and info.id in ("freecad", "rhino_3dm")),
        }

    @app.post("/api/cad/open")
    async def open_cad_file(request: Request) -> dict[str, Any]:
        from crate_engine.cad.registry import get_cad_backend

        body = await _read_json(request)
        backend_id = str(body.get("backend_id") or "").strip().lower()
        raw_path = str(body.get("path") or "").strip()
        if not raw_path:
            raise HTTPException(status_code=422, detail="path is required")
        backend = get_cad_backend(backend_id) if backend_id else None
        if backend is None:
            raise HTTPException(status_code=404, detail=f"Unknown CAD backend '{backend_id}'")
        info = backend.info()
        ext_map = {
            "freecad": (".fcstd",),
            "rhino_3dm": (".3dm",),
            "solidworks": (".sldprt", ".slddrw", ".sldasm"),
            "inventor": (".ipt", ".iam", ".idw"),
            "solidedge": (".par", ".dft", ".asm"),
            "autocad": (".dwg",),
            "step_assembly": (".step", ".stp"),
            "dxf_3d": (".dxf",),
        }
        target = _resolve_open_cad_path(raw_path, _ws(), ext_map.get(info.id, (info.file_ext,)))
        if not target.is_file():
            raise HTTPException(status_code=404, detail=f"CAD file not found: {target}")
        if not backend.open_file(target):
            raise HTTPException(status_code=503, detail="Native CAD GUI launcher not available for this backend")
        return {"ok": True, "path": str(target)}

    @app.post("/api/freecad/open")
    async def open_freecad_file(request: Request) -> dict[str, Any]:
        open_fc_fn = getattr(sys.modules[__name__], "open_in_freecad_gui")

        body = await _read_json(request)
        raw_path = str(body.get("path") or "").strip()
        if not raw_path:
            raise HTTPException(status_code=422, detail="path is required")
        target = _resolve_open_cad_path(raw_path, _ws(), (".fcstd",))
        if not target.is_file():
            raise HTTPException(status_code=404, detail=f"FreeCAD file not found: {target}")
        if not open_fc_fn(target):
            raise HTTPException(status_code=503, detail="FreeCAD GUI executable not found")
        return {"ok": True, "path": str(target)}

    return app


def _pick_free_port(host: str) -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind((host, 0))
        return int(s.getsockname()[1])


def run_server(
    host: str = "127.0.0.1",
    port: int = 8765,
    open_browser: bool = True,
    desktop: bool = False,
    workspace_dir: Path | str | None = None,
) -> None:
    """Start the FastAPI/Uvicorn server, or launch native PyWebView desktop mode."""
    if desktop:
        try:
            launch_desktop_app(workspace_dir=workspace_dir, host=host, port=port)
            return
        except ImportError:
            pass

    app = create_app(workspace_dir=workspace_dir)
    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(f"http://{host}:{port}")).start()

    uvicorn.run(
        app,
        host=host,
        port=port,
        log_level="warning" if getattr(sys, "frozen", False) else "info",
        log_config=None if getattr(sys, "frozen", False) else uvicorn.config.LOGGING_CONFIG,
    )
