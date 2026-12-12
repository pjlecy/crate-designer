"""PyWebView native desktop host, Windows file dialogs, branding, and preferences."""
from __future__ import annotations

import base64
import csv
import io
import json
import mimetypes
import os
import re
import socket
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request
import uuid
from dataclasses import asdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

from crate_engine.io_export import PLACEMENT_HEADERS, job_to_dict, load_job_json

DEFAULT_PREFERENCES: dict[str, Any] = {
    "recent_jobs": [],
    "drawing_template": "",
    "sw_visible": True,
    "preferred_cad": "",
    "workspace_dir": "",
    "window_bounds": {"width": 1440, "height": 920},
}

DEFAULT_BRANDING: dict[str, Any] = {
    "company_name": "",
    "shop_contact": "",
    "logo_data_url": "",
    "ispm15_enabled": False,
    "ispm15_stamp": "",
    "footer_note": "",
}

_JSON_IO_LOCK = threading.Lock()
_WIN_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *{f"COM{i}" for i in range(1, 10)},
    *{f"LPT{i}" for i in range(1, 10)},
}


def _sanitize_stem(raw: str, default: str = "crate_design") -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", (raw or "").strip()).strip("._")
    while ".." in cleaned:
        cleaned = cleaned.replace("..", "_")
    cleaned = cleaned.strip("._") or default
    stem_check = re.sub(r"\.[^.]+$", "", cleaned).upper()
    if stem_check in _WIN_RESERVED_NAMES:
        cleaned = f"_{cleaned}"
    return cleaned


def _parse_bool_val(v: Any, default: bool = False) -> bool:
    if v is None:
        return default
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(v)
    s = str(v).strip().lower()
    if s in ("false", "no", "n", "off", "0", ""):
        return False
    if s in ("true", "yes", "y", "on", "1"):
        return True
    return bool(v)


def atomic_write_json(target: Path, payload: Any, ensure_ascii: bool = False) -> None:
    """Thread-safe atomic JSON write via unique temp file in target directory."""
    target.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(payload, indent=2, ensure_ascii=ensure_ascii) + "\n"
    with _JSON_IO_LOCK:
        fd, tmp_name = tempfile.mkstemp(prefix=f".{target.stem}_", suffix=".tmp", dir=str(target.parent))
        tmp_path = Path(tmp_name)
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                fh.write(text)
            os.replace(tmp_path, target)
        except Exception:
            try:
                tmp_path.unlink(missing_ok=True)
            except Exception:
                pass
            raise


def _append_ext_preserve_stem(p: Path, ext: str) -> Path:
    """Ensure path ends with ext without stripping dotted version segments like 'v1.2'."""
    if not ext:
        return p
    clean_ext = ext if ext.startswith(".") else f".{ext}"
    if p.name.lower().endswith(clean_ext.lower()):
        return p
    return Path(f"{p}{clean_ext}")


def default_workspace_dir() -> Path:
    """Resolve external writable workspace beside .exe when frozen, or cwd otherwise."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path.cwd().resolve()


def load_preferences(ws: Path) -> dict[str, Any]:
    out = dict(DEFAULT_PREFERENCES)
    out["recent_jobs"] = []
    out["window_bounds"] = dict(DEFAULT_PREFERENCES["window_bounds"])
    p = Path(ws) / "app_preferences.json"
    if p.is_file():
        try:
            raw = json.loads(p.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                out.update(raw)
        except Exception:
            pass
    if not isinstance(out.get("recent_jobs"), list):
        out["recent_jobs"] = []
    return out


def save_preferences(ws: Path, data: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(data, dict):
        raise ValueError("Preferences payload must be an object")
    ws_path = Path(ws)
    with _JSON_IO_LOCK:
        cur = load_preferences(ws_path)
    if "recent_jobs" in data and data["recent_jobs"] is not None:
        raw_recents = data["recent_jobs"]
        if not isinstance(raw_recents, list):
            raise ValueError("recent_jobs must be a list")
        cur["recent_jobs"] = [dict(it) for it in raw_recents if isinstance(it, dict)][:15]
    if "window_bounds" in data and data["window_bounds"] is not None:
        wb = data["window_bounds"]
        if not isinstance(wb, dict):
            raise ValueError("window_bounds must be an object")
        clean_wb: dict[str, int] = {}
        for bk in ("width", "height", "x", "y"):
            if bk in wb and wb[bk] is not None:
                clean_wb[bk] = int(float(wb[bk]))
        cur["window_bounds"] = clean_wb or dict(DEFAULT_PREFERENCES["window_bounds"])
    if "sw_visible" in data and data["sw_visible"] is not None:
        cur["sw_visible"] = _parse_bool_val(data["sw_visible"], True)
    for sk in ("drawing_template", "preferred_cad", "workspace_dir"):
        if sk in data and data[sk] is not None:
            cur[sk] = str(data[sk])
    cur["recent_jobs"] = [dict(it) for it in (cur.get("recent_jobs") or []) if isinstance(it, dict)][:15]
    p = ws_path / "app_preferences.json"
    atomic_write_json(p, cur, ensure_ascii=False)
    return cur


def add_recent_job(ws: Path, path: Path | str, job: dict[str, Any]) -> list[dict[str, Any]]:
    ws_path = Path(ws)
    p = Path(path)
    prefs = load_preferences(ws_path)
    recents = [it for it in (prefs.get("recent_jobs") or []) if isinstance(it, dict)]
    dims = (
        f"{float(job.get('product_length_in') or 0):g}x"
        f"{float(job.get('product_width_in') or 0):g}x"
        f"{float(job.get('product_height_in') or 0):g}"
    )
    entry = {
        "path": str(p.resolve()) if p.is_absolute() else str(p),
        "filename": p.name,
        "job_no": str(job.get("job_no") or ""),
        "customer": str(job.get("customer") or ""),
        "dims": dims,
    }
    norm_entry = str(entry["path"]).lower()
    filtered = [
        item for item in recents
        if str(item.get("path") or "").lower() != norm_entry
    ]
    updated = [entry] + filtered[:14]
    save_preferences(ws_path, {"recent_jobs": updated})
    return updated


def load_branding(ws: Path) -> dict[str, Any]:
    out = dict(DEFAULT_BRANDING)
    p = Path(ws) / "branding.json"
    if p.is_file():
        try:
            raw = json.loads(p.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                out.update(raw)
        except Exception:
            pass
    out["ispm15_enabled"] = bool(out.get("ispm15_enabled", False))
    return out


_LOGO_DATA_URL_RE = re.compile(r"^data:image/[a-z0-9.+-]+;base64,[A-Za-z0-9+/=\s]+$", re.I)
_MAX_LOGO_DATA_URL_CHARS = 7_000_000
_MAX_BRANDING_TEXT_LEN = 500


def save_branding(ws: Path, data: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(data, dict):
        raise ValueError("Branding payload must be an object")
    ws_path = Path(ws)
    cur = load_branding(ws_path)
    for k in DEFAULT_BRANDING:
        if k in data:
            if k == "ispm15_enabled":
                cur[k] = _parse_bool_val(data[k], False)
            elif k == "logo_data_url":
                val = "" if data[k] is None else str(data[k]).strip()
                if val:
                    if len(val) > _MAX_LOGO_DATA_URL_CHARS:
                        raise ValueError("Logo image exceeds 5 MB limit.")
                    if not _LOGO_DATA_URL_RE.match(val):
                        raise ValueError("Logo must be a valid base64 image data URL.")
                cur[k] = val
            else:
                txt = "" if data[k] is None else str(data[k])
                if len(txt) > _MAX_BRANDING_TEXT_LEN:
                    raise ValueError(f"Branding field '{k}' exceeds {_MAX_BRANDING_TEXT_LEN} characters.")
                cur[k] = txt
    p = ws_path / "branding.json"
    atomic_write_json(p, cur, ensure_ascii=False)
    return cur


_SAVED_DESIGN_FIELDS: tuple[str, ...] = (
    "product",
    "product_length_in",
    "product_width_in",
    "product_height_in",
    "air_gap_in",
    "top_gap_in",
    "bottom_cushion_gap_in",
    "kerf_in",
    "allow_lay_down",
    "product_weight_lb",
    "wall_material",
    "lid_material",
    "opt_skid",
    "opt_str_prof",
    "opt_str_orient",
    "opt_deck",
    "opt_wall_frame",
    "opt_lid_cleat",
    "opt_fork_entry",
    "opt_runners",
    "diagonal_bracing",
    "stackable_lid",
    "do_not_stack",
)


def _write_saved_designs(ws_path: Path, items: list[dict[str, Any]]) -> None:
    atomic_write_json(ws_path / "saved_designs.json", items, ensure_ascii=False)


def load_saved_designs(ws: Path) -> list[dict[str, Any]]:
    """Load saved reusable crate designs from <workspace>/saved_designs.json."""
    p = Path(ws) / "saved_designs.json"
    if not p.is_file():
        return []
    try:
        raw = json.loads(p.read_text(encoding="utf-8"))
        if isinstance(raw, list):
            return [item for item in raw if isinstance(item, dict) and item.get("id") and item.get("name")]
    except Exception:
        pass
    return []


def save_saved_design(
    ws: Path,
    name: str,
    job_dict: dict[str, Any],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Save or update a named crate design template in <workspace>/saved_designs.json."""
    clean_name = (name or "").strip()
    if not clean_name:
        raise ValueError("Saved design name is required")

    ws_path = Path(ws)
    existing = load_saved_designs(ws_path)
    kept_job = {k: job_dict[k] for k in _SAVED_DESIGN_FIELDS if k in job_dict}

    L = float(kept_job.get("product_length_in") or 0)
    W = float(kept_job.get("product_width_in") or 0)
    H = float(kept_job.get("product_height_in") or 0)
    dims = f"{L:g}x{W:g} Pallet" if H <= 0 else f"{L:g}x{W:g}x{H:g}"

    wall = str(kept_job.get("wall_material") or "OSB 7/16")
    if H <= 0:
        summary = "Flat Pallet"
    elif wall == "(none)":
        summary = "Open Frame"
    else:
        summary = wall
    if str(kept_job.get("opt_fork_entry") or "").strip().lower() == "4-way":
        summary = f"{summary} · 4-way"

    name_key = clean_name.lower()
    matched = next((it for it in existing if str(it.get("name") or "").strip().lower() == name_key), None)
    design_id = str(matched["id"]) if matched else uuid.uuid4().hex[:10]
    entry = {
        "id": design_id,
        "name": clean_name,
        "dims": dims,
        "summary": summary,
        "job": kept_job,
        "updated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }
    remaining = [it for it in existing if str(it.get("id")) != design_id]
    updated = [entry] + remaining
    _write_saved_designs(ws_path, updated)
    return entry, updated


def delete_saved_design(ws: Path, design_id: str) -> tuple[bool, list[dict[str, Any]]]:
    """Delete a saved crate design by ID from <workspace>/saved_designs.json."""
    ws_path = Path(ws)
    existing = load_saved_designs(ws_path)
    filtered = [it for it in existing if str(it.get("id")) != str(design_id)]
    if len(filtered) == len(existing):
        return False, existing
    _write_saved_designs(ws_path, filtered)
    return True, filtered


class DesktopBridge:
    """JS-accessible Python bridge (`window.pywebview.api`) for native Windows desktop features."""

    def __init__(
        self,
        workspace_dir: Path | str,
        window_getter: Callable[[], Any] | None = None,
        dialog_provider: Any = None,
        on_workspace_change: Callable[[Path], None] | None = None,
    ) -> None:
        self.workspace_dir = Path(workspace_dir).resolve()
        self._window_getter = window_getter
        self._dialog_provider = dialog_provider
        self._on_workspace_change = on_workspace_change

    def _window(self) -> Any:
        return self._window_getter() if self._window_getter else None

    def _ask_open_file(self, directory: str, file_types: tuple[str, ...]) -> str | None:
        if self._dialog_provider is not None:
            return self._dialog_provider.open_file(directory=directory, file_types=file_types)
        win = self._window()
        if win is None:
            return None
        import webview  # type: ignore

        dlg_type = getattr(getattr(webview, "FileDialog", webview), "OPEN", getattr(webview, "OPEN_DIALOG", 10))
        res = win.create_file_dialog(dlg_type, directory=directory, allow_multiple=False, file_types=file_types)
        return str(res[0]) if res else None

    def _ask_save_file(self, directory: str, save_filename: str, file_types: tuple[str, ...]) -> str | None:
        if self._dialog_provider is not None:
            return self._dialog_provider.save_file(
                directory=directory, save_filename=save_filename, file_types=file_types
            )
        win = self._window()
        if win is None:
            return None
        import webview  # type: ignore

        dlg_type = getattr(getattr(webview, "FileDialog", webview), "SAVE", getattr(webview, "SAVE_DIALOG", 30))
        res = win.create_file_dialog(
            dlg_type, directory=directory, save_filename=save_filename, file_types=file_types
        )
        if isinstance(res, (list, tuple)):
            return str(res[0]) if res else None
        return str(res) if res else None

    def _ask_folder(self, directory: str) -> str | None:
        if self._dialog_provider is not None:
            return self._dialog_provider.choose_folder(directory=directory)
        win = self._window()
        if win is None:
            return None
        import webview  # type: ignore

        dlg_type = getattr(getattr(webview, "FileDialog", webview), "FOLDER", getattr(webview, "FOLDER_DIALOG", 20))
        res = win.create_file_dialog(dlg_type, directory=directory)
        return str(res[0]) if res else None

    def get_desktop_info(self) -> dict[str, Any]:
        return {
            "is_desktop": True,
            "workspace_dir": str(self.workspace_dir),
            "preferences": load_preferences(self.workspace_dir),
            "branding": load_branding(self.workspace_dir),
        }

    def open_job_dialog(self) -> dict[str, Any] | None:
        jobs_dir = self.workspace_dir / "Jobs"
        jobs_dir.mkdir(parents=True, exist_ok=True)
        picked = self._ask_open_file(str(jobs_dir), ("Crate Job Files (*.json)", "All files (*.*)"))
        if not picked:
            return None
        p = Path(picked)
        job, raw = load_job_json(p)
        job_dict = asdict(job)
        recents = add_recent_job(self.workspace_dir, p, job_dict)
        return {
            "path": str(p),
            "filename": p.name,
            "job": job_dict,
            "raw": raw,
            "recent_jobs": recents,
        }

    def open_job_path(self, path_str: str) -> dict[str, Any] | None:
        p = Path(path_str)
        if not p.is_file():
            return None
        job, raw = load_job_json(p)
        job_dict = asdict(job)
        recents = add_recent_job(self.workspace_dir, p, job_dict)
        return {
            "path": str(p),
            "filename": p.name,
            "job": job_dict,
            "raw": raw,
            "recent_jobs": recents,
        }

    def save_job_path(self, path_str: str, payload: dict[str, Any]) -> dict[str, Any]:
        from .server import design_from_payload

        p = _append_ext_preserve_stem(Path(path_str), ".json")
        design = design_from_payload(payload, self.workspace_dir)
        data = job_to_dict(design)
        atomic_write_json(p, data, ensure_ascii=False)
        recents = add_recent_job(self.workspace_dir, p, asdict(design.job))
        return {
            "path": str(p),
            "filename": p.name,
            "saved": data["saved"],
            "recent_jobs": recents,
        }

    def save_job_dialog(self, suggested_name: str, payload: dict[str, Any]) -> dict[str, Any] | None:
        jobs_dir = self.workspace_dir / "Jobs"
        jobs_dir.mkdir(parents=True, exist_ok=True)
        stem = _sanitize_stem(suggested_name, default="crate_job")
        default_name = stem if stem.lower().endswith(".json") else f"{stem}.json"
        picked = self._ask_save_file(str(jobs_dir), default_name, ("Crate Job Files (*.json)",))
        if not picked:
            return None
        return self.save_job_path(picked, payload)

    def export_file_dialog(self, fmt: str, suggested_name: str, payload: dict[str, Any]) -> dict[str, Any] | None:
        from crate_engine.cad.dxf_export import render_dxf_3d_text, render_dxf_text
        from crate_engine.cad.mesh_export import render_obj_mtl, render_stl_bytes
        from crate_engine.cad.rhino_export import is_rhino_3dm_available, render_rhino_3dm_bytes
        from crate_engine.cad.step_export import render_step_text
        from crate_engine.io_xlsx import render_xlsx_bytes
        from .server import design_from_payload

        exports_dir = self.workspace_dir / "Exports"
        exports_dir.mkdir(parents=True, exist_ok=True)
        f = fmt.strip().lower()
        if f == "3dm":
            f = "rhino"
        filter_map = {
            "step": (".step", ("STEP AP214 (*.step;*.stp)",)),
            "dxf": (".dxf", ("AutoCAD DXF R12 (*.dxf)",)),
            "dxf3d": (".dxf", ("3D Layered DXF (*.dxf)",)),
            "rhino": (".3dm", ("Rhino 3D Model (*.3dm)",)),
            "stl": (".stl", ("3D STL Mesh (*.stl)",)),
            "obj": (".obj", ("Wavefront OBJ (*.obj)",)),
            "xlsx": (".xlsx", ("Excel Workbook (*.xlsx)",)),
            "csv": (".csv", ("SolidWorks Placement CSV (*.csv)",)),
        }
        if f not in filter_map:
            raise ValueError(f"Unsupported export format: {fmt}")
        if f == "rhino" and not is_rhino_3dm_available():
            raise RuntimeError("rhino3dm library is not installed; install with `pip install rhino3dm`.")
        ext, file_types = filter_map[f]
        stem = _sanitize_stem(suggested_name, default="crate_design")
        fname = stem if stem.lower().endswith(ext) else f"{stem}{ext}"
        picked = self._ask_save_file(str(exports_dir), fname, file_types)
        if not picked:
            return None

        p = _append_ext_preserve_stem(Path(picked), ext)
        design = design_from_payload(payload, self.workspace_dir)
        if design.failed:
            raise ValueError(design.t10_message or "Design failed")

        p.parent.mkdir(parents=True, exist_ok=True)
        if f == "step":
            p.write_text(render_step_text(design, units=str(payload.get("units") or "mm"), y_up=True, name=p.stem), encoding="utf-8")
        elif f == "dxf":
            p.write_text(render_dxf_text(design), encoding="utf-8")
        elif f == "dxf3d":
            p.write_text(render_dxf_3d_text(design, units=str(payload.get("units") or "in")), encoding="utf-8")
        elif f == "rhino":
            p.write_bytes(render_rhino_3dm_bytes(design, units=str(payload.get("units") or "in")))
        elif f == "stl":
            p.write_bytes(render_stl_bytes(design, binary=True, units=str(payload.get("units") or "in"), y_up=True, name=p.stem))
        elif f == "obj":
            mtl_path = p.with_suffix(".mtl")
            obj_txt, mtl_txt = render_obj_mtl(design, mtl_filename=mtl_path.name, units=str(payload.get("units") or "in"), y_up=True)
            p.write_text(obj_txt, encoding="utf-8")
            mtl_path.write_text(mtl_txt, encoding="utf-8")
        elif f == "xlsx":
            p.write_bytes(render_xlsx_bytes(design))
        elif f == "csv":
            with p.open("w", newline="", encoding="utf-8") as fh:
                w = csv.writer(fh)
                w.writerow(PLACEMENT_HEADERS)
                for r in design.placement_rows:
                    w.writerow([
                        r.member_id, r.group, r.profile_key, r.qty_instance,
                        r.x1, r.y1, r.z1, r.x2, r.y2, r.z2,
                        r.length, r.description, r.face_in, r.thick_in, r.thick_axis,
                        r.splice_id, r.color,
                    ])

        return {"path": str(p), "filename": p.name, "fmt": f}

    def pick_drawing_template(self, remember: bool = True) -> dict[str, Any] | None:
        prefs = load_preferences(self.workspace_dir)
        cur = str(prefs.get("drawing_template") or "")
        start_dir = str(Path(cur).parent) if cur and Path(cur).parent.exists() else str(self.workspace_dir)
        picked = self._ask_open_file(start_dir, ("SolidWorks Templates (*.drwdot;*.slddrt)", "All files (*.*)"))
        if not picked:
            return None
        if remember:
            save_preferences(self.workspace_dir, {"drawing_template": picked})
        return {"path": picked}

    def pick_company_logo(self) -> dict[str, Any] | None:
        picked = self._ask_open_file(
            str(self.workspace_dir),
            ("Images (*.png;*.jpg;*.jpeg;*.svg)", "All files (*.*)"),
        )
        if not picked:
            return None
        p = Path(picked)
        if not p.is_file():
            return None
        raw_bytes = p.read_bytes()
        if len(raw_bytes) > 5 * 1024 * 1024:
            raise ValueError("Logo image exceeds 5 MB limit.")
        ext_map = {".svg": "image/svg+xml", ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".webp": "image/webp"}
        mime = ext_map.get(p.suffix.lower()) or mimetypes.guess_type(str(p))[0] or "image/png"
        b64 = base64.b64encode(raw_bytes).decode("ascii")
        data_url = f"data:{mime};base64,{b64}"
        save_branding(self.workspace_dir, {"logo_data_url": data_url})
        return {"logo_data_url": data_url, "filename": p.name}

    def choose_workspace_folder(self) -> dict[str, Any] | None:
        picked = self._ask_folder(str(self.workspace_dir))
        if not picked:
            return None
        new_ws = Path(picked).resolve()
        new_ws.mkdir(parents=True, exist_ok=True)
        save_preferences(self.workspace_dir, {"workspace_dir": str(new_ws)})
        save_preferences(default_workspace_dir(), {"workspace_dir": str(new_ws)})
        self.workspace_dir = new_ws
        if self._on_workspace_change:
            self._on_workspace_change(new_ws)
        return {"workspace_dir": str(new_ws)}

    def reveal_in_explorer(self, path_str: str) -> bool:
        raw = (path_str or "").strip()
        if not raw:
            return False
        p = Path(raw).resolve()
        if not p.exists():
            return False
        if sys.platform == "win32":
            subprocess.Popen(["explorer", f"/select,{p}"])
            return True
        return False

    def pick_solidworks_output(self, suggested_name: str = "crate_design") -> dict[str, Any] | None:
        exports_dir = self.workspace_dir / "Exports"
        exports_dir.mkdir(parents=True, exist_ok=True)
        base = _sanitize_stem(suggested_name, default="crate_design")
        fname = base if base.lower().endswith(".sldprt") else f"{base}.SLDPRT"
        picked = self._ask_save_file(str(exports_dir), fname, ("SolidWorks Part (*.SLDPRT)",))
        if not picked:
            return None
        p = _append_ext_preserve_stem(Path(picked), ".SLDPRT")
        return {"path": str(p)}

    def pick_freecad_output(self, suggested_name: str = "crate_design") -> dict[str, Any] | None:
        exports_dir = self.workspace_dir / "Exports"
        exports_dir.mkdir(parents=True, exist_ok=True)
        base = _sanitize_stem(suggested_name, default="crate_design")
        fname = base if base.lower().endswith(".fcstd") else f"{base}.FCStd"
        picked = self._ask_save_file(str(exports_dir), fname, ("FreeCAD Document (*.FCStd)",))
        if not picked:
            return None
        p = _append_ext_preserve_stem(Path(picked), ".FCStd")
        return {"path": str(p)}

    def pick_cad_output(
        self, suggested: str = "crate_design", ext: str = ".step", label: str = "CAD File"
    ) -> dict[str, Any] | None:
        exports_dir = self.workspace_dir / "Exports"
        exports_dir.mkdir(parents=True, exist_ok=True)
        clean_ext = ext if str(ext).startswith(".") else f".{ext}"
        base = _sanitize_stem(suggested, default="crate_design")
        fname = base if base.lower().endswith(clean_ext.lower()) else f"{base}{clean_ext}"
        picked = self._ask_save_file(
            str(exports_dir), fname, (f"{label} (*{clean_ext})", "All files (*.*)")
        )
        if not picked:
            return None
        p = _append_ext_preserve_stem(Path(picked), clean_ext)
        return {"path": str(p)}

    def open_in_freecad(self, path_str: str) -> bool:
        from crate_engine.cad.freecad_builder import open_in_freecad_gui

        return open_in_freecad_gui(path_str)

    def set_window_title(self, title: str) -> None:
        win = self._window()
        if win is not None and hasattr(win, "set_title"):
            try:
                win.set_title(str(title))
            except Exception:
                pass


def _pick_free_port(host: str) -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind((host, 0))
        return int(s.getsockname()[1])


def _probe_port_available(host: str, port: int) -> bool:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.bind((host, port))
        return True
    except OSError:
        return False


def launch_desktop_app(
    workspace_dir: Path | str | None = None,
    host: str = "127.0.0.1",
    port: int | None = None,
) -> None:
    """Start local FastAPI backend in background thread and open native PyWebView window."""
    import uvicorn

    from .server import create_app

    ws = Path(workspace_dir).resolve() if workspace_dir else default_workspace_dir()
    app = create_app(workspace_dir=ws)
    chosen_port = int(port) if (port and port > 0 and _probe_port_available(host, int(port))) else _pick_free_port(host)
    url = f"http://{host}:{chosen_port}"

    config = uvicorn.Config(app, host=host, port=chosen_port, log_level="warning", log_config=None)
    server = uvicorn.Server(config)
    thread = threading.Thread(target=server.run, daemon=True)
    thread.start()

    # Overlap pywebview/.NET CLR import with uvicorn startup
    import webview  # type: ignore

    for _ in range(300):
        if not thread.is_alive():
            break
        try:
            with socket.create_connection((host, chosen_port), timeout=0.05):
                break
        except OSError:
            time.sleep(0.015)

    window_holder: list[Any] = [None]

    def _update_ws(new_ws: Path) -> None:
        app.state.workspace_dir = new_ws

    bridge = DesktopBridge(workspace_dir=ws, window_getter=lambda: window_holder[0], on_workspace_change=_update_ws)

    def _on_server_workspace_change(new_ws: Path) -> None:
        bridge.workspace_dir = new_ws
        save_preferences(default_workspace_dir(), {"workspace_dir": str(new_ws)})

    app.state.on_workspace_change = _on_server_workspace_change
    prefs = load_preferences(ws)
    bounds = prefs.get("window_bounds") if isinstance(prefs.get("window_bounds"), dict) else {}
    try:
        width = max(800, int(bounds.get("width") or 1440))
        height = max(600, int(bounds.get("height") or 920))
    except (TypeError, ValueError):
        width, height = 1440, 920

    win = webview.create_window(
        "Crate Designer Studio",
        url,
        width=width,
        height=height,
        min_size=(1040, 700),
        background_color="#ece9d8",
        js_api=bridge,
    )
    window_holder[0] = win

    try:
        webview.start(gui="edgechromium")
    except Exception:
        webview.start()
    finally:
        server.should_exit = True
        thread.join(timeout=2.0)
