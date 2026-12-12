"""FreeCAD 1.x/0.2x auto-builder generating native .FCStd assemblies, BOM sheets & drawings."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from ..models import CrateDesign
from .spec import build_cad_spec

MM_PER_IN = 25.4


@dataclass
class FreeCADResult:
    ok: bool
    status: str  # "OK", "PARTIAL", "FAILED"
    freecad_version: str = ""
    freecad_cmd: str = ""
    fcstd_path: str = ""
    built_count: int = 0
    failed_count: int = 0
    bom_sheet_created: bool = False
    drawing_created: bool = False
    warnings: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


def _version_sort_key(path: Path) -> tuple[int, ...]:
    nums = [int(n) for n in re.findall(r"\d+", str(path))]
    return tuple(nums) if nums else (0,)


def _find_bin(names: tuple[str, ...]) -> Path | None:
    for name in names:
        hit = shutil.which(name)
        if hit and Path(hit).is_file():
            return Path(hit)

    candidates: list[Path] = []
    if sys.platform == "win32":
        roots = [
            Path(os.environ.get("ProgramFiles", r"C:\Program Files")),
            Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")),
            Path(os.environ.get("LOCALAPPDATA", "")) / "Programs",
        ]
        for root in roots:
            if not root.is_dir():
                continue
            for fc_dir in root.glob("FreeCAD*"):
                for name in names:
                    p = fc_dir / "bin" / name
                    if p.is_file():
                        candidates.append(p)
    elif sys.platform == "darwin":
        for name in names:
            p = Path("/Applications/FreeCAD.app/Contents/Resources/bin") / name
            if p.is_file():
                candidates.append(p)

    if not candidates:
        return None
    return sorted(candidates, key=_version_sort_key, reverse=True)[0]


def find_freecad_cmd() -> Path | None:
    return _find_bin(("freecadcmd.exe", "FreeCADCmd.exe", "freecadcmd", "FreeCADCmd"))


def find_freecad_gui() -> Path | None:
    return _find_bin(("freecad.exe", "FreeCAD.exe", "freecad", "FreeCAD"))


def is_freecad_available() -> bool:
    return find_freecad_cmd() is not None


def _worker_script_path() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        cand = Path(getattr(sys, "_MEIPASS")) / "crate_engine" / "cad" / "_freecad_worker.py"
        if cand.is_file():
            return cand
    return Path(__file__).resolve().parent / "_freecad_worker.py"


def _payload_for_design(
    design: CrateDesign,
    create_groups: bool,
    include_bom_sheet: bool,
    include_drawing: bool,
    drawing_template: str | Path | None,
) -> dict[str, Any]:
    spec = build_cad_spec(design, sw_y_up=False)
    bodies_payload = []
    for b in spec.bodies:
        bodies_payload.append({
            "id": b.member_id,
            "group": b.group,
            "folder": b.folder,
            "profile": b.profile,
            "desc": b.description,
            "is_panel": b.is_panel,
            "color": list(b.color_rgb),
            "length_in": b.cut_length_in,
            "vertices": [[v[0] * MM_PER_IN, v[1] * MM_PER_IN, v[2] * MM_PER_IN] for v in b.vertices_in],
            "faces": b.faces,
        })

    return {
        "job": {
            "job_no": design.job.job_no,
            "customer": design.job.customer,
            "product": design.job.product,
            "designed_by": design.job.designed_by,
        },
        "od_in": list(spec.od_in),
        "status_short": spec.status_short,
        "bodies": bodies_payload,
        "lumber_bom": [
            {"desc": l.desc, "profile": l.profile, "cut_in": l.cut_in, "qty": l.qty, "note": l.note}
            for l in spec.lumber_bom
        ],
        "panel_bom": [
            {"desc": p.desc, "material": p.material, "w_in": p.w_in, "h_in": p.h_in, "qty": p.qty, "note": p.note}
            for p in spec.panel_bom
        ],
        "hardware_bom": [
            {"item": h.item, "qty": h.qty, "note": h.note}
            for h in spec.hardware_bom
        ],
        "purchase": {
            "total_cost": design.purchase.total_cost,
            "total_board_feet": design.purchase.total_board_feet,
            "lines": [
                {
                    "kind": pl.kind,
                    "item": pl.item,
                    "size_label": pl.size_label,
                    "qty": pl.qty,
                    "unit_cost": pl.unit_cost,
                    "extended_cost": pl.extended_cost,
                    "is_tbd": pl.is_tbd,
                }
                for pl in design.purchase.lines
            ],
        },
        "options": {
            "create_groups": create_groups,
            "include_bom_sheet": include_bom_sheet,
            "include_drawing": include_drawing,
            "drawing_template": str(drawing_template) if drawing_template else "",
        },
    }


_ENV_STRIP_KEYS = (
    "PYTHONHOME",
    "PYTHONPATH",
    "TCL_LIBRARY",
    "TK_LIBRARY",
    "QT_PLUGIN_PATH",
    "QML2_IMPORT_PATH",
    "QT_QPA_PLATFORM_PLUGIN_PATH",
)


def _clean_freecad_env(extra: dict[str, str] | None = None) -> dict[str, str]:
    """Return a clean environment for FreeCAD child processes (strips PyInstaller DLL/Python vars)."""
    env = dict(os.environ)
    for key in _ENV_STRIP_KEYS:
        env.pop(key, None)

    meipass = getattr(sys, "_MEIPASS", "") if getattr(sys, "frozen", False) else ""
    internal_dir = str(Path(sys.executable).resolve().parent / "_internal") if getattr(sys, "frozen", False) else ""
    strip_norms = {
        os.path.normcase(os.path.normpath(p))
        for p in (meipass, internal_dir)
        if p
    }
    if "PATH" in env:
        parts = env["PATH"].split(os.pathsep)
        kept = []
        for entry in parts:
            norm = os.path.normcase(os.path.normpath(entry)) if entry else ""
            if norm and (norm in strip_norms or (getattr(sys, "frozen", False) and norm.endswith(os.sep + "_internal"))):
                continue
            kept.append(entry)
        env["PATH"] = os.pathsep.join(kept)

    if extra:
        env.update(extra)
    return env


def _prune_stale_open_macros(tmp_dir: Path, max_age_hours: float = 24.0) -> int:
    """Delete leftover crate_designer_open_*.FCMacro temp files older than max_age_hours."""
    removed = 0
    cutoff = time.time() - max_age_hours * 3600.0
    for old_macro in tmp_dir.glob("crate_designer_open_*.FCMacro"):
        try:
            if old_macro.stat().st_mtime < cutoff:
                old_macro.unlink()
                removed += 1
        except Exception:
            pass
    return removed


def _write_gui_open_macro(fcstd_path: Path) -> Path:
    """Write a per-file FreeCAD GUI startup macro applying wood colors, transparency, and iso fit."""
    tmp_dir = Path(tempfile.gettempdir())
    _prune_stale_open_macros(tmp_dir)
    resolved = str(Path(fcstd_path).resolve())
    digest = hashlib.sha1(resolved.encode("utf-8")).hexdigest()[:10]
    macro_path = tmp_dir / f"crate_designer_open_{digest}.FCMacro"
    macro_src = f'''import os
import FreeCAD
import FreeCADGui

target = os.path.normcase(os.path.realpath({json.dumps(resolved)}))
for name, d in list(FreeCAD.listDocuments().items()):
    try:
        fname = os.path.normcase(os.path.realpath(getattr(d, "FileName", "") or ""))
        if fname and fname == target:
            FreeCAD.closeDocument(name)
    except Exception:
        pass

doc = FreeCAD.openDocument({json.dumps(resolved)})
FreeCAD.setActiveDocument(doc.Name)

for obj in doc.Objects:
    if not obj.isDerivedFrom("App::DocumentObjectGroup"):
        continue
    try:
        obj.Visibility = True
    except Exception:
        pass
    vo = getattr(obj, "ViewObject", None)
    if vo is None:
        continue
    try:
        vo.Visibility = True
    except Exception:
        pass
    try:
        vo.show()
    except Exception:
        pass

for obj in doc.Objects:
    if not obj.isDerivedFrom("Part::Feature"):
        continue
    try:
        obj.Visibility = True
    except Exception:
        pass
    vo = getattr(obj, "ViewObject", None)
    if vo is None:
        continue
    try:
        vo.Visibility = True
    except Exception:
        pass
    try:
        vo.show()
    except Exception:
        pass
    try:
        vo.DisplayMode = "Flat Lines"
    except Exception:
        pass
    rgb_str = str(getattr(obj, "ColorRGB", "") or "")
    if rgb_str:
        try:
            r, g, b = [int(x.strip()) / 255.0 for x in rgb_str.split(",")[:3]]
            if hasattr(vo, "ShapeAppearance") and vo.ShapeAppearance:
                mats = list(vo.ShapeAppearance)
                for m in mats:
                    try:
                        m.DiffuseColor = (r, g, b, 1.0)
                    except Exception:
                        pass
                vo.ShapeAppearance = tuple(mats)
            elif hasattr(vo, "ShapeColor"):
                vo.ShapeColor = (r, g, b)
        except Exception:
            pass
    is_panel = bool(getattr(obj, "IsPanel", False)) or str(getattr(obj, "CrateGroup", "")).lower().startswith("panel")
    if is_panel:
        try:
            vo.Transparency = 45
        except Exception:
            pass


def _finish_open():
    if doc.Name not in FreeCAD.listDocuments():
        return
    try:
        gd = FreeCADGui.getDocument(doc.Name) if hasattr(FreeCADGui, "getDocument") else FreeCADGui.ActiveDocument
        if gd is None:
            gd = FreeCADGui.ActiveDocument
        views = gd.mdiViewsOfType("Gui::View3DInventor") if (gd and hasattr(gd, "mdiViewsOfType")) else []
        v3d = views[0] if views else getattr(gd, "ActiveView", None)
        if v3d is not None:
            if hasattr(v3d, "viewIsometric"):
                v3d.viewIsometric()
            if hasattr(v3d, "fitAll"):
                v3d.fitAll()
    except Exception:
        pass
    try:
        doc.save()
    except Exception:
        pass


_timer_armed = False
for _mod in ("PySide6.QtCore", "PySide2.QtCore"):
    try:
        _qt = __import__(_mod, fromlist=["QTimer"])
        _qt.QTimer.singleShot(300, _finish_open)
        _timer_armed = True
        break
    except Exception:
        pass
if not _timer_armed:
    _finish_open()
'''
    macro_path.write_text(macro_src, encoding="utf-8")
    return macro_path


def open_in_freecad_gui(fcstd_path: str | Path) -> bool:
    gui = find_freecad_gui()
    p = Path(fcstd_path).resolve()
    if gui is None or not p.is_file():
        return False
    macro_path = _write_gui_open_macro(p)
    subprocess.Popen([str(gui), "--single-instance", str(macro_path)], env=_clean_freecad_env())
    return True


def export_freecad(
    design: CrateDesign,
    output_path: str | Path | None = None,
    create_groups: bool = True,
    include_bom_sheet: bool = True,
    include_drawing: bool = True,
    drawing_template: str | Path | None = None,
    open_in_gui: bool = False,
    freecad_cmd: str | Path | None = None,
    runner: Callable[[list[str]], tuple[int, str, str]] | None = None,
) -> FreeCADResult:
    """Generate a native FreeCAD .FCStd assembly with grouped folders, BOM spreadsheet & drawing."""
    if design.failed:
        return FreeCADResult(ok=False, status="FAILED", errors=[design.t10_message or "Design failed"])

    cmd = Path(freecad_cmd) if freecad_cmd else find_freecad_cmd()
    if cmd is None and runner is None:
        return FreeCADResult(
            ok=False,
            status="FAILED",
            errors=["FreeCAD (freecadcmd) was not found on this machine (use STEP/DXF/STL instead)."],
        )

    out = Path(output_path) if output_path else Path("Exports") / f"{design.job.job_no or 'crate_design'}.FCStd"
    if out.suffix.lower() != ".fcstd":
        out = out.with_suffix(".FCStd")
    out = out.resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    worker = _worker_script_path()
    payload = _payload_for_design(design, create_groups, include_bom_sheet, include_drawing, drawing_template)

    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as tf:
        json.dump(payload, tf)
        payload_file = Path(tf.name)

    try:
        argv = [str(cmd or "freecadcmd"), str(worker)]
        if runner is not None:
            # Pass legacy positional args to mock runner for direct payload inspection in unit tests
            rc, stdout, stderr = runner([str(cmd or "freecadcmd"), str(worker), str(payload_file), str(out)])
        else:
            child_env = _clean_freecad_env({
                "CRATE_FC_PAYLOAD": str(payload_file),
                "CRATE_FC_OUTPUT": str(out),
            })
            run_kwargs: dict[str, Any] = {
                "env": child_env,
                "capture_output": True,
                "text": True,
                "timeout": 120,
            }
            if sys.platform == "win32":
                run_kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            try:
                proc = subprocess.run(argv, **run_kwargs)
                rc, stdout, stderr = proc.returncode, proc.stdout or "", proc.stderr or ""
            except subprocess.TimeoutExpired:
                return FreeCADResult(
                    ok=False,
                    status="FAILED",
                    freecad_cmd=str(cmd or ""),
                    errors=["FreeCAD build timed out after 120 seconds."],
                )
    finally:
        try:
            payload_file.unlink(missing_ok=True)
        except Exception:
            pass

    parsed: dict[str, Any] | None = None
    for line in stdout.splitlines():
        if line.startswith("FREECAD_RESULT:"):
            try:
                parsed = json.loads(line[len("FREECAD_RESULT:") :].strip())
            except Exception:
                pass

    if parsed is None:
        err_detail = (stderr or stdout).strip() or f"freecadcmd exited with code {rc}"
        return FreeCADResult(
            ok=False,
            status="FAILED",
            freecad_cmd=str(cmd or ""),
            errors=[err_detail],
        )

    res = FreeCADResult(
        ok=bool(parsed.get("ok")),
        status=str(parsed.get("status") or "FAILED"),
        freecad_version=str(parsed.get("freecad_version") or ""),
        freecad_cmd=str(cmd or ""),
        fcstd_path=str(parsed.get("fcstd_path") or out),
        built_count=int(parsed.get("built_count") or 0),
        failed_count=int(parsed.get("failed_count") or 0),
        bom_sheet_created=bool(parsed.get("bom_sheet_created")),
        drawing_created=bool(parsed.get("drawing_created")),
        warnings=list(parsed.get("warnings") or []),
        errors=list(parsed.get("errors") or []),
    )
    notes: list[str] = []
    if res.ok and res.drawing_created:
        notes.append(
            "Drawing_Sheet has KeepUpdated disabled on initial build for FreeCAD 1.1 stability; set Keep Updated = True in FreeCAD to render 2D views."
        )
    if res.ok and not open_in_gui:
        notes.append(
            "Use 'Open in FreeCAD' to launch with full wood colors, 45% panel transparency, and isometric framing."
        )
    res.notes = notes
    if res.ok and open_in_gui and not open_in_freecad_gui(res.fcstd_path):
        res.warnings.append("FreeCAD GUI executable was not found to open the file automatically.")
    return res
