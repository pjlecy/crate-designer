"""Pluggable CAD backend registry unifying native builders and universal CAD exports."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from ..models import CrateDesign


@dataclass(frozen=True)
class CadCapability:
    native_live: bool = False
    headless: bool = False
    drawing: bool = False
    bom_sheet: bool = False
    folders: bool = True
    colors: bool = True
    panel_transparency: bool = True


@dataclass(frozen=True)
class CadBackendInfo:
    id: str
    name: str
    file_ext: str
    available: bool
    version: str = ""
    executable: str = ""
    mode: str = ""
    capabilities: CadCapability = field(default_factory=CadCapability)
    notes: str = ""


class CadBackend:
    """Base adapter interface for a pluggable CAD build/export backend."""

    id: str = ""
    name: str = ""
    file_ext: str = ""

    def info(self) -> CadBackendInfo:
        raise NotImplementedError

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> Any:
        raise NotImplementedError

    def open_file(self, path: str | Path) -> bool:
        return False


class _SolidWorksBackend(CadBackend):
    id = "solidworks"
    name = "SolidWorks (2020-2026+)"
    file_ext = ".SLDPRT"

    def info(self) -> CadBackendInfo:
        from .solidworks_com import is_solidworks_available

        avail = is_solidworks_available()
        return CadBackendInfo(
            id=self.id,
            name=self.name,
            file_ext=self.file_ext,
            available=avail,
            mode="Windows COM Automation",
            capabilities=CadCapability(
                native_live=True,
                headless=False,
                drawing=True,
                bom_sheet=False,
                folders=True,
                colors=True,
                panel_transparency=True,
            ),
            notes="Builds multi-body .SLDPRT with folders, wood colors, translucent panels & optional .SLDDRW",
        )

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> Any:
        from .solidworks_com import export_solidworks

        return export_solidworks(
            design,
            output_path=output_path,
            drawing_template=opts.get("drawing_template") or None,
            visible=bool(opts.get("visible", True)),
        )


class _FreeCADBackend(CadBackend):
    id = "freecad"
    name = "FreeCAD (0.21 / 1.0 / 1.1+)"
    file_ext = ".FCStd"

    def info(self) -> CadBackendInfo:
        from .freecad_builder import find_freecad_cmd

        cmd = find_freecad_cmd()
        return CadBackendInfo(
            id=self.id,
            name=self.name,
            file_ext=self.file_ext,
            available=cmd is not None,
            executable=str(cmd or ""),
            mode="Headless CLI + Native GUI",
            capabilities=CadCapability(
                native_live=True,
                headless=True,
                drawing=True,
                bom_sheet=True,
                folders=True,
                colors=True,
                panel_transparency=True,
            ),
            notes="Builds native .FCStd assembly with GuiDocument visibility, BOM spreadsheet & TechDraw sheet",
        )

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> Any:
        from .freecad_builder import export_freecad

        return export_freecad(
            design,
            output_path=output_path,
            create_groups=bool(opts.get("create_groups", True)),
            include_bom_sheet=bool(opts.get("include_bom_sheet", True)),
            include_drawing=bool(opts.get("include_drawing", True)),
            drawing_template=opts.get("drawing_template") or None,
            open_in_gui=bool(opts.get("open_in_gui", False)),
        )

    def open_file(self, path: str | Path) -> bool:
        from .freecad_builder import open_in_freecad_gui

        return open_in_freecad_gui(path)


class _StepAssemblyBackend(CadBackend):
    id = "step_assembly"
    name = "Universal STEP Assembly (Creo / NX / CATIA / Shapr3D / Onshape / Alibre)"
    file_ext = ".step"

    def info(self) -> CadBackendInfo:
        return CadBackendInfo(
            id=self.id,
            name=self.name,
            file_ext=self.file_ext,
            available=True,
            mode="Pure Python ISO 10303-21 AP214 Assembly",
            capabilities=CadCapability(
                native_live=False,
                headless=True,
                drawing=False,
                bom_sheet=False,
                folders=True,
                colors=True,
                panel_transparency=True,
            ),
            notes="Hierarchical sub-assemblies per crate group with RGB wood colors and translucent panels",
        )

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> dict[str, Any]:
        from .step_export import export_step

        out = Path(output_path) if output_path else Path("Exports") / f"{design.job.job_no or 'crate_design'}.step"
        units = str(opts.get("units", "mm"))
        y_up = bool(opts.get("y_up", True))
        assembly = bool(opts.get("assembly", True))
        p = export_step(design, out, units=units, y_up=y_up, assembly=assembly)
        bodies_count = len([r for r in design.placement_rows if r.group.lower() != "notch"])
        return {"ok": True, "status": "OK", "path": str(p), "bodies_created": bodies_count}


class _InventorBackend(CadBackend):
    id = "inventor"
    name = "Autodesk Inventor (.IPT / .IAM / .IDW)"
    file_ext = ".ipt"

    def info(self) -> CadBackendInfo:
        from .inventor_com import is_inventor_available

        return CadBackendInfo(
            id=self.id,
            name=self.name,
            file_ext=self.file_ext,
            available=is_inventor_available(),
            mode="Windows COM Automation",
            capabilities=CadCapability(
                native_live=True,
                headless=False,
                drawing=True,
                bom_sheet=False,
                folders=True,
                colors=True,
                panel_transparency=True,
            ),
            notes="Builds parametric multi-body .IPT (or .IAM assembly) with wood colors & optional .IDW",
        )

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> Any:
        from .inventor_com import export_inventor

        return export_inventor(
            design,
            output_path=output_path,
            mode=str(opts.get("mode", "part")),
            drawing_template=opts.get("drawing_template") or None,
            visible=bool(opts.get("visible", True)),
        )


class _SolidEdgeBackend(CadBackend):
    id = "solidedge"
    name = "Siemens Solid Edge (.PAR / .DFT)"
    file_ext = ".par"

    def info(self) -> CadBackendInfo:
        from .solidedge_com import is_solidedge_available

        return CadBackendInfo(
            id=self.id,
            name=self.name,
            file_ext=self.file_ext,
            available=is_solidedge_available(),
            mode="Windows COM Automation",
            capabilities=CadCapability(
                native_live=True,
                headless=False,
                drawing=True,
                bom_sheet=False,
                folders=False,
                colors=True,
                panel_transparency=True,
            ),
            notes="Builds native multi-body .PAR extrusions with wood face styles & optional .DFT draft",
        )

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> Any:
        from .solidedge_com import export_solidedge

        return export_solidedge(
            design,
            output_path=output_path,
            drawing_template=opts.get("drawing_template") or None,
            visible=bool(opts.get("visible", True)),
        )


class _AutoCADBackend(CadBackend):
    id = "autocad"
    name = "AutoCAD / BricsCAD 3D Solids (.DWG)"
    file_ext = ".dwg"

    def info(self) -> CadBackendInfo:
        from .autocad_com import _detect_autocad_progid

        det = _detect_autocad_progid()
        label = det[1] if det else "AutoCAD / BricsCAD"
        return CadBackendInfo(
            id=self.id,
            name=f"{label} 3D Solids (.DWG)",
            file_ext=self.file_ext,
            available=det is not None,
            mode="Windows COM Automation",
            capabilities=CadCapability(
                native_live=True,
                headless=False,
                drawing=False,
                bom_sheet=False,
                folders=True,
                colors=True,
                panel_transparency=False,
            ),
            notes="Creates true 3D ACIS solids (AddBox / AddExtrudedSolid) organized by named wood layers",
        )

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> Any:
        from .autocad_com import export_autocad

        return export_autocad(
            design,
            output_path=output_path,
            units=str(opts.get("units", "in")),
            visible=bool(opts.get("visible", True)),
        )


class _Rhino3dmBackend(CadBackend):
    id = "rhino_3dm"
    name = "Rhinoceros 7 / 8 (.3dm)"
    file_ext = ".3dm"

    def info(self) -> CadBackendInfo:
        from .rhino_export import find_rhino_gui, is_rhino_3dm_available

        gui = find_rhino_gui()
        return CadBackendInfo(
            id=self.id,
            name=self.name,
            file_ext=self.file_ext,
            available=is_rhino_3dm_available(),
            executable=str(gui or ""),
            mode="Offline OpenNURBS .3dm + Optional GUI Launch",
            capabilities=CadCapability(
                native_live=bool(gui),
                headless=True,
                drawing=False,
                bom_sheet=False,
                folders=True,
                colors=True,
                panel_transparency=True,
            ),
            notes="Builds native Rhino .3dm with Crate::Folder layers, NURBS boxes, wood materials & BOM UserStrings",
        )

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> Any:
        from .rhino_export import export_rhino_3dm

        return export_rhino_3dm(
            design,
            output_path=output_path,
            units=str(opts.get("units", "in")),
            open_in_gui=bool(opts.get("open_in_gui", False)),
        )

    def open_file(self, path: str | Path) -> bool:
        from .rhino_export import open_in_rhino

        return open_in_rhino(path)


class _Dxf3dBackend(CadBackend):
    id = "dxf_3d"
    name = "3D Layered DXF (AutoCAD / BricsCAD / Rhino / SketchUp)"
    file_ext = ".dxf"

    def info(self) -> CadBackendInfo:
        return CadBackendInfo(
            id=self.id,
            name=self.name,
            file_ext=self.file_ext,
            available=True,
            mode="Pure Python R12 3D Face Mesh + Layers",
            capabilities=CadCapability(
                native_live=False,
                headless=True,
                drawing=False,
                bom_sheet=False,
                folders=True,
                colors=True,
                panel_transparency=False,
            ),
            notes="Universal layered 3DFACE mesh grouped by crate sub-assembly layers",
        )

    def build(self, design: CrateDesign, output_path: str | Path | None = None, **opts: Any) -> dict[str, Any]:
        from .dxf_export import export_dxf_3d

        out = Path(output_path) if output_path else Path("Exports") / f"{design.job.job_no or 'crate_design'}_3d.dxf"
        units = str(opts.get("units", "in"))
        y_up = bool(opts.get("y_up", False))
        p = export_dxf_3d(design, out, units=units, y_up=y_up)
        bodies_count = len([r for r in design.placement_rows if r.group.lower() != "notch"])
        return {"ok": True, "status": "OK", "path": str(p), "bodies_created": bodies_count}


class CadRegistry:
    """Registry storing available CAD backends in priority display order."""

    def __init__(self) -> None:
        self._backends: dict[str, CadBackend] = {}

    def register(self, backend: CadBackend) -> None:
        self._backends[backend.id] = backend

    def get(self, backend_id: str) -> CadBackend | None:
        return self._backends.get((backend_id or "").strip().lower())

    def list_info(self) -> list[CadBackendInfo]:
        return [b.info() for b in self._backends.values()]


DEFAULT_CAD_REGISTRY = CadRegistry()
DEFAULT_CAD_REGISTRY.register(_SolidWorksBackend())
DEFAULT_CAD_REGISTRY.register(_FreeCADBackend())
DEFAULT_CAD_REGISTRY.register(_InventorBackend())
DEFAULT_CAD_REGISTRY.register(_SolidEdgeBackend())
DEFAULT_CAD_REGISTRY.register(_AutoCADBackend())
DEFAULT_CAD_REGISTRY.register(_Rhino3dmBackend())
DEFAULT_CAD_REGISTRY.register(_StepAssemblyBackend())
DEFAULT_CAD_REGISTRY.register(_Dxf3dBackend())


def list_cad_backends() -> list[CadBackendInfo]:
    return DEFAULT_CAD_REGISTRY.list_info()


def get_cad_backend(backend_id: str) -> CadBackend | None:
    return DEFAULT_CAD_REGISTRY.get(backend_id)
