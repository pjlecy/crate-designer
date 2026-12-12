"""Universal 3D geometry, SolidWorks COM, FreeCAD, Inventor, Solid Edge, AutoCAD, Rhino, STEP, DXF, and mesh exporters."""
from __future__ import annotations

from importlib import import_module
from typing import Any

_LAZY_MAP: dict[str, tuple[str, str]] = {
    "AutoCADResult": (".autocad_com", "AutoCADResult"),
    "export_autocad": (".autocad_com", "export_autocad"),
    "is_autocad_available": (".autocad_com", "is_autocad_available"),
    "export_dxf": (".dxf_export", "export_dxf"),
    "export_dxf_3d": (".dxf_export", "export_dxf_3d"),
    "render_dxf_3d_text": (".dxf_export", "render_dxf_3d_text"),
    "render_dxf_text": (".dxf_export", "render_dxf_text"),
    "FreeCADResult": (".freecad_builder", "FreeCADResult"),
    "export_freecad": (".freecad_builder", "export_freecad"),
    "find_freecad_cmd": (".freecad_builder", "find_freecad_cmd"),
    "find_freecad_gui": (".freecad_builder", "find_freecad_gui"),
    "is_freecad_available": (".freecad_builder", "is_freecad_available"),
    "open_in_freecad_gui": (".freecad_builder", "open_in_freecad_gui"),
    "SolidBody": (".geometry3d", "SolidBody"),
    "build_solid_primitives": (".geometry3d", "build_solid_primitives"),
    "placement_row_frame": (".geometry3d", "placement_row_frame"),
    "InventorResult": (".inventor_com", "InventorResult"),
    "export_inventor": (".inventor_com", "export_inventor"),
    "is_inventor_available": (".inventor_com", "is_inventor_available"),
    "export_obj": (".mesh_export", "export_obj"),
    "export_stl": (".mesh_export", "export_stl"),
    "render_obj_mtl": (".mesh_export", "render_obj_mtl"),
    "render_stl_bytes": (".mesh_export", "render_stl_bytes"),
    "DEFAULT_CAD_REGISTRY": (".registry", "DEFAULT_CAD_REGISTRY"),
    "CadBackend": (".registry", "CadBackend"),
    "CadBackendInfo": (".registry", "CadBackendInfo"),
    "CadCapability": (".registry", "CadCapability"),
    "CadRegistry": (".registry", "CadRegistry"),
    "get_cad_backend": (".registry", "get_cad_backend"),
    "list_cad_backends": (".registry", "list_cad_backends"),
    "RhinoResult": (".rhino_export", "RhinoResult"),
    "export_rhino_3dm": (".rhino_export", "export_rhino_3dm"),
    "find_rhino_gui": (".rhino_export", "find_rhino_gui"),
    "is_rhino_3dm_available": (".rhino_export", "is_rhino_3dm_available"),
    "open_in_rhino": (".rhino_export", "open_in_rhino"),
    "render_rhino_3dm_bytes": (".rhino_export", "render_rhino_3dm_bytes"),
    "SolidEdgeResult": (".solidedge_com", "SolidEdgeResult"),
    "export_solidedge": (".solidedge_com", "export_solidedge"),
    "is_solidedge_available": (".solidedge_com", "is_solidedge_available"),
    "SolidWorksResult": (".solidworks_com", "SolidWorksResult"),
    "export_solidworks": (".solidworks_com", "export_solidworks"),
    "is_solidworks_available": (".solidworks_com", "is_solidworks_available"),
    "FOLDER_ORDER": (".spec", "FOLDER_ORDER"),
    "CadBodySpec": (".spec", "CadBodySpec"),
    "CadBuildSpec": (".spec", "CadBuildSpec"),
    "ExtrusionProfile": (".spec", "ExtrusionProfile"),
    "build_cad_spec": (".spec", "build_cad_spec"),
    "cad_body_triangles": (".spec", "cad_body_triangles"),
    "extract_extrusion_profile": (".spec", "extract_extrusion_profile"),
    "group_folder_name": (".spec", "group_folder_name"),
    "is_axis_aligned_box": (".spec", "is_axis_aligned_box"),
    "export_step": (".step_export", "export_step"),
    "render_step_text": (".step_export", "render_step_text"),
}

__all__ = sorted(_LAZY_MAP.keys())


def __getattr__(name: str) -> Any:
    target = _LAZY_MAP.get(name)
    if target is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    mod_rel, attr = target
    mod = import_module(mod_rel, __name__)
    val = getattr(mod, attr)
    globals()[name] = val
    return val
