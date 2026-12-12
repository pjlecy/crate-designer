"""Pure-Python DXF R12 (AC1009) 2D sheet nesting layout exporter."""
from __future__ import annotations

from pathlib import Path

from ..catalog import num_txt
from ..models import CrateDesign
from .spec import FOLDER_ORDER, build_cad_spec, cad_body_triangles

_FOLDER_ACI_COLORS: dict[str, int] = {
    "Skids": 34,
    "Stringers": 42,
    "Deck": 52,
    "Side_Walls": 40,
    "End_Walls": 32,
    "Lid": 50,
    "Panels": 252,
    "Braces_Runners": 30,
}


def _dxf_pair(code: int | str, value: object) -> list[str]:
    return [f"  {code}", str(value)]


def _rect_polyline(layer: str, x: float, y: float, w: float, h: float) -> list[str]:
    pts = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
    out: list[str] = []
    out.extend(_dxf_pair(0, "POLYLINE"))
    out.extend(_dxf_pair(8, layer))
    out.extend(_dxf_pair(66, 1))
    out.extend(_dxf_pair(70, 1))  # closed loop
    for px, py in pts:
        out.extend(_dxf_pair(0, "VERTEX"))
        out.extend(_dxf_pair(8, layer))
        out.extend(_dxf_pair(10, f"{px:.4f}"))
        out.extend(_dxf_pair(20, f"{py:.4f}"))
        out.extend(_dxf_pair(30, "0.0"))
    out.extend(_dxf_pair(0, "SEQEND"))
    return out


def _text_entity(
    layer: str,
    x: float,
    y: float,
    height: float,
    text: str,
    center_h: bool = False,
    center_v: bool = False,
) -> list[str]:
    clean = (text or "").replace("\n", " ").replace("\r", " ")
    out: list[str] = []
    out.extend(_dxf_pair(0, "TEXT"))
    out.extend(_dxf_pair(8, layer))
    out.extend(_dxf_pair(10, f"{x:.4f}"))
    out.extend(_dxf_pair(20, f"{y:.4f}"))
    out.extend(_dxf_pair(30, "0.0"))
    out.extend(_dxf_pair(40, f"{max(0.5, height):.4f}"))
    out.extend(_dxf_pair(1, clean))
    if center_h or center_v:
        out.extend(_dxf_pair(72, 1 if center_h else 0))
        out.extend(_dxf_pair(73, 2 if center_v else 0))
        out.extend(_dxf_pair(11, f"{x:.4f}"))
        out.extend(_dxf_pair(21, f"{y:.4f}"))
        out.extend(_dxf_pair(31, "0.0"))
    return out


def _layer_entry(name: str, color: int) -> list[str]:
    out: list[str] = []
    out.extend(_dxf_pair(0, "LAYER"))
    out.extend(_dxf_pair(2, name))
    out.extend(_dxf_pair(70, 0))
    out.extend(_dxf_pair(62, color))
    out.extend(_dxf_pair(6, "CONTINUOUS"))
    return out


def render_dxf_text(
    design: CrateDesign,
    sheet_gap_in: float = 8.0,
    row_gap_in: float = 16.0,
) -> str:
    """Render nested panel sheet layouts into a DXF R12 (AC1009) ASCII document."""
    lines: list[str] = []
    # HEADER
    lines.extend(_dxf_pair(0, "SECTION"))
    lines.extend(_dxf_pair(2, "HEADER"))
    lines.extend(_dxf_pair(9, "$ACADVER"))
    lines.extend(_dxf_pair(1, "AC1009"))
    lines.extend(_dxf_pair(9, "$INSUNITS"))
    lines.extend(_dxf_pair(70, 1))  # inches
    lines.extend(_dxf_pair(0, "ENDSEC"))

    # TABLES (LAYERS)
    lines.extend(_dxf_pair(0, "SECTION"))
    lines.extend(_dxf_pair(2, "TABLES"))
    lines.extend(_dxf_pair(0, "TABLE"))
    lines.extend(_dxf_pair(2, "LAYER"))
    lines.extend(_dxf_pair(70, 3))
    lines.extend(_layer_entry("SHEET_OUTLINE", 7))
    lines.extend(_layer_entry("CUT_PIECES", 3))
    lines.extend(_layer_entry("LABELS", 5))
    lines.extend(_dxf_pair(0, "ENDTAB"))
    lines.extend(_dxf_pair(0, "ENDSEC"))

    # ENTITIES
    lines.extend(_dxf_pair(0, "SECTION"))
    lines.extend(_dxf_pair(2, "ENTITIES"))

    y_cursor = 0.0
    nests = list(design.panel_nest.values())
    if not nests or all(not n.sheets for n in nests):
        lines.extend(_text_entity("LABELS", 0.0, 0.0, 2.5, "No sheet panels in this crate design"))
    else:
        for nest in nests:
            if not nest.sheets:
                continue
            max_h = max(s.sheet_h_in for s in nest.sheets)
            x_cursor = 0.0
            for sheet in nest.sheets:
                lines.extend(_rect_polyline("SHEET_OUTLINE", x_cursor, y_cursor, sheet.sheet_w_in, sheet.sheet_h_in))
                title = (
                    f"{nest.material} Sheet #{sheet.sheet_no} "
                    f"({num_txt(sheet.sheet_w_in)}x{num_txt(sheet.sheet_h_in)})"
                )
                lines.extend(_text_entity("LABELS", x_cursor, y_cursor + sheet.sheet_h_in + 2.0, 2.0, title))
                for cut in sheet.cuts:
                    cx = x_cursor + cut.x_in
                    cy = y_cursor + cut.y_in
                    lines.extend(_rect_polyline("CUT_PIECES", cx, cy, cut.w_in, cut.h_in))
                    th = min(1.8, max(0.6, min(cut.w_in, cut.h_in) * 0.12))
                    lbl = f"{cut.desc} ({num_txt(cut.w_in)}x{num_txt(cut.h_in)})"
                    lines.extend(
                        _text_entity(
                            "LABELS",
                            cx + cut.w_in / 2.0,
                            cy + cut.h_in / 2.0,
                            th,
                            lbl,
                            center_h=True,
                            center_v=True,
                        )
                    )
                x_cursor += sheet.sheet_w_in + sheet_gap_in
            y_cursor += max_h + row_gap_in

    lines.extend(_dxf_pair(0, "ENDSEC"))
    lines.extend(_dxf_pair(0, "EOF"))
    return "\n".join(lines) + "\n"


def export_dxf(design: CrateDesign, path: str | Path, sheet_gap_in: float = 8.0) -> Path:
    """Write nested 2D sheet layouts to a DXF R12 file."""
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(render_dxf_text(design, sheet_gap_in=sheet_gap_in), encoding="utf-8")
    return out


def _dxf_3dface(
    layer: str,
    p1: tuple[float, float, float],
    p2: tuple[float, float, float],
    p3: tuple[float, float, float],
) -> list[str]:
    out: list[str] = []
    out.extend(_dxf_pair(0, "3DFACE"))
    out.extend(_dxf_pair(8, layer))
    out.extend(_dxf_pair(10, f"{p1[0]:.6f}"))
    out.extend(_dxf_pair(20, f"{p1[1]:.6f}"))
    out.extend(_dxf_pair(30, f"{p1[2]:.6f}"))
    out.extend(_dxf_pair(11, f"{p2[0]:.6f}"))
    out.extend(_dxf_pair(21, f"{p2[1]:.6f}"))
    out.extend(_dxf_pair(31, f"{p2[2]:.6f}"))
    out.extend(_dxf_pair(12, f"{p3[0]:.6f}"))
    out.extend(_dxf_pair(22, f"{p3[1]:.6f}"))
    out.extend(_dxf_pair(32, f"{p3[2]:.6f}"))
    out.extend(_dxf_pair(13, f"{p3[0]:.6f}"))
    out.extend(_dxf_pair(23, f"{p3[1]:.6f}"))
    out.extend(_dxf_pair(33, f"{p3[2]:.6f}"))
    return out


def render_dxf_3d_text(
    design: CrateDesign,
    units: str = "in",
    y_up: bool = False,
) -> str:
    """Render all 3D solid crate bodies into a layered DXF R12 (AC1009) ASCII document."""
    u = (units or "in").strip().lower()
    if u not in ("in", "mm"):
        raise ValueError(f"Unsupported DXF 3D units '{units}'; use 'in' or 'mm'")
    scale = 25.4 if u == "mm" else 1.0
    insunits = 4 if u == "mm" else 1

    spec = build_cad_spec(design, sw_y_up=y_up)
    layer_names = [fn for fn in FOLDER_ORDER if fn in spec.folders]
    for fn in spec.folders:
        if fn not in layer_names:
            layer_names.append(fn)

    lines: list[str] = []
    # HEADER
    lines.extend(_dxf_pair(0, "SECTION"))
    lines.extend(_dxf_pair(2, "HEADER"))
    lines.extend(_dxf_pair(9, "$ACADVER"))
    lines.extend(_dxf_pair(1, "AC1009"))
    lines.extend(_dxf_pair(9, "$INSUNITS"))
    lines.extend(_dxf_pair(70, insunits))
    lines.extend(_dxf_pair(0, "ENDSEC"))

    # TABLES (LAYERS)
    lines.extend(_dxf_pair(0, "SECTION"))
    lines.extend(_dxf_pair(2, "TABLES"))
    lines.extend(_dxf_pair(0, "TABLE"))
    lines.extend(_dxf_pair(2, "LAYER"))
    lines.extend(_dxf_pair(70, len(layer_names)))
    for fn in layer_names:
        lines.extend(_layer_entry(fn, _FOLDER_ACI_COLORS.get(fn, 7)))
    lines.extend(_dxf_pair(0, "ENDTAB"))
    lines.extend(_dxf_pair(0, "ENDSEC"))

    # ENTITIES
    lines.extend(_dxf_pair(0, "SECTION"))
    lines.extend(_dxf_pair(2, "ENTITIES"))
    for body in spec.bodies:
        layer = body.folder or "Braces_Runners"
        for pa, pb, pc in cad_body_triangles(body):
            lines.extend(
                _dxf_3dface(
                    layer,
                    (pa[0] * scale, pa[1] * scale, pa[2] * scale),
                    (pb[0] * scale, pb[1] * scale, pb[2] * scale),
                    (pc[0] * scale, pc[1] * scale, pc[2] * scale),
                )
            )

    lines.extend(_dxf_pair(0, "ENDSEC"))
    lines.extend(_dxf_pair(0, "EOF"))
    return "\n".join(lines) + "\n"


def export_dxf_3d(
    design: CrateDesign,
    path: str | Path,
    units: str = "in",
    y_up: bool = False,
) -> Path:
    """Write a layered 3D DXF R12 file containing all crate solids."""
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(render_dxf_3d_text(design, units=units, y_up=y_up), encoding="utf-8")
    return out
