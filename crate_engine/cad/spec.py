"""Shared CAD Build Specification (canonical intermediate representation for all CAD backends)."""
from __future__ import annotations

from dataclasses import dataclass, field

from ..catalog import num_txt
from ..models import (
    CrateDesign,
    HardwareLine,
    JobSpec,
    LumberBomLine,
    PanelBomLine,
    PurchaseSummary,
)
from .geometry3d import Vec3, _ear_clip_face, build_solid_primitives

FOLDER_ORDER: tuple[str, ...] = (
    "Skids",
    "Stringers",
    "Deck",
    "Side_Walls",
    "End_Walls",
    "Lid",
    "Panels",
    "Braces_Runners",
)


def group_folder_name(group: str) -> str:
    """Map a member/panel group name into its canonical CAD assembly/tree folder."""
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


@dataclass
class CadBodySpec:
    """One closed-manifold solid body with grouping, saw cut metadata, and appearance."""

    member_id: str
    group: str
    folder: str
    profile: str
    description: str
    is_panel: bool
    color_rgb: tuple[int, int, int]
    transparency: float
    cut_length_in: float
    vertices_in: list[Vec3]
    faces: list[list[int]]
    normals: list[Vec3]


@dataclass
class CadBuildSpec:
    """Normalized multi-body crate representation shared across all CAD exporters."""

    job: JobSpec
    od_in: tuple[float, float, float]
    status_short: str
    bodies: list[CadBodySpec]
    folders: dict[str, list[CadBodySpec]]
    lumber_bom: list[LumberBomLine] = field(default_factory=list)
    panel_bom: list[PanelBomLine] = field(default_factory=list)
    hardware_bom: list[HardwareLine] = field(default_factory=list)
    purchase: PurchaseSummary | None = None
    custom_properties: dict[str, str] = field(default_factory=dict)


def _saw_cut_by_member_id(design: CrateDesign) -> dict[str, float]:
    """Map non-notch PlacementRow member_id to sawyer cut length in inches (including Diag ceil_q)."""
    out: dict[str, float] = {}
    body_rows = [r for r in design.placement_rows if r.group.strip().lower() != "notch"]
    r_idx = 0
    cnt: dict[str, int] = {}
    for m in design.members:
        k = m.line_key
        cnt[k] = cnt.get(k, 0) + 1
        idx = cnt[k]
        jt = design.splice_joints.get(f"{k}#{idx}")
        spliced = False
        if jt is not None:
            u, _ = jt
            L = math.sqrt((m.x2 - m.x1) ** 2 + (m.y2 - m.y1) ** 2 + (m.z2 - m.z1) ** 2)
            spliced = L > 0 and 0 < u < L
        if spliced and r_idx + 1 < len(body_rows):
            r1 = body_rows[r_idx]
            r2 = body_rows[r_idx + 1]
            out[r1.member_id] = float(r1.length)
            out[r2.member_id] = float(r2.length)
            r_idx += 2
        elif r_idx < len(body_rows):
            row = body_rows[r_idx]
            out[row.member_id] = float(m.cut_in)
            r_idx += 1
    while r_idx < len(body_rows):
        row = body_rows[r_idx]
        out[row.member_id] = float(row.length)
        r_idx += 1
    return out


def build_cad_spec(design: CrateDesign, sw_y_up: bool = False) -> CadBuildSpec:
    """Build the unified CadBuildSpec from a CrateDesign."""
    solids = build_solid_primitives(design, sw_y_up=sw_y_up)
    cut_by_id = _saw_cut_by_member_id(design)
    len_by_id = {r.member_id: float(r.length) for r in design.placement_rows}

    bodies: list[CadBodySpec] = []
    folders: dict[str, list[CadBodySpec]] = {fn: [] for fn in FOLDER_ORDER}

    for b in solids:
        folder = group_folder_name(b.group)
        cut_len = cut_by_id.get(b.member_id, len_by_id.get(b.member_id, 0.0))
        spec_body = CadBodySpec(
            member_id=b.member_id,
            group=b.group,
            folder=folder,
            profile=b.profile_key,
            description=b.description,
            is_panel=b.is_panel,
            color_rgb=b.color_rgb,
            transparency=0.45 if b.is_panel else 0.0,
            cut_length_in=cut_len,
            vertices_in=list(b.vertices),
            faces=[list(f) for f in b.faces],
            normals=list(b.normals),
        )
        bodies.append(spec_body)
        folders.setdefault(folder, []).append(spec_body)

    folders = {k: v for k, v in folders.items() if v}
    geom = design.geom
    props = {
        "JobNo": design.job.job_no or "Unassigned",
        "Customer": design.job.customer or "",
        "Product": design.job.product or "",
        "CrateOD": f"{num_txt(geom.od_l)} x {num_txt(geom.od_w)} x {num_txt(geom.od_h)} in",
        "ProductWeightInfo": str(design.rules.weight_line or ""),
        "BoardFeet": f"{design.purchase.total_board_feet:.1f}",
        "Generator": "crate-engine",
    }

    return CadBuildSpec(
        job=design.job,
        od_in=(float(geom.od_l), float(geom.od_w), float(geom.od_h)),
        status_short=design.status_short,
        bodies=bodies,
        folders=folders,
        lumber_bom=list(design.lumber_bom),
        panel_bom=list(design.panel_bom),
        hardware_bom=list(design.hardware_bom),
        purchase=design.purchase,
        custom_properties={k: v for k, v in props.items() if v},
    )


@dataclass(frozen=True)
class ExtrusionProfile:
    """2D planar profile extruded along one world coordinate axis (X, Y, or Z)."""

    axis: str
    start_in: float
    depth_in: float
    loop_2d_in: list[tuple[float, float]]


def is_axis_aligned_box(
    body: CadBodySpec,
) -> tuple[float, float, float, float, float, float] | None:
    """Return (xmin, ymin, zmin, xmax, ymax, zmax) if body is an axis-aligned rectangular box."""
    if len(body.vertices_in) != 8 or len(body.faces) != 6 or len(body.normals) != 6:
        return None
    for n in body.normals:
        if max(abs(n[0]), abs(n[1]), abs(n[2])) < 0.999:
            return None
    xs = [v[0] for v in body.vertices_in]
    ys = [v[1] for v in body.vertices_in]
    zs = [v[2] for v in body.vertices_in]
    xmin, xmax = min(xs), max(xs)
    ymin, ymax = min(ys), max(ys)
    zmin, zmax = min(zs), max(zs)
    if (xmax - xmin) <= 1e-6 or (ymax - ymin) <= 1e-6 or (zmax - zmin) <= 1e-6:
        return None
    corners: set[tuple[int, int, int]] = set()
    for vx, vy, vz in body.vertices_in:
        if min(abs(vx - xmin), abs(vx - xmax)) > 1e-4:
            return None
        if min(abs(vy - ymin), abs(vy - ymax)) > 1e-4:
            return None
        if min(abs(vz - zmin), abs(vz - zmax)) > 1e-4:
            return None
        corners.add((0 if abs(vx - xmin) <= 1e-4 else 1, 0 if abs(vy - ymin) <= 1e-4 else 1, 0 if abs(vz - zmin) <= 1e-4 else 1))
    if len(corners) != 8:
        return None
    return (xmin, ymin, zmin, xmax, ymax, zmax)


def _project_2d(v: Vec3, ax_idx: int) -> tuple[float, float]:
    if ax_idx == 2:
        return (v[0], v[1])
    if ax_idx == 1:
        return (v[0], v[2])
    return (v[1], v[2])


def extract_extrusion_profile(body: CadBodySpec) -> ExtrusionProfile | None:
    """Extract an axis-aligned planar extrusion profile for a CadBodySpec."""
    verts = body.vertices_in
    if not verts or not body.faces or len(body.normals) != len(body.faces):
        return None

    axes = ("X", "Y", "Z")
    candidates: list[tuple[int, float, int, float, float, list[int]]] = []

    for ax_idx in (0, 1, 2):
        neg_caps: list[list[int]] = []
        pos_caps: list[list[int]] = []
        for face, nrm in zip(body.faces, body.normals):
            if nrm[ax_idx] <= -0.999:
                neg_caps.append(face)
            elif nrm[ax_idx] >= 0.999:
                pos_caps.append(face)
        if len(neg_caps) != 1 or len(pos_caps) != 1:
            continue
        neg_face = neg_caps[0]
        pos_face = pos_caps[0]
        if len(neg_face) < 3 or len(neg_face) != len(pos_face):
            continue

        start = sum(verts[i][ax_idx] for i in neg_face) / len(neg_face)
        end = sum(verts[i][ax_idx] for i in pos_face) / len(pos_face)
        depth = end - start
        if depth <= 1e-4:
            continue

        valid_verts = True
        for v in verts:
            c = v[ax_idx]
            if min(abs(c - start), abs(c - end)) > 1e-3:
                valid_verts = False
                break
        if not valid_verts:
            continue

        # Prefer largest cap polygon vertex count, breaking ties by smallest extrusion depth
        candidates.append((len(neg_face), -depth, ax_idx, start, depth, neg_face))

    if not candidates:
        return None

    candidates.sort(key=lambda item: (item[0], item[1]), reverse=True)
    _, _, ax_idx, start, depth, neg_face = candidates[0]

    raw_pts = [_project_2d(verts[i], ax_idx) for i in neg_face]
    loop: list[tuple[float, float]] = []
    for pt in raw_pts:
        if not loop or (abs(pt[0] - loop[-1][0]) > 1e-6 or abs(pt[1] - loop[-1][1]) > 1e-6):
            loop.append(pt)
    if len(loop) > 1 and abs(loop[0][0] - loop[-1][0]) <= 1e-6 and abs(loop[0][1] - loop[-1][1]) <= 1e-6:
        loop.pop()
    if len(loop) < 3:
        return None

    area2 = sum(
        loop[i][0] * loop[(i + 1) % len(loop)][1]
        - loop[(i + 1) % len(loop)][0] * loop[i][1]
        for i in range(len(loop))
    )
    if area2 < 0.0:
        loop.reverse()

    return ExtrusionProfile(
        axis=axes[ax_idx],
        start_in=float(start),
        depth_in=float(depth),
        loop_2d_in=loop,
    )


def cad_body_triangles(body: CadBodySpec) -> list[tuple[Vec3, Vec3, Vec3]]:
    """Triangulate all faces of a CadBodySpec using concave-safe ear clipping."""
    tris: list[tuple[Vec3, Vec3, Vec3]] = []
    for loop, nrm in zip(body.faces, body.normals):
        for _, pa, pb, pc in _ear_clip_face(body.vertices_in, loop, nrm):
            tris.append((pa, pb, pc))
    return tris
