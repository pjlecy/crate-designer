"""3D B-Rep solid primitives (oriented members, panels, and notched skids)."""
from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Iterable

from ..models import CrateDesign, PlacementRow

Vec3 = tuple[float, float, float]

_FALLBACK_RGB: dict[str, tuple[int, int, int]] = {
    "skid": (205, 172, 122),
    "stringer": (214, 181, 131),
    "deck": (226, 196, 146),
    "deckfiller": (226, 196, 146),
    "paneldeck": (226, 196, 146),
    "panelside": (196, 158, 104),
    "panelend": (196, 158, 104),
    "panellid": (196, 158, 104),
    "siderail": (222, 190, 140),
    "sidevert": (222, 190, 140),
    "endrail": (222, 190, 140),
    "endvert": (222, 190, 140),
    "lidcleat": (222, 190, 140),
    "lidcross": (222, 190, 140),
    "lidjoist": (222, 190, 140),
    "lidledger": (218, 174, 112),
    "diag": (210, 176, 124),
    "deckblock": (210, 176, 124),
    "runner": (200, 166, 116),
}


def parse_rgb(color_str: str, group: str = "") -> tuple[int, int, int]:
    """Parse 'R;G;B' or 'R,G,B' string, falling back to sensible lumber/OSB hues."""
    raw = (color_str or "").strip().replace(";", ",")
    if raw:
        parts = [p.strip() for p in raw.split(",") if p.strip()]
        if len(parts) == 3:
            try:
                vals = tuple(max(0, min(255, int(float(p)))) for p in parts)
                return vals[0], vals[1], vals[2]
            except ValueError:
                pass
    return _FALLBACK_RGB.get((group or "").strip().lower(), (208, 176, 128))


def _sub(a: Vec3, b: Vec3) -> Vec3:
    return (a[0] - b[0], a[1] - b[1], a[2] - b[2])


def _cross(a: Vec3, b: Vec3) -> Vec3:
    return (
        a[1] * b[2] - a[2] * b[1],
        a[2] * b[0] - a[0] * b[2],
        a[0] * b[1] - a[1] * b[0],
    )


def _dot(a: Vec3, b: Vec3) -> float:
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def _norm(v: Vec3) -> Vec3:
    n = math.sqrt(v[0] * v[0] + v[1] * v[1] + v[2] * v[2])
    if n <= 1e-12:
        return (0.0, 0.0, 0.0)
    return (v[0] / n, v[1] / n, v[2] / n)


def csv_to_sw(p: Vec3) -> Vec3:
    """Convert crate (x len, y width, z up) to SolidWorks (x len, y up, z=-width)."""
    return (p[0], p[2], -p[1])


def placement_row_frame(
    row: PlacementRow, sw_y_up: bool = True
) -> tuple[Vec3, Vec3, Vec3, Vec3, Vec3] | None:
    """Return (origin, e1, e2, e3, sizes) in inches matching ExportCrateWeldment.bas."""
    p1 = [row.x1, row.y1, row.z1]
    p2 = [row.x2, row.y2, row.z2]
    ta = "XYZ".find((row.thick_axis or " ")[:1].upper())
    is_panel = row.group.strip().lower().startswith("panel")

    if is_panel:
        if ta < 0:
            ta = min(range(3), key=lambda i: abs(p2[i] - p1[i]))
        ext = [abs(p2[i] - p1[i]) for i in range(3)]
        o = [min(p1[i], p2[i]) for i in range(3)]
        for i in range(3):
            if i == ta:
                ext[i] = row.thick_in
                o[i] = (p1[i] + p2[i]) / 2.0 - row.thick_in / 2.0
        if any(e <= 1e-4 for e in ext):
            return None
        e1 = (1.0, 0.0, 0.0)
        e2 = (0.0, 1.0, 0.0)
        e3 = (0.0, 0.0, 1.0)
        orig = (o[0], o[1], o[2])
        sz = (ext[0], ext[1], ext[2])
    else:
        d = [p2[i] - p1[i] for i in range(3)]
        run_len = math.sqrt(d[0] * d[0] + d[1] * d[1] + d[2] * d[2])
        if run_len < 1e-4 or row.face_in <= 0 or row.thick_in <= 0:
            return None
        e1 = (d[0] / run_len, d[1] / run_len, d[2] / run_len)
        if ta < 0:
            ta = 2
        up = [0.0, 0.0, 0.0]
        up[ta] = 1.0
        if abs(e1[ta]) > 0.999:
            up = [0.0, 0.0, 0.0]
            up[1 if ta == 0 else 0] = 1.0
        proj = _dot(tuple(up), e1)
        e3 = _norm((up[0] - proj * e1[0], up[1] - proj * e1[1], up[2] - proj * e1[2]))
        e2 = _cross(e3, e1)
        orig = (
            p1[0] - e2[0] * row.face_in / 2.0 - e3[0] * row.thick_in / 2.0,
            p1[1] - e2[1] * row.face_in / 2.0 - e3[1] * row.thick_in / 2.0,
            p1[2] - e2[2] * row.face_in / 2.0 - e3[2] * row.thick_in / 2.0,
        )
        sz = (run_len, row.face_in, row.thick_in)

    if sw_y_up:
        orig = csv_to_sw(orig)
        e1 = csv_to_sw(e1)
        e2 = csv_to_sw(e2)
        e3 = csv_to_sw(e3)

    return orig, e1, e2, e3, sz


def _face_normal(verts: list[Vec3], loop: list[int]) -> Vec3:
    """Newell's method for planar polygon normal (handles concave polygons cleanly)."""
    nx = ny = nz = 0.0
    n = len(loop)
    for i in range(n):
        c = verts[loop[i]]
        nxt = verts[loop[(i + 1) % n]]
        nx += (c[1] - nxt[1]) * (c[2] + nxt[2])
        ny += (c[2] - nxt[2]) * (c[0] + nxt[0])
        nz += (c[0] - nxt[0]) * (c[1] + nxt[1])
    return _norm((nx, ny, nz))


def _ensure_outward_faces(verts: list[Vec3], faces: list[list[int]]) -> tuple[list[list[int]], list[Vec3]]:
    """Verify outward face winding via signed volume; flip all faces if inside-out."""
    normals = [_face_normal(verts, f) for f in faces]
    vol6 = 0.0
    for f, nrm in zip(faces, normals):
        a = verts[f[0]]
        for i in range(1, len(f) - 1):
            b = verts[f[i]]
            c = verts[f[i + 1]]
            vol6 += _dot(a, _cross(b, c))
    if vol6 < 0.0:
        faces = [list(reversed(f)) for f in faces]
        normals = [(-n[0], -n[1], -n[2]) for n in normals]
    return faces, normals


def _ear_clip_face(verts: list[Vec3], loop: list[int], normal: Vec3) -> list[tuple[Vec3, Vec3, Vec3, Vec3]]:
    """Triangulate any simple planar polygon (including concave notched skids) by ear clipping."""
    dedup: list[int] = []
    for idx in loop:
        if not dedup or sum(c * c for c in _sub(verts[idx], verts[dedup[-1]])) > 1e-12:
            dedup.append(idx)
    if len(dedup) > 1 and sum(c * c for c in _sub(verts[dedup[0]], verts[dedup[-1]])) <= 1e-12:
        dedup.pop()
    if len(dedup) < 3:
        return []
    if len(dedup) == 3:
        pa, pb, pc = verts[dedup[0]], verts[dedup[1]], verts[dedup[2]]
        cp = _cross(_sub(pb, pa), _sub(pc, pa))
        if _dot(cp, cp) <= 1e-16:
            return []
        if _dot(cp, normal) < 0:
            return [(normal, pa, pc, pb)]
        return [(normal, pa, pb, pc)]

    # Build orthonormal basis (u, v) on the face plane so (u x v) == normal
    ref = (1.0, 0.0, 0.0) if abs(normal[0]) < 0.8 else (0.0, 1.0, 0.0)
    u = _norm(_cross(ref, normal))
    v = _norm(_cross(normal, u))
    origin = verts[dedup[0]]

    def proj2d(idx: int) -> tuple[float, float]:
        d = _sub(verts[idx], origin)
        return (_dot(d, u), _dot(d, v))

    pts2d = {idx: proj2d(idx) for idx in dedup}
    rem = list(dedup)

    def area2(p: tuple[float, float], q: tuple[float, float], r: tuple[float, float]) -> float:
        return (q[0] - p[0]) * (r[1] - p[1]) - (q[1] - p[1]) * (r[0] - p[0])

    def in_tri(p: tuple[float, float], a: tuple[float, float], b: tuple[float, float], c: tuple[float, float]) -> bool:
        c1 = area2(a, b, p)
        c2 = area2(b, c, p)
        c3 = area2(c, a, p)
        return (c1 >= -1e-9) and (c2 >= -1e-9) and (c3 >= -1e-9)

    # Ensure CCW in 2D (u, v) order
    signed_a = sum(
        pts2d[rem[i]][0] * pts2d[rem[(i + 1) % len(rem)]][1]
        - pts2d[rem[(i + 1) % len(rem)]][0] * pts2d[rem[i]][1]
        for i in range(len(rem))
    )
    if signed_a < 0:
        rem.reverse()

    tris: list[tuple[Vec3, Vec3, Vec3, Vec3]] = []
    guard = 0
    while len(rem) > 3 and guard < len(dedup) * len(dedup) + 8:
        guard += 1
        ear_found = False
        m = len(rem)
        for i in range(m):
            i_prev = rem[(i - 1) % m]
            i_curr = rem[i]
            i_next = rem[(i + 1) % m]
            a, b, c = pts2d[i_prev], pts2d[i_curr], pts2d[i_next]
            if area2(a, b, c) <= 1e-10:
                continue
            blocked = False
            for j in range(m):
                idx = rem[j]
                if idx in (i_prev, i_curr, i_next):
                    continue
                if in_tri(pts2d[idx], a, b, c):
                    blocked = True
                    break
            if not blocked:
                pa, pb, pc = verts[i_prev], verts[i_curr], verts[i_next]
                if _dot(_cross(_sub(pb, pa), _sub(pc, pa)), normal) < 0:
                    tris.append((normal, pa, pc, pb))
                else:
                    tris.append((normal, pa, pb, pc))
                del rem[i]
                ear_found = True
                break
        if not ear_found:
            break

    if len(rem) > 3:
        # Relaxed ear/fan recovery so complex degenerate touching boundaries never drop faces into holes
        p0 = verts[rem[0]]
        for k in range(1, len(rem) - 1):
            pb, pc = verts[rem[k]], verts[rem[k + 1]]
            cp = _cross(_sub(pb, p0), _sub(pc, p0))
            if _dot(cp, cp) > 1e-16:
                tris.append((normal, p0, pc, pb) if _dot(cp, normal) < 0 else (normal, p0, pb, pc))
    elif len(rem) == 3:
        pa, pb, pc = verts[rem[0]], verts[rem[1]], verts[rem[2]]
        cp = _cross(_sub(pb, pa), _sub(pc, pa))
        if _dot(cp, cp) > 1e-16:
            tris.append((normal, pa, pc, pb) if _dot(cp, normal) < 0 else (normal, pa, pb, pc))
    return tris


@dataclass
class SolidBody:
    """Closed manifold B-Rep solid body in inches."""

    member_id: str
    group: str
    profile_key: str
    description: str
    is_panel: bool
    color_rgb: tuple[int, int, int]
    vertices: list[Vec3]
    faces: list[list[int]]
    normals: list[Vec3]

    def triangles(self) -> list[tuple[Vec3, Vec3, Vec3, Vec3]]:
        out: list[tuple[Vec3, Vec3, Vec3, Vec3]] = []
        for loop, nrm in zip(self.faces, self.normals):
            out.extend(_ear_clip_face(self.vertices, loop, nrm))
        return out

    def bbox(self) -> tuple[Vec3, Vec3]:
        xs = [v[0] for v in self.vertices]
        ys = [v[1] for v in self.vertices]
        zs = [v[2] for v in self.vertices]
        return ((min(xs), min(ys), min(zs)), (max(xs), max(ys), max(zs)))

    def signed_volume(self) -> float:
        vol6 = 0.0
        for _, a, b, c in self.triangles():
            vol6 += _dot(a, _cross(b, c))
        return abs(vol6) / 6.0

    def to_viewer_dict(self) -> dict:
        bmin, bmax = self.bbox()
        center = (
            round((bmin[0] + bmax[0]) / 2.0, 4),
            round((bmin[1] + bmax[1]) / 2.0, 4),
            round((bmin[2] + bmax[2]) / 2.0, 4),
        )
        return {
            "id": self.member_id,
            "group": self.group,
            "profile": self.profile_key,
            "desc": self.description,
            "is_panel": self.is_panel,
            "color": list(self.color_rgb),
            "vertices": [[round(x, 4), round(y, 4), round(z, 4)] for x, y, z in self.vertices],
            "faces": self.faces,
            "center": list(center),
        }


def _box_body(row: PlacementRow, sw_y_up: bool) -> SolidBody | None:
    frame = placement_row_frame(row, sw_y_up=sw_y_up)
    if frame is None:
        return None
    o, e1, e2, e3, sz = frame
    su, sv, sw = sz
    # 8 corners: 0..3 at u=0, 4..7 at u=su
    corners: list[Vec3] = []
    for u in (0.0, su):
        for v in (0.0, sv):
            for w in (0.0, sw):
                corners.append((
                    o[0] + u * e1[0] + v * e2[0] + w * e3[0],
                    o[1] + u * e1[1] + v * e2[1] + w * e3[1],
                    o[2] + u * e1[2] + v * e2[2] + w * e3[2],
                ))
    # Corner index table for (u_bit*4 + v_bit*2 + w_bit):
    # u=0: 0(0,0,0), 1(0,0,1), 2(0,1,0), 3(0,1,1)
    # u=1: 4(1,0,0), 5(1,0,1), 6(1,1,0), 7(1,1,1)
    raw_faces = [
        [0, 1, 3, 2],  # -e1
        [4, 6, 7, 5],  # +e1
        [0, 4, 5, 1],  # -e2
        [2, 3, 7, 6],  # +e2
        [0, 2, 6, 4],  # -e3
        [1, 5, 7, 3],  # +e3
    ]
    faces, normals = _ensure_outward_faces(corners, raw_faces)
    return SolidBody(
        member_id=row.member_id,
        group=row.group,
        profile_key=row.profile_key,
        description=row.description,
        is_panel=row.group.strip().lower().startswith("panel"),
        color_rgb=parse_rgb(row.color, row.group),
        vertices=corners,
        faces=faces,
        normals=normals,
    )


def _notched_skid_body(
    row: PlacementRow, notches: list[PlacementRow], sw_y_up: bool
) -> SolidBody | None:
    """Build exact notched prism B-rep for a skid targeted by 4-way fork notches."""
    # Skids run along Y with thickness along Z and width (face_in) along X
    if abs(row.x2 - row.x1) > 0.01 or abs(row.z2 - row.z1) > 0.01:
        return None
    y_start = min(row.y1, row.y2)
    y_end = max(row.y1, row.y2)
    if y_end - y_start <= 0.01 or row.face_in <= 0 or row.thick_in <= 0:
        return None

    x_lo = row.x1 - row.face_in / 2.0
    x_hi = row.x1 + row.face_in / 2.0
    z_bot = row.z1 - row.thick_in / 2.0
    z_top = row.z1 + row.thick_in / 2.0

    # Collect non-overlapping notch spans strictly inside (y_start, y_end)
    spans: list[tuple[float, float, float]] = []
    for nt in notches:
        ny_lo = max(y_start + 1e-3, min(nt.y1, nt.y2))
        ny_hi = min(y_end - 1e-3, max(nt.y1, nt.y2))
        nd = min(row.thick_in - 1e-3, max(0.0, nt.thick_in))
        if ny_hi - ny_lo > 1e-3 and nd > 1e-3:
            spans.append((ny_lo, ny_hi, nd))
    spans.sort(key=lambda s: s[0])

    # Merge any touching/overlapping spans just in case
    merged: list[tuple[float, float, float]] = []
    for lo, hi, nd in spans:
        if merged and lo <= merged[-1][1] + 1e-4:
            p_lo, p_hi, p_nd = merged[-1]
            merged[-1] = (p_lo, max(p_hi, hi), max(p_nd, nd))
        else:
            merged.append((lo, hi, nd))

    if not merged:
        return None

    # Build 2D (y, z) perimeter in CCW order viewed from +X
    profile_yz: list[tuple[float, float]] = [(y_start, z_bot)]
    for lo, hi, nd in merged:
        z_n = z_bot + nd
        profile_yz.append((lo, z_bot))
        profile_yz.append((lo, z_n))
        profile_yz.append((hi, z_n))
        profile_yz.append((hi, z_bot))
    profile_yz.append((y_end, z_bot))
    profile_yz.append((y_end, z_top))
    profile_yz.append((y_start, z_top))

    m = len(profile_yz)
    raw_verts: list[Vec3] = []
    for yv, zv in profile_yz:
        raw_verts.append((x_lo, yv, zv))
    for yv, zv in profile_yz:
        raw_verts.append((x_hi, yv, zv))

    verts = [csv_to_sw(v) for v in raw_verts] if sw_y_up else raw_verts

    raw_faces: list[list[int]] = [
        list(reversed(range(m))),           # -X cap
        list(range(m, 2 * m)),              # +X cap
    ]
    for i in range(m):
        j = (i + 1) % m
        raw_faces.append([i, j, m + j, m + i])

    faces, normals = _ensure_outward_faces(verts, raw_faces)
    return SolidBody(
        member_id=row.member_id,
        group=row.group,
        profile_key=row.profile_key,
        description=row.description,
        is_panel=False,
        color_rgb=parse_rgb(row.color, row.group),
        vertices=verts,
        faces=faces,
        normals=normals,
    )


def _clip_poly_halfplane(
    poly: list[tuple[float, float]],
    inside_fn,
    intersect_fn,
) -> list[tuple[float, float]]:
    if not poly:
        return []
    out: list[tuple[float, float]] = []
    prev = poly[-1]
    prev_in = inside_fn(prev)
    for cur in poly:
        cur_in = inside_fn(cur)
        if cur_in:
            if not prev_in:
                out.append(intersect_fn(prev, cur))
            out.append(cur)
        elif prev_in:
            out.append(intersect_fn(prev, cur))
        prev, prev_in = cur, cur_in
    return out


def _clip_rect_bounds(
    poly: list[tuple[float, float]], u_lo: float, u_hi: float, v_lo: float, v_hi: float
) -> list[tuple[float, float]]:
    def lerp_u(a: tuple[float, float], b: tuple[float, float], u: float) -> tuple[float, float]:
        t = (u - a[0]) / (b[0] - a[0]) if abs(b[0] - a[0]) > 1e-12 else 0.0
        return (u, a[1] + t * (b[1] - a[1]))

    def lerp_v(a: tuple[float, float], b: tuple[float, float], v: float) -> tuple[float, float]:
        t = (v - a[1]) / (b[1] - a[1]) if abs(b[1] - a[1]) > 1e-12 else 0.0
        return (a[0] + t * (b[0] - a[0]), v)

    poly = _clip_poly_halfplane(poly, lambda p: p[0] >= u_lo - 1e-9, lambda a, b: lerp_u(a, b, u_lo))
    poly = _clip_poly_halfplane(poly, lambda p: p[0] <= u_hi + 1e-9, lambda a, b: lerp_u(a, b, u_hi))
    poly = _clip_poly_halfplane(poly, lambda p: p[1] >= v_lo - 1e-9, lambda a, b: lerp_v(a, b, v_lo))
    poly = _clip_poly_halfplane(poly, lambda p: p[1] <= v_hi + 1e-9, lambda a, b: lerp_v(a, b, v_hi))

    cleaned: list[tuple[float, float]] = []
    for pt in poly:
        if not cleaned or math.hypot(pt[0] - cleaned[-1][0], pt[1] - cleaned[-1][1]) > 1e-5:
            cleaned.append(pt)
    if len(cleaned) > 1 and math.hypot(cleaned[0][0] - cleaned[-1][0], cleaned[0][1] - cleaned[-1][1]) <= 1e-5:
        cleaned.pop()
    return cleaned


def mitered_diag_polygon(row: PlacementRow) -> tuple[str, float, list[tuple[float, float]]] | None:
    """Return (thick_axis, thick_center_in, clipped_uv_polygon_in) for a bay-mitered diagonal brace."""
    ax = (row.thick_axis or "").strip().upper()[:1]
    if ax not in ("X", "Y") or row.face_in <= 0 or row.thick_in <= 0:
        return None
    if ax == "Y":
        if abs(row.y2 - row.y1) > 0.01:
            return None
        u1, v1, u2, v2 = row.x1, row.z1, row.x2, row.z2
        t_c = row.y1
    else:
        if abs(row.x2 - row.x1) > 0.01:
            return None
        u1, v1, u2, v2 = row.y1, row.z1, row.y2, row.z2
        t_c = row.x1

    du, dv = u2 - u1, v2 - v1
    span = math.hypot(du, dv)
    if span < 1e-4:
        return None
    ux, uy = du / span, dv / span
    nx, ny = -uy, ux
    hw = row.face_in / 2.0
    ext = row.face_in
    p1x, p1y = u1 - ux * ext, v1 - uy * ext
    p2x, p2y = u2 + ux * ext, v2 + uy * ext
    strip = [
        (p1x - nx * hw, p1y - ny * hw),
        (p2x - nx * hw, p2y - ny * hw),
        (p2x + nx * hw, p2y + ny * hw),
        (p1x + nx * hw, p1y + ny * hw),
    ]
    clipped = _clip_rect_bounds(strip, min(u1, u2), max(u1, u2), min(v1, v2), max(v1, v2))
    if len(clipped) < 3:
        return None
    return ax, t_c, clipped


def _mitered_diag_body(row: PlacementRow, sw_y_up: bool) -> SolidBody | None:
    """Clip a diagonal wall brace flush with its framing bay so corners do not clash."""
    poly = mitered_diag_polygon(row)
    if poly is None:
        return None
    ax, t_c, clipped = poly

    t_lo = t_c - row.thick_in / 2.0
    t_hi = t_c + row.thick_in / 2.0
    raw_verts: list[Vec3] = []
    for tv in (t_lo, t_hi):
        for uu, vv in clipped:
            raw_verts.append((uu, tv, vv) if ax == "Y" else (tv, uu, vv))

    verts = [csv_to_sw(v) for v in raw_verts] if sw_y_up else raw_verts
    m = len(clipped)
    raw_faces: list[list[int]] = [
        list(reversed(range(m))),
        list(range(m, 2 * m)),
    ]
    for i in range(m):
        j = (i + 1) % m
        raw_faces.append([i, j, m + j, m + i])

    faces, normals = _ensure_outward_faces(verts, raw_faces)
    return SolidBody(
        member_id=row.member_id,
        group=row.group,
        profile_key=row.profile_key,
        description=row.description,
        is_panel=False,
        color_rgb=parse_rgb(row.color, row.group),
        vertices=verts,
        faces=faces,
        normals=normals,
    )


def build_solid_primitives(
    design_or_rows: CrateDesign | Iterable[PlacementRow],
    sw_y_up: bool = True,
) -> list[SolidBody]:
    """Build closed manifold B-Rep SolidBodies for every physical body in a CrateDesign."""
    rows = list(
        design_or_rows.placement_rows
        if isinstance(design_or_rows, CrateDesign)
        else design_or_rows
    )
    notches_by_target: dict[str, list[PlacementRow]] = {}
    for r in rows:
        if r.group.strip().lower() == "notch" and r.splice_id.strip():
            notches_by_target.setdefault(r.splice_id.strip(), []).append(r)

    bodies: list[SolidBody] = []
    for r in rows:
        grp = r.group.strip().lower()
        if grp == "notch":
            continue
        target_notches = notches_by_target.get(r.member_id)
        if target_notches:
            body = _notched_skid_body(r, target_notches, sw_y_up=sw_y_up)
            if body is not None:
                bodies.append(body)
                continue
        if grp == "diag":
            body = _mitered_diag_body(r, sw_y_up=sw_y_up)
            if body is not None:
                bodies.append(body)
                continue
        body = _box_body(r, sw_y_up=sw_y_up)
        if body is not None:
            bodies.append(body)
    return bodies
