"""Placement CSV export and Jobs/*.json (v4) serialization ported from SWExport.bas & JobTools.bas."""
from __future__ import annotations

import csv
import json
import math
from datetime import datetime
from pathlib import Path
from typing import Any

from .catalog import canonical_sheet, norm_key, num_txt, skid_from_build, sw_color_for
from .models import (
    CrateDesign,
    LumberBomLine,
    Member,
    Notch,
    Panel,
    PanelBomLine,
    PlacementRow,
    ShopConfig,
    JobSpec,
)

PLACEMENT_HEADERS = [
    "MemberID",
    "Group",
    "ProfileKey",
    "QtyInstance",
    "X1",
    "Y1",
    "Z1",
    "X2",
    "Y2",
    "Z2",
    "Length",
    "Description",
    "FaceIn",
    "ThickIn",
    "ThickAxis",
    "SpliceID",
    "Color",
]


def build_placement_rows(
    members: list[Member],
    panels: list[Panel],
    notches: list[Notch],
    splice_joints: dict[str, tuple[float, str]],
    config: ShopConfig,
) -> list[PlacementRow]:
    rows: list[PlacementRow] = []
    seq = 0
    cnt: dict[str, int] = {}

    def add_row(
        group: str,
        prof: str,
        x1: float,
        y1: float,
        z1: float,
        x2: float,
        y2: float,
        z2: float,
        desc: str,
        face: float,
        thick: float,
        axis: str,
        splice_id: str = "",
        color: str = "",
    ) -> None:
        nonlocal seq
        seq += 1
        length = math.sqrt((x2 - x1) ** 2 + (y2 - y1) ** 2 + (z2 - z1) ** 2)
        rows.append(
            PlacementRow(
                member_id=f"{group[:3].upper()}-{seq:03d}",
                group=group,
                profile_key=norm_key(prof),
                qty_instance=1,
                x1=round(x1, 6),
                y1=round(y1, 6),
                z1=round(z1, 6),
                x2=round(x2, 6),
                y2=round(y2, 6),
                z2=round(z2, 6),
                length=round(length, 6),
                description=desc,
                face_in=round(face, 6),
                thick_in=round(thick, 6),
                thick_axis=axis,
                splice_id=splice_id,
                color=color,
            )
        )

    for m in members:
        k = m.line_key
        cnt[k] = cnt.get(k, 0) + 1
        idx = cnt[k]
        colr = sw_color_for(m.group, k, config.sw_colors)
        desc = f"{m.desc} {m.profile}"
        jt = splice_joints.get(f"{k}#{idx}")
        if jt is not None:
            u, sid = jt
            L = math.sqrt((m.x2 - m.x1) ** 2 + (m.y2 - m.y1) ** 2 + (m.z2 - m.z1) ** 2)
            if L > 0 and 0 < u < L:
                t = u / L
                xm = m.x1 + (m.x2 - m.x1) * t
                ym = m.y1 + (m.y2 - m.y1) * t
                zm = m.z1 + (m.z2 - m.z1) * t
                add_row(m.group, m.profile, m.x1, m.y1, m.z1, xm, ym, zm, f"{desc} pc 1/2", m.face_in, m.thick_in, m.thick_axis, sid, colr)
                add_row(m.group, m.profile, xm, ym, zm, m.x2, m.y2, m.z2, f"{desc} pc 2/2", m.face_in, m.thick_in, m.thick_axis, sid, colr)
                continue
        add_row(m.group, m.profile, m.x1, m.y1, m.z1, m.x2, m.y2, m.z2, desc, m.face_in, m.thick_in, m.thick_axis, "", colr)

    for p in panels:
        face = min(p.w_in, p.h_in)
        colr = sw_color_for(p.group, "", config.sw_colors)
        add_row(
            p.group, p.material, p.x1, p.y1, p.z1, p.x2, p.y2, p.z2,
            f"{p.desc} {p.material}", face, p.thick_in, p.thick_axis, "", colr,
        )

    for nt in notches:
        prof_k = norm_key(nt.profile)
        matched = False
        for r in list(rows):
            if abs(r.x1 - nt.x) < 0.001 and r.group.lower() == "skid" and r.profile_key == prof_k:
                y_lo, y_hi = sorted((r.y1, r.y2))
                y_s = max(nt.y1, y_lo)
                y_e = min(nt.y2, y_hi)
                if y_e - y_s > 0.001:
                    desc = f"4-way notch {num_txt(y_e - y_s)} x {num_txt(nt.thick_in)} in {r.member_id}"
                    add_row("Notch", nt.profile, nt.x, y_s, nt.z, nt.x, y_e, nt.z, desc, nt.face_in, nt.thick_in, "Z", r.member_id, "")
                    matched = True
        if not matched:
            desc = f"4-way notch {num_txt(nt.y2 - nt.y1)} x {num_txt(nt.thick_in)} in"
            add_row("Notch", nt.profile, nt.x, nt.y1, nt.z, nt.x, nt.y2, nt.z, desc, nt.face_in, nt.thick_in, "Z", "", "")

    return rows


def _base_matches(bom_base: str, member_desc: str) -> bool:
    if bom_base == member_desc:
        return True
    target = member_desc.strip().lower()
    if not target or " + " not in bom_base:
        return False
    return any(part.strip().lower() == target for part in bom_base.split(" + "))


def _splice_piece_count(bom_desc: str) -> int | None:
    if "(splice:" not in bom_desc:
        return None
    tail = bom_desc.rsplit("(splice:", 1)[1].strip()
    head = tail.split(" ", 1)[0]
    try:
        n = int(head)
        return n if n >= 2 else None
    except ValueError:
        return None


def link_bom_to_placements(
    members: list[Member],
    panels: list[Panel],
    splice_joints: dict[str, tuple[float, str]],
    placement_rows: list[PlacementRow],
    lumber_bom: list[LumberBomLine],
    panel_bom: list[PanelBomLine],
) -> None:
    """Populate exact 3D placement MemberIDs on each BOM line (leaves scabs/gussets empty and excludes notches)."""
    for ln in lumber_bom:
        ln.member_ids = []
    for pn in panel_bom:
        pn.member_ids = []

    cnt: dict[str, int] = {}
    pos = 0
    for m in members:
        k = m.line_key
        cnt[k] = cnt.get(k, 0) + 1
        idx = cnt[k]
        jt = splice_joints.get(f"{k}#{idx}")
        if jt is not None:
            u, sid = jt
            L = math.sqrt((m.x2 - m.x1) ** 2 + (m.y2 - m.y1) ** 2 + (m.z2 - m.z1) ** 2)
            if L > 0 and 0 < u < L and pos + 1 < len(placement_rows):
                r1 = placement_rows[pos]
                r2 = placement_rows[pos + 1]
                pos += 2
                for row_p, tag, target_len in ((r1, "pc 1/2", u), (r2, "pc 2/2", m.cut_in - u)):
                    matched_ln: LumberBomLine | None = None
                    # First match by explicit SP# splice token in note (SCAB / OVER splices).
                    for ln in lumber_bom:
                        if tag in ln.desc and ln.note:
                            toks = ln.note.split(" ", 1)[0].split(",")
                            if sid in toks:
                                matched_ln = ln
                                break
                    # Fallback for multi-ply staggered joints (PLY notes do not include SP# tokens).
                    if matched_ln is None:
                        cands = [
                            ln for ln in lumber_bom
                            if ln.base == m.desc
                            and ln.profile == m.profile
                            and tag in ln.desc
                            and abs(ln.cut_in - target_len) < 0.005
                        ]
                        if cands:
                            matched_ln = next((ln for ln in cands if len(ln.member_ids) < ln.qty), cands[0])
                    if matched_ln is not None:
                        matched_ln.member_ids.append(row_p.member_id)
                continue

        if pos >= len(placement_rows):
            break
        row_u = placement_rows[pos]
        pos += 1

        # Match unspliced placement row back to its LumberBomLine (including diagonals via m.cut_in,
        # merged plain lines, [needs longer stock], and undesigned splices).
        matched_u: LumberBomLine | None = None
        for ln in lumber_bom:
            if ln.base == "Splice scab" or ln.note == "splice not designed":
                continue
            if "pc 1/2" in ln.desc or "pc 2/2" in ln.desc:
                continue
            if ln.profile == m.profile and abs(ln.cut_in - m.cut_in) < 0.0005 and _base_matches(ln.base, m.desc):
                matched_u = ln
                break
        if matched_u is None:
            for ln in lumber_bom:
                if ln.note != "splice not designed" or ln.profile != m.profile or ln.base != m.desc:
                    continue
                n_pcs = _splice_piece_count(ln.desc)
                if n_pcs is not None and abs(ln.cut_in - round(m.cut_in / n_pcs, 4)) < 0.001:
                    matched_u = ln
                    break
        if matched_u is not None:
            matched_u.member_ids.append(row_u.member_id)

    for p in panels:
        if pos >= len(placement_rows):
            break
        row_pan = placement_rows[pos]
        pos += 1
        p_mat = canonical_sheet(p.material)
        for pn in panel_bom:
            if (
                pn.desc == p.desc
                and pn.material == p_mat
                and abs(pn.w_in - p.w_in) < 0.0005
                and abs(pn.h_in - p.h_in) < 0.0005
                and pn.note == p.note
            ):
                pn.member_ids.append(row_pan.member_id)
                break


def write_placement_csv(rows: list[PlacementRow], path: str | Path) -> Path:
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(PLACEMENT_HEADERS)
        for r in rows:
            writer.writerow(
                [
                    r.member_id,
                    r.group,
                    r.profile_key,
                    r.qty_instance,
                    r.x1,
                    r.y1,
                    r.z1,
                    r.x2,
                    r.y2,
                    r.z2,
                    r.length,
                    r.description,
                    r.face_in,
                    r.thick_in,
                    r.thick_axis,
                    r.splice_id,
                    r.color,
                ]
            )
    return out


# --- Jobs/*.json v4 compatibility ---

def job_to_dict(design_or_job: CrateDesign | JobSpec) -> dict[str, Any]:
    if isinstance(design_or_job, CrateDesign):
        job = design_or_job.job
        cfg = design_or_job.config
        lumber_bom = design_or_job.lumber_bom
        panel_bom = design_or_job.panel_bom
    else:
        job = design_or_job
        cfg = ShopConfig.rev_af_defaults()
        lumber_bom = []
        panel_bom = []

    fields: dict[str, Any] = {
        "job_no": job.job_no or None,
        "customer": job.customer or None,
        "product": job.product or None,
        "date": job.date or None,
        "designed_by": job.designed_by or None,
        "product_weight_lb": job.product_weight_lb if (job.product_weight_lb not in ("", None)) else None,
        "product_length_in": job.product_length_in,
        "product_width_in": job.product_width_in,
        "product_height_in": job.product_height_in,
        "air_gap_in": job.air_gap_in,
        "wall_material": job.wall_material or None,
        "lid_material": job.lid_material or None,
        "kerf_in": job.kerf_in,
        "import_units": job.import_units or "in",
        "allow_lay_down": "Yes" if job.allow_lay_down else "No",
        "top_gap_in": job.top_gap_in,
        "bottom_cushion_gap_in": job.bottom_cushion_gap_in,
        "skid_build": job.skid_build_legacy or None,
        "diagonal_bracing": job.diagonal_bracing or None,
        "stackable_lid": job.stackable_lid or None,
        "opt_skid": job.opt_skid or None,
        "opt_str_prof": job.opt_str_prof or None,
        "opt_str_orient": job.opt_str_orient or None,
        "opt_deck": job.opt_deck or None,
        "opt_wall_frame": job.opt_wall_frame or None,
        "opt_lid_cleat": job.opt_lid_cleat or None,
        "opt_fork_entry": job.opt_fork_entry or None,
        "opt_runners": job.opt_runners or None,
    }

    bom: dict[str, Any] = {"bom_source": "generated" if (lumber_bom or panel_bom) else "unknown"}
    for idx, ln in enumerate(lumber_bom, start=13):
        bom[f"L{idx}_desc"] = ln.desc
        bom[f"L{idx}_profile"] = ln.profile
        bom[f"L{idx}_cut_in"] = round(ln.cut_in, 4)
        bom[f"L{idx}_qty"] = ln.qty
        bom[f"L{idx}_notes"] = ln.note or None
    for idx, pn in enumerate(panel_bom, start=13):
        bom[f"P{idx}_desc"] = pn.desc
        bom[f"P{idx}_material"] = pn.material
        bom[f"P{idx}_w_in"] = round(pn.w_in, 4)
        bom[f"P{idx}_h_in"] = round(pn.h_in, 4)
        bom[f"P{idx}_qty"] = pn.qty
        bom[f"P{idx}_notes"] = pn.note or None

    shop = {
        "shop_ScabLenFactor": cfg.scab_len_factor,
        "shop_GussetThick": cfg.gusset_thick,
        "shop_SpliceFastPerSide": cfg.splice_fast_per_side,
        "shop_SpliceFastType": cfg.splice_fast_type or None,
        "shop_SpliceKeepOut": cfg.splice_keep_out,
        "shop_SpliceStagger": cfg.splice_stagger,
        "shop_LiftPoints": cfg.lift_points,
        "shop_PanelSpanMax": cfg.panel_span_max,
        "shop_ForkTineW": cfg.fork_tine_w,
        "shop_ForkTineClear": cfg.fork_tine_clear,
        "shop_ForkSpreadMax": cfg.fork_spread_max,
        "shop_FourWayOver": cfg.four_way_over,
        "shop_TipRatioMax": cfg.tip_ratio_max,
        "shop_LidFb": cfg.lid_fb,
        "shop_LumberPcf": cfg.lumber_pcf,
        "shop_SheathPsf": cfg.sheath_psf,
        "shop_DoNotStack": job.do_not_stack or cfg.do_not_stack or None,
    }
    return {
        "format": "crate-designer-job",
        "version": 4,
        "saved": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "fields": fields,
        "bom": bom,
        "shop_standards_at_save": shop,
    }


def save_job_json(design_or_job: CrateDesign | JobSpec, path: str | Path) -> Path:
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(job_to_dict(design_or_job), indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return out


def load_job_json(path: str | Path) -> tuple[JobSpec, dict[str, Any]]:
    raw = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    if not isinstance(raw, dict) or raw.get("format") != "crate-designer-job":
        raise ValueError(f"{path} is not a crate designer job file")
    f = raw.get("fields")
    if not isinstance(f, dict):
        f = raw
    shop = raw.get("shop_standards_at_save")
    if not isinstance(shop, dict):
        shop = raw

    opt_skid = str(f.get("opt_skid") or "")
    legacy_skid = str(f.get("skid_build") or "")
    if not opt_skid and legacy_skid:
        mapped = skid_from_build(legacy_skid)
        if mapped:
            opt_skid = mapped

    lay_raw = str(f.get("allow_lay_down") or "").strip().upper()
    job = JobSpec(
        job_no=str(f.get("job_no") or ""),
        customer=str(f.get("customer") or ""),
        product=str(f.get("product") or ""),
        date=str(f.get("date") or ""),
        designed_by=str(f.get("designed_by") or ""),
        product_weight_lb=f.get("product_weight_lb"),
        product_length_in=float(f.get("product_length_in") or 0.0),
        product_width_in=float(f.get("product_width_in") or 0.0),
        product_height_in=float(f.get("product_height_in") or 0.0),
        air_gap_in=float(f.get("air_gap_in") or 0.0),
        top_gap_in=float(f["top_gap_in"]) if f.get("top_gap_in") not in ("", None) else None,
        bottom_cushion_gap_in=float(f.get("bottom_cushion_gap_in") or 0.0),
        allow_lay_down=lay_raw in ("YES", "Y", "TRUE", "ON", "1"),
        wall_material=str(f.get("wall_material") or ""),
        lid_material=str(f.get("lid_material") or ""),
        kerf_in=float(f["kerf_in"]) if f.get("kerf_in") not in ("", None) else 0.125,
        import_units=str(f.get("import_units") or "in"),
        opt_skid=opt_skid,
        opt_str_prof=str(f.get("opt_str_prof") or ""),
        opt_str_orient=str(f.get("opt_str_orient") or ""),
        opt_deck=str(f.get("opt_deck") or ""),
        opt_wall_frame=str(f.get("opt_wall_frame") or ""),
        opt_lid_cleat=str(f.get("opt_lid_cleat") or ""),
        opt_fork_entry=str(f.get("opt_fork_entry") or ""),
        opt_runners=str(f.get("opt_runners") or ""),
        diagonal_bracing=str(f.get("diagonal_bracing") or ""),
        stackable_lid=str(f.get("stackable_lid") or ""),
        skid_build_legacy=legacy_skid,
        do_not_stack=str(shop.get("shop_DoNotStack") or ""),
    )
    return job, raw
