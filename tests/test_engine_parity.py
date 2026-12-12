"""Parity and unit tests for the pure-Python crate_engine against Rev AF & cases.csv."""
from __future__ import annotations

import csv
import math
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tests"))

import crate_checks  # noqa: E402
import pack5_checks  # noqa: E402
import sw_macro_port  # noqa: E402
from crate_engine import (  # noqa: E402
    JobSpec,
    ShopConfig,
    StockCatalog,
    apply_test_overrides,
    design_crate,
    load_job_json,
    save_job_json,
    write_placement_csv,
)
from crate_engine.catalog import num_txt  # noqa: E402
from crate_engine.stock_nest import board_used, nest_best  # noqa: E402


class _CheckCollector:
    def __init__(self) -> None:
        self.failures: list[str] = []

    def check(self, label: str, ok: bool, detail: str = "") -> None:
        if not ok:
            self.failures.append(f"{label}: {detail}")


def _parse_kv(spec: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for part in (spec or "").split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            out[k.strip()] = v.strip()
    return out


def _load_cases() -> list[dict[str, str]]:
    cases: list[dict[str, str]] = []
    with (ROOT / "tests" / "cases.csv").open(newline="", encoding="utf-8-sig") as fh:
        for row in csv.DictReader(fh):
            name = (row.get("case") or "").strip()
            if not name or name.startswith("#"):
                continue
            revs = (row.get("revs") or "").strip()
            # Keep universal rows and >=AC rows; skip <AC and T-only legacy rows
            if revs in ("<AC", "T"):
                continue
            cases.append(row)
    return cases


def _job_from_row(row: dict[str, str]) -> JobSpec:
    def f(col: str, default: float = 0.0) -> float:
        s = (row.get(col) or "").strip()
        return float(s) if s else default

    top_raw = (row.get("K11") or "").strip()
    lay_raw = (row.get("M10") or "").strip().upper()
    return JobSpec(
        product_length_in=f("K2"),
        product_width_in=f("M2"),
        product_height_in=f("K3"),
        air_gap_in=f("M3"),
        wall_material=(row.get("N4") or "").strip(),
        lid_material=(row.get("N5") or "").strip(),
        kerf_in=f("D3", 0.125),
        allow_lay_down=lay_raw in ("YES", "Y", "TRUE", "1"),
        top_gap_in=float(top_raw) if top_raw else None,
        bottom_cushion_gap_in=f("M11"),
    )


def _format_boards(d) -> str:
    parts = []
    for prof in sorted(d.lumber_nest):
        counts = Counter(b.stock_len_in for b in d.lumber_nest[prof].boards)
        for ln, n in sorted(counts.items()):
            parts.append(f"{prof} {n}@{ln:g}")
    return ", ".join(parts)


CASES = _load_cases()


@pytest.mark.parametrize("row", CASES, ids=[r["case"] for r in CASES])
def test_cases_csv_parity(row: dict[str, str], tmp_path: Path) -> None:
    job = _job_from_row(row)
    cfg = ShopConfig.house_style_baseline()
    cat = StockCatalog.house_style_baseline()

    ov: dict[str, str] = {}
    ov.update(_parse_kv(row.get("overrides", "")))
    ov.update(_parse_kv(row.get("cells", "")))
    job, cfg = apply_test_overrides(job, cfg, ov)

    design = design_crate(job, cfg, cat, compute_efficiency=False)
    expect = (row.get("expect") or "").strip()

    if expect == "input_error":
        assert design.failed and design.input_errors
        return

    if expect == "design_fail":
        assert design.failed
        for tok in (row.get("exp_t10") or "").split("~"):
            tok = tok.strip()
            if tok and not tok.startswith("!"):
                assert tok in design.t10_message
        return

    assert not design.failed, f"unexpected failure: {design.t10_message}"
    g = design.geom

    # Outside dimensions
    exp_out = (row.get("exp_outside") or "").strip()
    if exp_out:
        wl, ww, wh = (float(x) for x in exp_out.split("x"))
        assert (round(g.od_l, 4), round(g.od_w, 4), round(g.od_h, 4)) == (wl, ww, wh)

    # Export placement CSV & inspect via pack5_checks
    csv_path = write_placement_csv(design.placement_rows, tmp_path / "sw_placement.csv")
    rows = crate_checks.read_placement(csv_path)
    body_rows = [r for r in rows if r["group"] != "notch"]
    notch_rows = [r for r in rows if r["group"] == "notch"]

    exp_pieces = (row.get("exp_pieces") or "").strip()
    if exp_pieces:
        assert len(body_rows) == int(exp_pieces)

    exp_notches = (row.get("exp_notches") or "").strip()
    if exp_notches:
        assert len(notch_rows) == int(exp_notches)

    # Cut list aggregation (exp_cuts)
    exp_cuts = (row.get("exp_cuts") or "").strip()
    if exp_cuts:
        want_cuts: Counter[tuple[str, float]] = Counter()
        for part in exp_cuts.split(";"):
            part = part.strip()
            if not part:
                continue
            prof, rest = part.split(" ", 1)
            cut_s, qty_s = rest.rsplit("x", 1)
            want_cuts[(prof.lower(), round(float(cut_s), 3))] += int(float(qty_s))
        got_cuts: Counter[tuple[str, float]] = Counter()
        for ln in design.lumber_bom:
            got_cuts[(ln.profile.lower(), round(ln.cut_in, 3))] += ln.qty
        assert got_cuts == want_cuts

    # Panel BOM (exp_panels)
    exp_panels = (row.get("exp_panels") or "").strip()
    if exp_panels == "-":
        assert len(design.panel_bom) == 0
    elif exp_panels:
        want_p: Counter[tuple[float, float]] = Counter()
        for part in exp_panels.split(";"):
            part = part.strip()
            if not part:
                continue
            a, b, q = (float(x) for x in part.split("x"))
            want_p[tuple(sorted((round(a, 3), round(b, 3))))] += int(q)
        got_p: Counter[tuple[float, float]] = Counter()
        for pn in design.panel_bom:
            got_p[tuple(sorted((round(pn.w_in, 3), round(pn.h_in, 3))))] += pn.qty
        assert got_p == want_p

    # Designer counts (exp_counts)
    exp_counts = (row.get("exp_counts") or "").strip()
    if exp_counts:
        cell_vals = {
            "K4": g.n_skid,
            "M4": round(g.fork_gap, 4),
            "K5": g.n_str,
            "M5": g.deck_pieces if g.deck_ply else g.n_deck,
            "K6": "solid" if g.deck_ply else round(g.deck_gap, 4),
            "M6": round(g.h_skid, 4),
            "K7": g.tier,
        }
        for part in exp_counts.split(";"):
            if "=" not in part:
                continue
            cell, want_s = (x.strip() for x in part.split("=", 1))
            got_v = cell_vals[cell]
            if cell == "K7" and want_s == "A (not checked)" and str(got_v) in ("A", "\u2013", "-"):
                continue
            try:
                assert abs(float(got_v) - float(want_s)) < 1e-4
            except ValueError:
                assert str(got_v) == want_s

    # Group counts (exp_groups)
    exp_groups = (row.get("exp_groups") or "").strip()
    if exp_groups:
        grp_cnt = Counter(r["group"] for r in rows)
        for part in exp_groups.split(";"):
            if "=" in part:
                gk, gn = (x.strip() for x in part.split("=", 1))
                assert grp_cnt.get(gk.lower(), 0) == int(gn)

    # T10 warnings / notes (exp_t10)
    exp_t10 = (row.get("exp_t10") or "").strip()
    if exp_t10:
        bom_descs = [ln.desc for ln in design.lumber_bom]
        for tok in exp_t10.split("~"):
            tok = tok.strip()
            if not tok:
                continue
            if tok.startswith("bom:"):
                assert any(tok[4:] in d for d in bom_descs), f"missing bom desc {tok[4:]!r} in {bom_descs}"
            elif tok.startswith("!"):
                assert tok[1:] not in design.t10_message
            else:
                assert tok in design.t10_message, f"missing {tok!r} in {design.t10_message!r}"

    # Hardware BOM (exp_hw)
    exp_hw = (row.get("exp_hw") or "").strip()
    if exp_hw:
        hw_map: dict[str, int | None] = {}
        for h in design.hardware_bom:
            if h.item.startswith("Fasteners: sheathing"):
                hw_map["fasteners"] = h.qty
            elif h.item.startswith("Splice fasteners"):
                hw_map["splice"] = h.qty
        for part in exp_hw.split(";"):
            part = part.strip()
            if not part:
                continue
            hk, hv = part.split()
            if hv == "-":
                assert hw_map.get(hk) is None
            else:
                assert hw_map.get(hk) == int(hv)

    # Splices & joints
    exp_splices = (row.get("exp_splices") or "").strip()
    if exp_splices:
        assert design.joint_total == int(exp_splices)

    exp_joints = (row.get("exp_joints") or "").strip()
    if exp_joints:
        by_grp: dict[str, set[float]] = defaultdict(set)
        sp_rows = defaultdict(list)
        for r in body_rows:
            sid = (r.get("SpliceID") or "").strip()
            if sid.startswith("SP"):
                sp_rows[sid].append(r)
        for sid, ms in sp_rows.items():
            assert len(ms) == 2
            p_j, fa, fb = pack5_checks._joint(ms[0], ms[1])
            d0 = pack5_checks._dir(ms[0])
            start = fa if sum(x * y for x, y in zip(fa, d0)) <= sum(x * y for x, y in zip(fb, d0)) else fb
            u = math.dist(start, p_j)
            by_grp[ms[0]["group"]].add(round(u, 3))
        for part in exp_joints.split(";"):
            part = part.strip()
            if not part:
                continue
            gk, vals = part.split()
            want_u = sorted(float(x) for x in vals.split("/"))
            assert sorted(by_grp[gk.lower()]) == want_u

    # Boards & K13 remnant ratio
    exp_boards = (row.get("exp_boards") or "").strip()
    if exp_boards:
        assert _format_boards(design) == exp_boards

    exp_k13 = (row.get("exp_k13") or "").strip()
    if exp_k13 and design.lumber_bom:
        first_prof = design.lumber_bom[0].profile
        nest = design.lumber_nest[first_prof]
        k13 = nest.remnant_in / nest.allocated_in
        assert abs(k13 - float(exp_k13)) < 1e-5

    exp_exceeds = (row.get("exp_exceeds") or "").strip()
    if exp_exceeds:
        total_exc = sum(len(r.exceeds_cuts) for r in design.lumber_nest.values())
        assert total_exc == int(exp_exceeds)

    # Structural & reference checks via pack5_checks
    cc = _CheckCollector()
    if "ref_positions" in expect:
        pack5_checks.reference_positions(cc, body_rows)
    if expect not in ("pallet",) and not g.pallet_only and g.has_walls:
        geo = pack5_checks.house_geometry(body_rows)
        pack5_checks.structure_checks(cc, body_rows, geo, g.has_walls, g.has_lid)
    assert not cc.failures, f"pack5_checks failed: {cc.failures}"


def test_rev_af_defaults_design_rules_and_runners(tmp_path: Path) -> None:
    # Rev AF defaults have PanelSpanMax=24, CutRound=0.25, LoadSizing=Yes
    job = JobSpec(
        product_length_in=66.0,
        product_width_in=51.0,
        product_height_in=28.0,
        air_gap_in=0.0,
        opt_runners="Yes",
        product_weight_lb=800.0,
    )
    design = design_crate(job, ShopConfig.rev_af_defaults(), StockCatalog.rev_af_defaults())
    assert not design.failed
    assert design.geom.runners is True
    assert len(design.geom.run_y) == 3  # ODW > 48 -> 3 runners
    assert design.rules.cleats_stat.startswith("OK")
    assert design.rules.cuts_stat in ("OK", "needs attention")
    assert design.efficiency is not None and design.efficiency.baseline_ok

    # Verify exported CSV passes sw_macro_port parsing
    csv_path = write_placement_csv(design.placement_rows, tmp_path / "sw_placement.csv")
    mems = sw_macro_port.load_members(csv_path)
    assert len(mems) == len(design.placement_rows)
    assert sw_macro_port.exp_groups(mems)


def test_rev_af_load_sizing_picks_lighter_and_warns_near_limit() -> None:
    job = JobSpec(
        product_length_in=48.0,
        product_width_in=40.0,
        product_height_in=30.0,
        product_weight_lb=600.0,
    )
    design = design_crate(job, ShopConfig.rev_af_defaults(), StockCatalog.rev_af_defaults())
    assert not design.failed
    assert design.geom.ls_on is True
    assert design.geom.str_prof == "2x4"
    assert design.strength_margin >= 1.0
    assert design.efficiency is not None and design.efficiency.baseline_ok
    assert design.efficiency.design_cost <= design.efficiency.base_cost


def test_stock_nest_remaining_upper_kerf_bound() -> None:
    # Regression test for the knapsack kerf upper-bound fix:
    # Cuts [60, 35.875] on 96 in with kerf=0.125 -> 60 + 0.125 + 35.875 = 96.0 (exact 1-board fit)
    cuts = [60.0, 35.875]
    plan = nest_best(cuts, [96.0, 144.0], [8.5, 12.9], kerf=0.125)
    assert len(plan) == 1
    assert plan[0][0] == 96.0
    assert board_used(plan[0][1], 0.125) <= 96.0 + 1e-6


def test_panel_maxrects_and_strong_axis_lock() -> None:
    job = JobSpec(product_length_in=96.0, product_width_in=48.0, product_height_in=48.0)
    design = design_crate(job, ShopConfig.rev_af_defaults(), StockCatalog.rev_af_defaults())
    assert not design.failed
    osb = design.panel_nest["OSB 7/16"]
    assert osb.sheets_count > 0
    assert osb.waste_pct >= 0.0
    assert design.purchase.total_cost > 0
    assert design.purchase.total_sheets == osb.sheets_count


def test_purchase_summary_tbd_exclusion() -> None:
    # 1x4 runners have priced 96/120/144 in Stock Lumber; strip 1x4 prices to verify TBD exclusion note
    cat = StockCatalog.rev_af_defaults()
    for row in cat.lumber:
        if row.profile == "1x4":
            row.unit_cost = None
    job = JobSpec(product_length_in=56.125, product_width_in=31.125, product_height_in=33.0, opt_runners="Yes")
    design = design_crate(job, ShopConfig.rev_af_defaults(), cat)
    assert not design.failed
    assert "1x4" in design.purchase.tbd_items
    assert "excludes 1 TBD item(s): 1x4" in design.purchase.tbd_exclusion_note
    assert "TBD" not in ""  # note appears in T10
    assert "excludes 1 TBD item(s): 1x4" in design.t10_message


def test_spliced_solid_skid_4way_notch_targeting_and_sw_macro_port(tmp_path: Path) -> None:
    # Force a spliced solid 4x4 skid (>144 in wide) with 4-way notches and check target IDs
    cfg = ShopConfig.house_style_baseline()
    cat = StockCatalog.house_style_baseline()
    job, cfg = apply_test_overrides(
        JobSpec(product_length_in=160.0, product_width_in=150.0, product_height_in=30.0),
        cfg,
        {
            "opt_Skid": "4x4",
            "opt_ForkEntry": "4-way",
            "ScabLenFactor": "4",
            "SpliceKeepOut": "6",
            "SpliceStagger": "24",
            "SpliceFastPerSide": "6",
        },
    )
    design = design_crate(job, cfg, cat, compute_efficiency=False)
    assert not design.failed
    csv_path = write_placement_csv(design.placement_rows, tmp_path / "sw_placement.csv")
    mems = sw_macro_port.load_members(csv_path)
    by_id = {m["id"]: m for m in mems if not m["is_notch"]}
    notches = [m for m in mems if m["is_notch"]]
    assert len(notches) == design.geom.n_skid * 2
    for nt in notches:
        tgt = by_id[nt["notch_target"]]
        ny_mid = (nt["p"][1] + nt["p"][4]) / 2.0
        ylo, yhi = sorted((tgt["p"][1], tgt["p"][4]))
        assert ylo - 0.001 <= ny_mid <= yhi + 0.001
    # Cut list groups must skip notch rows
    groups = sw_macro_port.exp_groups(mems, skip_notch=True)
    assert not any("notch" in k and k.startswith("notch") for k in groups)


def test_jobs_json_v4_roundtrip_and_legacy_fixtures(tmp_path: Path) -> None:
    job = JobSpec(
        job_no="JOB-42",
        customer="caf\u00e9",
        product="2\u00d760\u00b0 unit",
        product_length_in=56.125,
        product_width_in=31.125,
        product_height_in=33.0,
        opt_skid="4x4",
        opt_runners="Yes",
    )
    design = design_crate(job, ShopConfig.rev_af_defaults(), StockCatalog.rev_af_defaults())
    out_file = save_job_json(design, tmp_path / "job.json")
    loaded, raw = load_job_json(out_file)
    assert loaded.customer == "caf\u00e9"
    assert loaded.product == "2\u00d760\u00b0 unit"
    assert loaded.opt_skid == "4x4"
    assert loaded.opt_runners == "Yes"
    assert raw["bom"]["bom_source"] == "generated"

    # Legacy fixtures (unrecognised "4x4" in old skid_build leaves opt_skid blank -> default 2x6 stacked flat x2)
    j2, _ = load_job_json(ROOT / "tests" / "fixtures" / "legacy_skid_2ply.json")
    assert j2.opt_skid == "2x6 stacked flat x2"
    j4, _ = load_job_json(ROOT / "tests" / "fixtures" / "legacy_skid_4x4.json")
    assert j4.opt_skid == ""
    assert j4.skid_build_legacy == "4x4"
