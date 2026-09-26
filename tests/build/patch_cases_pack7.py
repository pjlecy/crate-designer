"""Patch tests/cases.csv for pack 7: new columns and Rev U option cases."""
from __future__ import annotations

import csv
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
CASES = ROOT / "tests" / "cases.csv"
EXTRA = ["revs", "cells", "exp_notches"]

PATCH = {
    "(a) reference crate 56.125x31.125x33": {"expect": "ref_positions;csv_match_revt"},
    "fork_h_min 3.5 over 2-ply skid: warning": {
        "exp_t10": "WARNING:~Fork-entry height 3 in (2x6 stacked flat x2 skid) is below fork_h_min 3.5"},
    "tier B 1500 lb": {"exp_t10": "Tier B needs a skid at least~at least t_B 0.5"},
    "tier C 3000 lb": {"exp_t10": "Tier C needs stringers on edge"},
    "skid build 4x6 flat": {"revs": "T"},
    "skid build 3-ply + fork_h_min 3.5 ok": {"revs": "T"},
}

NEW_ROWS = [
    ("# PACK 7 OPTIONS (Rev U). cells = opt_* on the CONSTRUCTION OPTIONS block.", {}),
    ("U1 4x4 skids 48x40x36", {
        "K2": "48", "M2": "40", "K3": "36", "M3": "0", "exp_outside": "51.875x43.875x44.4375",
        "exp_pieces": "47", "exp_counts": "K4=3;M4=20.6875;K5=4;M6=3.5", "cells": "opt_Skid=4x4"}),
    ("U2 4-way PLY deck 60x40x30", {
        "K2": "60", "M2": "40", "K3": "30", "expect": "deck_ply", "exp_outside": "63.875x43.875x37.1875",
        "exp_counts": "K4=4;M4=13.9583;K5=4", "cells": "opt_Deck=PLY 3/4 solid;opt_ForkEntry=4-way"}),
    ("U3 6x6 2x8 PLY walls 96x48x48", {
        "K2": "96", "M2": "48", "K3": "48", "N4": "PLY 1/2", "N5": "OSB 7/16", "expect": "thick_walls",
        "exp_outside": "100x52x58.4375",
        "exp_counts": "K4=5;M4=18.125;K5=5;M5=17;K6=0.15625;M6=5.5",
        "cells": "opt_Skid=6x6;opt_StrProf=2x8;N4=PLY 1/2"}),
    ("U4 on-edge frame 2x6 cleats ref", {
        "K2": "56.125", "M2": "31.125", "K3": "33", "exp_outside": "64x39x40.9375",
        "exp_counts": "K4=4;M4=14;K5=3;M5=10", "cells": "opt_WallFrame=2x4 on edge;opt_LidCleat=2x6"}),
    ("U1 4x4 4-way notches", {
        "K2": "48", "M2": "40", "K3": "36", "expect": "notch_rows", "exp_outside": "51.875x43.875x44.4375",
        "exp_pieces": "47", "cells": "opt_Skid=4x4;opt_ForkEntry=4-way", "exp_notches": "6"}),
    ("2x6 on-edge skid warns", {
        "K2": "56.125", "M2": "31.125", "K3": "33", "exp_t10": "WARNING:~tipping risk",
        "cells": "opt_Skid=2x6 on edge"}),
    ("fork_h_min 3.5 4-way stacked warns", {
        "K2": "56.125", "M2": "31.125", "K3": "33", "overrides": "ForkHMin=3.5",
        "exp_t10": "WARNING:~end-entry openings", "cells": "opt_ForkEntry=4-way"}),
    ("4-way crate too narrow", {
        "K2": "24", "M2": "18", "K3": "12", "expect": "design_fail",
        "exp_t10": "crate too narrow for 4-way", "cells": "opt_ForkEntry=4-way"}),
    ("unknown skid option warns", {
        "K2": "56.125", "M2": "31.125", "K3": "33", "exp_pieces": "44",
        "exp_t10": "WARNING:~not a listed option", "cells": "opt_Skid=7x9 magic"}),
    ("(a) explicit defaults match RevT", {
        "K2": "56.125", "M2": "31.125", "K3": "33", "expect": "csv_match_revt",
        "exp_outside": "60x35x40.9375", "exp_pieces": "44", "exp_t10": "Geometry OK",
        "cells": "opt_Skid=2x6 stacked flat x2;opt_StrProf=2x6;opt_StrOrient=flat;opt_Deck=2x6 boards;"
                 "opt_WallFrame=2x4 flat;opt_LidCleat=2x4;opt_ForkEntry=2-way"}),
]


def main() -> None:
    with CASES.open(encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    base = [c for c in rows[0].keys() if c]
    fieldnames = base + [c for c in EXTRA if c not in base]
    for r in rows:
        for c in EXTRA:
            r.setdefault(c, "")
        if r.get("case") in PATCH:
            r.update(PATCH[r["case"]])
    existing = {r["case"] for r in rows if r.get("case")}
    for case, vals in NEW_ROWS:
        if case.startswith("#"):
            rows.append({fieldnames[0]: case, **{c: "" for c in fieldnames[1:]}})
            continue
        if case in existing:
            for r in rows:
                if r.get("case") == case:
                    r.update(vals)
            continue
        row = {c: "" for c in fieldnames}
        row["case"] = case
        row.update(vals)
        rows.append(row)
    with CASES.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=fieldnames, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    print(f"Patched {CASES.name}: {len(fieldnames)} columns, {len(rows)} rows")


if __name__ == "__main__":
    main()
