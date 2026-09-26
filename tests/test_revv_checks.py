"""Pure-Python checks for the Rev V findings. No Excel and no SolidWorks.

Run: python tests/test_revv_checks.py
"""
from __future__ import annotations

import csv
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))

from sw_macro_port import (  # noqa: E402
    BUILT_BOX, BUILT_STRUCT, canonical_sheet, exp_groups, has_abs_addr, load_members, notch_cut_ok,
    notch_targets, notch_tool, orphan_counts_failure, set_cut_info, sheath_value, struct_plan, tbd_note,
)

FAILS: list[str] = []


def check(label: str, ok: bool, detail: str = "") -> None:
    if ok:
        print(f"ok  {label}")
    else:
        FAILS.append(f"{label}: {detail}")
        print(f"FAIL  {label}: {detail}")


def main() -> int:
    ref = load_members(ROOT / "Exports" / "sw_placement.csv")
    groups = exp_groups(ref, skip_notch=True)
    panel_keys = [k for k in groups if k.startswith("panel|")]
    check("reference crate has 11 cut groups", len(groups) == 11, str(sorted(groups)))
    check("reference crate has no empty cut key", "" not in groups, str(groups.get("")))
    check("every reference panel key carries osb7/16 and 0.4375",
          panel_keys and all(k.startswith("panel|osb7/16|0.4375|") for k in panel_keys), ", ".join(panel_keys))
    texts = {m["cut_txt"] for m in ref}
    check("OSB item name stays OSB 36x60", "OSB 36x60" in texts, ", ".join(sorted(texts)))

    u5 = load_members(HERE / "fixtures" / "u5_notched_4x4.csv")
    new = exp_groups(u5, skip_notch=True)
    old = exp_groups(u5, skip_notch=False)
    check("U5 notched crate expects 13 groups", len(new) == 13, str(sorted(new)))
    check("U5 expected groups have no empty key", "" not in new and all(new.values()), str(new))
    check("old notch counting adds one empty group of 6", len(old) == 14 and old.get("") == 6,
          f"n={len(old)} empty={old.get('')}")
    notches = [m for m in u5 if m["is_notch"]]
    check("U5 has 6 notch rows aimed at the three skids",
          len(notches) == 6 and notch_targets(u5) == {"SKI-1", "SKI-2", "SKI-3"},
          str(notch_targets(u5)))

    plan = dict((k, (ids, opened)) for k, ids, opened in struct_plan(u5))
    skid_key = next(k for k in plan if k.startswith("4x4|"))
    check("notch-target skids are not drawn as structural members", plan[skid_key][0] == [] and plan[skid_key][1] is False,
          str(plan[skid_key]))
    drawn = [i for ids, _ in plan.values() for i in ids]
    check("a 2x8 that is not a notch target stays in the structural draw", "BM-1" in drawn, str(drawn))

    osb = next(m for m in u5 if m["id"] == "PAN-1")
    ply = dict(osb)
    ply["prof"] = "plywood3/4"
    ply["thick"] = 0.75
    set_cut_info(ply)
    check("same-size OSB and plywood panels do not share a cut key", osb["cut_key"] != ply["cut_key"],
          f"{osb['cut_key']} vs {ply['cut_key']}")
    check("plywood panel name stays readable", ply["cut_txt"].startswith("Plywood 3/4 "), ply["cut_txt"])

    check("volume drop inside the tool accepts the cut", notch_cut_ok(0, 1, 100, 80, 25))
    check("non-intersecting tool (no volume drop) is rejected", not notch_cut_ok(0, 1, 100, 100, 25))
    check("errCode and extra bodies are rejected", not notch_cut_ok(1, 1, 100, 80, 25) and not notch_cut_ok(0, 2, 100, 80, 25))
    check("missing volume is rejected", not notch_cut_ok(0, 1, -1, 80, 25))
    check("a drop larger than the tool is rejected", not notch_cut_ok(0, 1, 100, 70, 25))
    check("dust below 0.01 in^3 is rejected", not notch_cut_ok(0, 1, 100, 99.995, 25))

    tool = notch_tool(3.5, 1.5, 0.75, 5, 14)
    check("notch tool grows the open faces only",
          abs(tool["face"] - 3.52) < 1e-9 and abs(tool["thick"] - 1.51) < 1e-9 and abs(tool["z"] - 0.745) < 1e-9
          and abs(tool["bottom"] + 0.01) < 1e-9 and abs(tool["top"] - 1.5) < 1e-9
          and tool["y0"] == 5 and tool["y1"] == 14,
          str(tool))

    check("orphan accepts only a box that was actually cut",
          not orphan_counts_failure(BUILT_BOX, True, False))
    check("a structural target is still an orphan", orphan_counts_failure(BUILT_STRUCT, False, False))
    check("a cut failure already counted is not counted again",
          not orphan_counts_failure(BUILT_BOX, False, True))

    check("PLY 3/4 resolves to Plywood 3/4", sheath_value("PLY 3/4") == "Plywood 3/4")
    check("blank sheathing stays OSB 7/16", sheath_value("") == "OSB 7/16")
    check("(none) clears sheathing", sheath_value("(none)") == "")
    check("stocked Plywood 1/4 is accepted", sheath_value("Plywood 1/4") == "Plywood 1/4")
    check("a digit in the name is not enough", sheath_value("OSB 7/61") is None and sheath_value("Plywood 7/16") is None)

    note = tbd_note([("6x6", 4, "TBD"), ("6x6", 2, "TBD"), ("Plywood 3/4", 2, 136), ("PLY 1/2", 0, "TBD")])
    check("TBD note names only the 6x6 this job buys",
          note == "this job's total excludes 1 TBD item(s): 6x6", note)
    check("a fully priced job has an empty TBD note", tbd_note([("Plywood 3/4", 1, 68), ("2x6", 0, "TBD")]) == "")
    note_ply = tbd_note([("PLY 3/4", 1, "TBD")])
    check("PLY alias in a TBD line is the plywood SKU", note_ply.endswith(": Plywood 3/4"), note_ply)

    check("$N$4 is absolute", has_abs_addr("='Designer Calculator'!$N$4", "$N$4"))
    check("row-relative $N4 is not absolute", not has_abs_addr("='Designer Calculator'!$N4", "$N$4"))
    check("$N$4 is not a prefix of $N$40", not has_abs_addr("='Designer Calculator'!$N$40", "$N$4"))

    pack7 = (ROOT / "tests" / "build" / "pack7_build.py").read_text(encoding="utf-8")
    check("pack7 writes absolute sheathing names", "$N$4" in pack7 and "$N$5" in pack7 and "!${addr}" not in pack7)
    check("pack7 does not add PLY stock rows", '("PLY 1/2"' not in pack7 and '("PLY 3/4"' not in pack7)
    vba = "\n".join(p.read_text(encoding="utf-8") for p in (ROOT / "vba").glob("*.bas"))
    check("sheathing no longer accepts any text with a digit", 'Like "*#*"' not in vba)
    macro = (ROOT / "sw_macros" / "ExportCrateWeldment.bas").read_text(encoding="utf-8")
    check("macro skips notch rows in the cut-list group check",
          "gMem(idx).isNotch Or Len(gMem(idx).cutKey) = 0" in macro)
    check("macro panel cut key includes material and thickness",
          'panel|" & NormKey(CanonicalPanel(.prof)) & "|" & NumTxt(.thickH) & "|" & .sizeTxt' in macro)
    check("macro orphan check requires a box that was cut",
          "gMem(f).built = BUILT_BOX And gMem(i).notchOk" in macro)

    opt = (ROOT / "vba" / "CrateOptions.bas").read_text(encoding="utf-8")
    sizes = re.search(r'LUMBER_SIZES As String = "([^"]+)"\s*&\s*_\s*"([^"]+)"', opt)
    raw = (sizes.group(1) + sizes.group(2)) if sizes else ""
    keys = [part.split("=")[0] for part in raw.split(";") if part]
    with open(ROOT / "sw_profiles" / "profile_map.csv", newline="", encoding="utf-8") as fh:
        mapped = {row["ProfileKey"]: row for row in csv.DictReader(fh)}
    missing_map = [k for k in keys if k not in mapped]
    missing_wh = [k for k in keys if f'Case "{k}":' not in macro]
    check("every lumber option is in profile_map.csv and ProfileWH",
          keys and not missing_map and not missing_wh, f"map {missing_map} ProfileWH {missing_wh}")
    check("2x8 and 6x6 profile sizes match ProfileWH",
          mapped["2x8"]["WidthIn"] == "7.25" and mapped["2x8"]["HeightIn"] == "1.5"
          and mapped["6x6"]["WidthIn"] == "5.5" and mapped["6x6"]["HeightIn"] == "5.5"
          and 'Case "2x8": w = 7.25: h = 1.5' in macro and 'Case "6x6": w = 5.5: h = 5.5' in macro,
          str({k: (mapped[k]["WidthIn"], mapped[k]["HeightIn"]) for k in ("2x8", "6x6")}))
    check("canonical sheet mapping", canonical_sheet("PLY 1/2") == "Plywood 1/2" and canonical_sheet("plywood 3/4") == "Plywood 3/4")
    check("PLY 3/4 and Plywood 3/4 share one nest key",
          canonical_sheet("PLY 3/4").upper() == canonical_sheet("Plywood 3/4").upper())
    house = (ROOT / "vba" / "HouseStyle.bas").read_text(encoding="utf-8")
    splices = (ROOT / "vba" / "Splices.bas").read_text(encoding="utf-8")
    panels = (ROOT / "vba" / "PanelTools.bas").read_text(encoding="utf-8")
    check("SW panel rows and the BOM store the canonical sheet name",
          "gPnlMat(gPnlN) = CanonicalSheet(mat)" in house and "mat = CanonicalSheet(mat)" in splices)
    check("the nest pools on that canonical name", "NormMat = UCase$(CanonicalSheet(s))" in panels)

    if FAILS:
        print(f"\n{len(FAILS)} FAIL")
        return 1
    print("\nall checks passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
