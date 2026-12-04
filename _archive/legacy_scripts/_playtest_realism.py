"""Play-test Rev R: scenarios + geometry audits for realism bugs."""
from __future__ import annotations

import math
from pathlib import Path

import win32com.client as win32

ROOT = Path(__file__).resolve().parents[2]
DST = ROOT / "_archive" / "old_revs" / "Lumber_Efficiency_Designer_Calculator_RevR.xlsm"


def groups(sw):
    last = int(sw.Cells(sw.Rows.Count, 1).End(-4162).Row)
    g = {}
    members = []
    for r in range(2, last + 1):
        grp = str(sw.Cells(r, 2).Value or "")
        if not grp:
            continue
        g[grp] = g.get(grp, 0) + 1
        members.append(
            {
                "group": grp,
                "prof": str(sw.Cells(r, 3).Value or ""),
                "x1": float(sw.Cells(r, 5).Value or 0),
                "y1": float(sw.Cells(r, 6).Value or 0),
                "z1": float(sw.Cells(r, 7).Value or 0),
                "x2": float(sw.Cells(r, 8).Value or 0),
                "y2": float(sw.Cells(r, 9).Value or 0),
                "z2": float(sw.Cells(r, 10).Value or 0),
                "length": float(sw.Cells(r, 11).Value or 0),
            }
        )
    return g, members


def bom(ws):
    rows = []
    for r in range(13, 45):
        b = ws.Range(f"B{r}").Value
        if not b:
            break
        rows.append(
            {
                "name": str(b),
                "prof": str(ws.Range(f"C{r}").Value or ""),
                "cut": ws.Range(f"D{r}").Value,
                "qty": ws.Range(f"E{r}").Value,
            }
        )
    return rows


def panel_bom(ws):
    rows = []
    for r in range(13, 45):
        name = ws.Cells(r, 15).Value
        if not name:
            continue
        rows.append(
            {
                "name": str(name),
                "mat": str(ws.Cells(r, 16).Value or ""),
                "a": ws.Cells(r, 17).Value,
                "b": ws.Cells(r, 18).Value,
                "qty": ws.Cells(r, 19).Value,
            }
        )
    return rows


def unlock(ws):
    try:
        ws.Unprotect("")
    except Exception:
        pass


def set_base(ws, L=48, W=40, H=36, gap=0):
    unlock(ws)
    ws.Range("AI2").Value = "SILENT"
    ws.Range("K2").Value = L
    ws.Range("M2").Value = W
    ws.Range("K3").Value = H
    ws.Range("M3").Value = gap
    ws.Range("K4").Value = "4x4"
    ws.Range("M4").Value = 3
    ws.Range("K5").Value = "2x6"
    ws.Range("M5").Value = ""
    ws.Range("K6").Value = "(none)"
    ws.Range("K7").Value = "(none)"


def path_len(m):
    return math.sqrt(
        (m["x2"] - m["x1"]) ** 2 + (m["y2"] - m["y1"]) ** 2 + (m["z2"] - m["z1"]) ** 2
    )


def main():
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        excel.AutomationSecurity = 1
    except Exception:
        pass

    findings = []
    wb = excel.Workbooks.Open(str(DST.resolve()))
    try:
        ws = wb.Worksheets("Designer Calculator")
        unlock(ws)
        sw = wb.Worksheets("SW Export")
        lay = wb.Worksheets("Layout")

        # --- A: blank wall/lid defaults ---
        set_base(ws)
        ws.Range("N4").Value = ""
        ws.Range("N5").Value = ""
        excel.Run("GenerateCrateFromSize")
        g, mem = groups(sw)
        style = str(lay.Range("B6").Value or "")
        findings.append(
            {
                "id": "A",
                "scenario": "Blank Wall/Lid cells",
                "style": style,
                "SideDiag": g.get("SideDiag", 0),
                "PanelWall": g.get("PanelWall", 0),
                "PanelLid": g.get("PanelLid", 0),
                "bug": g.get("SideDiag", 0) == 0 and g.get("PanelWall", 0) == 4,
                "note": "Empty N4/N5 force plywood → sheathed, no diags",
            }
        )

        # --- B: explicit open ---
        set_base(ws)
        ws.Range("N4").Value = "(none)"
        ws.Range("N5").Value = "(none)"
        excel.Run("GenerateCrateFromSize")
        g, mem = groups(sw)
        b = bom(ws)
        posts = [m for m in mem if m["group"] == "CornerPost"]
        rails = [m for m in mem if m["group"] == "BottomRail"]
        # Interior between post centerlines inset
        # Post CL at 0.75; face 3.5 along X in layout but seating uses 1.5
        # Clear between inner faces of posts if posts are 1.5x1.5 from corner: L-3
        clear_L = 48 - 3
        clear_W = 40 - 3
        lid_brace_bom = [x for x in b if "Lid brace" in x["name"]]
        cleat_bom = [x for x in b if "cleat" in x["name"].lower()]
        str_z = next(m["z1"] for m in mem if m["group"] == "Stringer")
        hdr_z = next(m["z1"] for m in mem if m["group"] == "BottomEnd")
        z_base = next(m["z1"] for m in mem if m["group"] == "BottomRail")
        z_top = next(m["z2"] for m in mem if m["group"] == "CornerPost")
        findings.append(
            {
                "id": "B",
                "scenario": "Open crate (none)/(none) 48x40x36",
                "style": str(lay.Range("B6").Value or ""),
                "members": len(mem),
                "clear_approx_LxW": f"{clear_L} x {clear_W}",
                "product_LxW": "48 x 40",
                "product_fits": clear_L >= 48 and clear_W >= 40,
                "zBase": round(z_base, 3),
                "zTop_rail_CL": round(z_top, 3),
                "overall_to_top_rail": round(z_top + 0.75, 3),
                "header_above_stringer": round(hdr_z - str_z, 3),
                "lid_brace_on_BOM": len(lid_brace_bom) > 0,
                "cleat_lines": len(cleat_bom),
                "SideDiag": g.get("SideDiag", 0),
                "EndDiag": g.get("EndDiag", 0),
            }
        )

        # BOM vs path length for rails/diags
        mismatches = []
        for name, grp in [
            ("Bottom rail 2x4", "BottomRail"),
            ("Side diagonal 2x4", "SideDiag"),
            ("Corner post 2x4", "CornerPost"),
        ]:
            brow = next((x for x in b if x["name"] == name), None)
            mrow = next((m for m in mem if m["group"] == grp), None)
            if brow and mrow:
                pl = path_len(mrow)
                cut = float(brow["cut"])
                if abs(pl - cut) > 0.05:
                    mismatches.append(f"{name}: BOM {cut} vs path {pl:.4f}")
        findings.append({"id": "B2", "bom_path_mismatches": mismatches or ["none (lumber OK)"]})

        # --- C: sheathed + floor ---
        set_base(ws)
        ws.Range("N4").Value = "Plywood 3/4"
        ws.Range("N5").Value = "Plywood 1/2"
        ws.Range("K7").Value = "Plywood 1/2"
        excel.Run("GenerateCrateFromSize")
        g, mem = groups(sw)
        floors = [m for m in mem if m["group"] == "PanelFloor"]
        walls = [m for m in mem if m["group"] == "PanelWall"]
        deck = [m for m in mem if m["group"] == "TopDeck"]
        deck_top_z = max(m["z1"] for m in deck) + 0.75 if deck else None  # CL + half thick approx
        floor_z = floors[0]["z1"] if floors else None
        # Better: top deck thick 1.5, CL = topT/2 above headers...
        topdeck_cl = next(m["z1"] for m in mem if m["group"] == "TopDeck")
        findings.append(
            {
                "id": "C",
                "scenario": "Sheathed + floor sheet",
                "style": str(lay.Range("B6").Value or ""),
                "SideDiag": g.get("SideDiag", 0),
                "PanelWall": g.get("PanelWall", 0),
                "PanelLid": g.get("PanelLid", 0),
                "PanelFloor": g.get("PanelFloor", 0),
                "floor_z": floor_z,
                "topdeck_CL_z": topdeck_cl,
                "floor_under_skids": floor_z is not None and floor_z < 1.0,
                "wall_span_example": (
                    f"L-wall YZ {walls[0]['y1']},{walls[0]['z1']}→{walls[0]['y2']},{walls[0]['z2']}"
                    if walls
                    else None
                ),
                "panel_SW_length_vs_BOM": round(floors[0]["length"], 2) if floors else None,
                "panel_BOM_LxW": "48x40 expected; SW Length is face diagonal",
            }
        )

        # --- D: pallet ---
        set_base(ws, H=0)
        ws.Range("N4").Value = "(none)"
        ws.Range("N5").Value = "(none)"
        ws.Range("K7").Value = "Plywood 1/2"
        excel.Run("GenerateCrateFromSize")
        g, mem = groups(sw)
        floors = [m for m in mem if m["group"] == "PanelFloor"]
        findings.append(
            {
                "id": "D",
                "scenario": "Pallet H=0 + floor sheet",
                "members": len(mem),
                "groups": g,
                "has_frame": g.get("CornerPost", 0) > 0,
                "floor_z": floors[0]["z1"] if floors else None,
                "floor_on_deck": floors[0]["z1"] > 3 if floors else False,
            }
        )

        # --- E: sheathed sides only (no lid) ---
        set_base(ws)
        ws.Range("N4").Value = "OSB 7/16"
        ws.Range("N5").Value = "(none)"
        ws.Range("K7").Value = "(none)"
        excel.Run("GenerateCrateFromSize")
        g, mem = groups(sw)
        b = bom(ws)
        lid_brace = any("Lid brace" in x["name"] for x in b)
        findings.append(
            {
                "id": "E",
                "scenario": "Sheathed sides, no lid",
                "style": str(lay.Range("B6").Value or ""),
                "PanelWall": g.get("PanelWall", 0),
                "PanelLid": g.get("PanelLid", 0),
                "SideDiag": g.get("SideDiag", 0),
                "lid_brace_still_present": lid_brace,
            }
        )

        # --- F: gap / sort ---
        set_base(ws, L=36, W=40, H=48, gap=1)
        ws.Range("N4").Value = "(none)"
        ws.Range("N5").Value = "(none)"
        excel.Run("GenerateCrateFromSize")
        g, mem = groups(sw)
        stringer = next(m for m in mem if m["group"] == "Stringer")
        post = next(m for m in mem if m["group"] == "CornerPost")
        findings.append(
            {
                "id": "F",
                "scenario": "Enter 36x40x48 gap=1 → axis sort",
                "stringer_len": round(path_len(stringer), 2),
                "post_len": round(path_len(post), 2),
                "expected_after_sort_plus_gap": "L>=W>=H with +2 gap → 50 x 42 x 38",
                "layout_size": str(lay.Range("B4").Value or ""),
            }
        )

        # --- G: tiny crate stress ---
        set_base(ws, L=12, W=10, H=8)
        ws.Range("N4").Value = "(none)"
        ws.Range("N5").Value = "(none)"
        excel.Run("GenerateCrateFromSize")
        g, mem = groups(sw)
        rail = next(m for m in mem if m["group"] == "BottomRail")
        findings.append(
            {
                "id": "G",
                "scenario": "Tiny 12x10x8 open",
                "rail_len": round(path_len(rail), 2),
                "stile_groups": g.get("BottomStile", 0),
                "rail_cut_OK": path_len(rail) == 12 - 3,
                "members": len(mem),
            }
        )

        # Diagonal coplanar check on open 48
        set_base(ws)
        ws.Range("N4").Value = "(none)"
        ws.Range("N5").Value = "(none)"
        excel.Run("GenerateCrateFromSize")
        _, mem = groups(sw)
        side_diags = [m for m in mem if m["group"] == "SideDiag"]
        bot_rails = [m for m in mem if m["group"] == "BottomRail"]
        same_y = all(
            any(abs(d["y1"] - r["y1"]) < 0.01 for r in bot_rails) for d in side_diags
        )
        both_same_sense = all(d["x2"] > d["x1"] and d["z2"] > d["z1"] for d in side_diags)
        findings.append(
            {
                "id": "H",
                "scenario": "Diagonal placement realism",
                "diags_coplanar_with_rails": same_y,
                "both_diags_same_diagonal_sense": both_same_sense,
            }
        )

        # Print JSON-ish
        import json

        print(json.dumps(findings, indent=2, default=str))
        # Don't save — playtest only
    finally:
        wb.Close(False)
        excel.Quit()


if __name__ == "__main__":
    main()
