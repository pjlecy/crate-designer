"""Standalone Excel (.xlsx) workbook exporter & SolidWorks cut-list importer."""
from __future__ import annotations

import csv
import io
import math
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .catalog import num_txt
from .models import CrateDesign, LumberBomLine, PanelBomLine

_HDR_FILL = PatternFill("solid", fgColor="1E293B")
_HDR_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_SEC_FILL = PatternFill("solid", fgColor="E2E8F0")
_SEC_FONT = Font(name="Calibri", size=11, bold=True, color="0F172A")
_BOLD_FONT = Font(name="Calibri", size=10, bold=True)
_THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)


def _style_header_row(ws, row_idx: int, col_count: int) -> None:
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = _HDR_FILL
        cell.font = _HDR_FONT
        cell.alignment = Alignment(vertical="center")
        cell.border = _THIN_BORDER


def _style_section_row(ws, row_idx: int, col_count: int) -> None:
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = _SEC_FILL
        cell.font = _SEC_FONT


def _autosize(ws) -> None:
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 54)


def _safe_xlsx_val(v: object) -> object:
    """Prefix text starting with spreadsheet formula triggers to block Excel formula injection."""
    if not isinstance(v, str):
        return v
    if v and v[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + v
    return v


def _safe_row(row: list[object]) -> list[object]:
    return [_safe_xlsx_val(v) for v in row]


def render_xlsx_bytes(design: CrateDesign) -> bytes:
    """Build a multi-sheet .xlsx workbook (Summary, BOM, Cut Plan, Purchase Summary)."""
    wb = Workbook()
    geom = design.geom
    job = design.job
    rules = design.rules
    purch = design.purchase

    # 1. Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.append(["Crate Designer — Engineering Summary", "", ""])
    _style_header_row(ws_sum, 1, 3)

    rows_sum = [
        ("Job Information", "", ""),
        ("Job No", job.job_no or "(unassigned)", ""),
        ("Customer", job.customer or "", ""),
        ("Product", job.product or "", ""),
        ("Designed By", job.designed_by or "", ""),
        ("Status", design.t10_message, ""),
        ("Geometry & Weight", "", ""),
        ("Product L x W x H (in)", f"{num_txt(geom.prod_l)} x {num_txt(geom.prod_w)} x {num_txt(geom.prod_h)}", ""),
        ("Crate Internal Clear (in)", f"{num_txt(geom.l)} x {num_txt(geom.w)} x {num_txt(geom.h)}", ""),
        ("Crate Outside Dims OD (in)", f"{num_txt(geom.od_l)} x {num_txt(geom.od_w)} x {num_txt(geom.od_h)}", ""),
        ("Type", "Pallet / Open Base" if geom.pallet_only else "Enclosed Crate", ""),
        ("Fork Entry", geom.fork_text or ("4-Way Notched" if geom.four_way else "2-Way"), ""),
        ("Weight & Tier", rules.weight_line or f"Tier {geom.tier}", ""),
        ("Strength Margin", f"{design.strength_margin:.2f}x ({design.strength_gov})" if design.strength_gov else "N/A", ""),
        ("Design Rules (1-4)", "", ""),
        ("Rule 1 — Cleats / Spans", rules.cleats_stat, rules.cleats_det),
        ("Rule 2 — Fork Entry", rules.fork_stat, rules.fork_det),
        ("Rule 3 — Stacking / Tip", rules.stack_stat, rules.stack_det),
        ("Rule 4 — Unique Cuts", rules.cuts_stat, rules.cuts_det),
    ]
    if design.efficiency and design.efficiency.baseline_ok:
        eff = design.efficiency
        rows_sum.extend([
            ("Efficiency vs Baseline", "", ""),
            ("Board Count", f"{eff.design_boards} (baseline {eff.base_boards})", ""),
            ("Sheet Count", f"{eff.design_sheets} (baseline {eff.base_sheets})", ""),
            ("Material Cost", f"${eff.design_cost:,.2f} (baseline ${eff.base_cost:,.2f})", ""),
            ("Summary", eff.change_text, ""),
        ])

    for item in rows_sum:
        ws_sum.append(_safe_row(list(item)))
        if item[0] in ("Job Information", "Geometry & Weight", "Design Rules (1-4)", "Efficiency vs Baseline"):
            _style_section_row(ws_sum, ws_sum.max_row, 3)
    ws_sum.freeze_panes = "A2"
    _autosize(ws_sum)

    # 2. BOM
    ws_bom = wb.create_sheet("BOM")
    ws_bom.append(["Section", "Description", "Profile / Material", "Cut W / Len (in)", "Cut H (in)", "Qty", "Notes"])
    _style_header_row(ws_bom, 1, 7)
    for ln in design.lumber_bom:
        ws_bom.append(_safe_row(["Lumber", ln.desc, ln.profile, round(ln.cut_in, 4), "", ln.qty, ln.note]))
    for pn in design.panel_bom:
        ws_bom.append(_safe_row(["Panel", pn.desc, pn.material, round(pn.w_in, 4), round(pn.h_in, 4), pn.qty, pn.note]))
    for hw in design.hardware_bom:
        ws_bom.append(_safe_row(["Hardware", hw.item, "", "", "", hw.qty if hw.qty is not None else "", hw.note]))
    ws_bom.freeze_panes = "A2"
    _autosize(ws_bom)

    # 3. Cut Plan
    ws_cut = wb.create_sheet("Cut Plan")
    ws_cut.append(["Type", "Profile / Material", "Stock #", "Stock Size", "Cuts / Pieces", "Used", "Remnant", "Waste %", "Unit Cost"])
    _style_header_row(ws_cut, 1, 9)
    for prof, res in design.lumber_nest.items():
        for idx, brd in enumerate(res.boards, start=1):
            waste = (brd.remnant_in / brd.stock_len_in * 100.0) if brd.stock_len_in > 0 else 0.0
            cuts_txt = ", ".join(num_txt(c) for c in brd.cuts)
            ws_cut.append(_safe_row([
                "Lumber", prof, idx, f"{num_txt(brd.stock_len_in)} in",
                cuts_txt, round(brd.used_in, 2), round(brd.remnant_in, 2), round(waste, 1),
                brd.unit_cost if brd.unit_cost else "TBD",
            ]))
        for desc, cut_in, qty in res.exceeds_cuts:
            ws_cut.append(_safe_row([
                "Lumber (Unplaced)", prof, "—", "Exceeds active stock",
                f"{qty}x {desc} ({num_txt(cut_in)} in)", "—", "—", "N/A", "—",
            ]))
    for mat, pres in design.panel_nest.items():
        for sh in pres.sheets:
            area = sh.sheet_w_in * sh.sheet_h_in
            waste = (sh.remnant_in2 / area * 100.0) if area > 0 else 0.0
            pcs = "; ".join(f"{c.desc} ({num_txt(c.w_in)}x{num_txt(c.h_in)})" for c in sh.cuts)
            ws_cut.append(_safe_row([
                "Sheet", mat, sh.sheet_no, f"{num_txt(sh.sheet_w_in)}x{num_txt(sh.sheet_h_in)} in",
                pcs, round(sh.used_area_in2, 1), round(sh.remnant_in2, 1), round(waste, 1),
                sh.unit_cost if sh.unit_cost else "TBD",
            ]))
        for desc, w_in, h_in, qty in pres.unplaced_cuts:
            ws_cut.append(_safe_row([
                "Sheet (Unplaced)", mat, "—", "No fitting active sheet",
                f"{qty}x {desc} ({num_txt(w_in)}x{num_txt(h_in)} in)", "—", "—", "N/A", "—",
            ]))
    ws_cut.freeze_panes = "A2"
    _autosize(ws_cut)

    # 4. Purchase Summary
    ws_pur = wb.create_sheet("Purchase Summary")
    ws_pur.append(["Kind", "Item", "Stock Size", "Qty", "Unit Cost ($)", "Extended Cost ($)"])
    _style_header_row(ws_pur, 1, 6)
    for pl in purch.lines:
        ws_pur.append(_safe_row([
            pl.kind.title(),
            pl.item,
            pl.size_label,
            pl.qty,
            "TBD" if (pl.is_tbd or pl.unit_cost is None) else round(pl.unit_cost, 2),
            "TBD" if (pl.is_tbd or pl.extended_cost is None) else round(pl.extended_cost, 2),
        ]))
        r = ws_pur.max_row
        if not pl.is_tbd:
            ws_pur.cell(r, 5).number_format = "$#,##0.00"
            ws_pur.cell(r, 6).number_format = "$#,##0.00"
    ws_pur.append(["", "TOTAL (excl. TBD)", "", purch.total_boards + purch.total_sheets, "", round(purch.total_cost, 2)])
    tot_r = ws_pur.max_row
    for c in range(1, 7):
        ws_pur.cell(tot_r, c).font = _BOLD_FONT
    ws_pur.cell(tot_r, 6).number_format = "$#,##0.00"
    ws_pur.append(["", "Total Board Feet", "", round(purch.total_board_feet, 2), "", ""])
    if purch.tbd_exclusion_note:
        ws_pur.append(["", purch.tbd_exclusion_note, "", "", "", ""])
    if purch.unplaced_note:
        ws_pur.append(_safe_row(["", purch.unplaced_note, "", "", "", ""]))
    ws_pur.freeze_panes = "A2"
    _autosize(ws_pur)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_xlsx(design: CrateDesign, path: str | Path) -> Path:
    """Write CrateDesign Summary/BOM/Cut Plan/Purchase Summary workbook to disk."""
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(render_xlsx_bytes(design))
    return out


def _col_index(headers: list[str], candidates: tuple[str, ...]) -> int | None:
    low = [str(h or "").strip().lower() for h in headers]
    for cand in candidates:
        for idx, h in enumerate(low):
            if cand in h:
                return idx
    return None


def import_sw_bom(path: str | Path) -> tuple[list[LumberBomLine], list[PanelBomLine]]:
    """Parse a SolidWorks weldment cut-list .csv or .xlsx into typed BOM lines."""
    p = Path(path)
    rows_raw: list[list[object]] = []
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        wb = load_workbook(p, data_only=True, read_only=True)
        try:
            ws = wb["BOM"] if "BOM" in wb.sheetnames else wb.active
            if ws is not None:
                for row in ws.iter_rows(values_only=True):
                    rows_raw.append(list(row))
        finally:
            wb.close()
    else:
        with p.open("r", newline="", encoding="utf-8-sig") as fh:
            for row in csv.reader(fh):
                rows_raw.append(list(row))

    if not rows_raw:
        return [], []

    headers = [str(x or "") for x in rows_raw[0]]
    i_sec = _col_index(headers, ("section",))
    i_desc = _col_index(headers, ("description", "item", "part"))
    i_prof = _col_index(headers, ("profile", "lumber", "material"))
    i_len = _col_index(headers, ("length", "cut w / len", "len"))
    i_w = _col_index(headers, ("width", "cut w / len"))
    i_h = _col_index(headers, ("height", "cut h"))
    i_qty = _col_index(headers, ("qty", "quantity"))

    lumber: list[LumberBomLine] = []
    panels: list[PanelBomLine] = []

    def _f(v: object) -> float:
        s = str(v if v is not None else "").strip().lower()
        s = s.replace(",", "").replace("inches", "").replace("inch", "").replace("in.", "").replace("in", "").replace('"', "").strip()
        try:
            val = float(s) if s else 0.0
            return val if math.isfinite(val) else 0.0
        except ValueError:
            return 0.0

    for row in rows_raw[1:]:
        if not any(row):
            continue
        sec = str(row[i_sec] or "").strip().lower() if i_sec is not None and i_sec < len(row) else ""
        if sec == "hardware":
            continue
        desc = str(row[i_desc] or "") if i_desc is not None and i_desc < len(row) else ""
        prof = str(row[i_prof] or "") if i_prof is not None and i_prof < len(row) else ""
        qty = int(round(_f(row[i_qty]))) if i_qty is not None and i_qty < len(row) else 1
        if qty <= 0:
            continue
        w_val = _f(row[i_w]) if i_w is not None and i_w < len(row) else 0.0
        h_val = _f(row[i_h]) if i_h is not None and i_h < len(row) else 0.0
        len_val = _f(row[i_len]) if i_len is not None and i_len < len(row) else 0.0
        pl = prof.lower()
        is_sheet_kw = any(k in pl for k in ("osb", "ply", "mdf", "hdpe", "panel", "sheet"))
        if (sec == "panel" or (w_val > 0 and h_val > 0 and (is_sheet_kw or i_w != i_len))):
            if w_val > 0 and h_val > 0:
                panels.append(PanelBomLine(desc=desc, material=prof, w_in=w_val, h_in=h_val, qty=qty))
        elif len_val > 0:
            lumber.append(LumberBomLine(base=desc, desc=desc, profile=prof, cut_in=len_val, qty=qty))

    return lumber, panels
