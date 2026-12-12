"""Purchase Summary aggregation replacing the Excel Purchase Summary sheet formulas."""
from __future__ import annotations

from collections import Counter

from .catalog import canonical_sheet, lumber_price, sheet_price
from .models import (
    LumberNestResult,
    PanelNestResult,
    PurchaseLine,
    PurchaseSummary,
    StockCatalog,
)


def build_purchase_summary(
    lumber_nest: dict[str, LumberNestResult],
    panel_nest: dict[str, PanelNestResult],
    catalog: StockCatalog,
) -> PurchaseSummary:
    lines: list[PurchaseLine] = []
    lumber_cost = 0.0
    sheet_cost = 0.0
    total_boards = 0
    total_sheets = 0
    total_bf = 0.0
    tbd_items: list[str] = []

    unplaced_items: list[str] = []
    lum_counts: Counter[tuple[str, float]] = Counter()
    for prof, res in sorted(lumber_nest.items()):
        total_bf += res.board_feet
        if res.exceeds_cuts:
            exc_qty = sum(q for _, _, q in res.exceeds_cuts)
            if exc_qty > 0:
                unplaced_items.append(f"{prof} ({exc_qty} pc{'s' if exc_qty != 1 else ''})")
        for b in res.boards:
            lum_counts[(prof, b.stock_len_in)] += 1

    for (prof, length_in), qty in sorted(lum_counts.items()):
        price = lumber_price(prof, length_in, catalog)
        is_tbd = price <= 0
        ext = None if is_tbd else round(qty * price, 2)
        if ext is not None:
            lumber_cost += ext
        elif prof not in tbd_items:
            tbd_items.append(prof)
        total_boards += qty
        lines.append(
            PurchaseLine(
                kind="lumber",
                item=prof,
                size_label=f"{length_in:g} in",
                qty=qty,
                unit_cost=price if not is_tbd else None,
                extended_cost=ext,
                is_tbd=is_tbd,
            )
        )

    sheet_counts: Counter[tuple[str, float, float]] = Counter()
    for mat, res in sorted(panel_nest.items()):
        if res.unplaced_cuts:
            unp_qty = sum(q for _, _, _, q in res.unplaced_cuts)
            if unp_qty > 0:
                unplaced_items.append(f"{canonical_sheet(mat)} ({unp_qty} panel{'s' if unp_qty != 1 else ''})")
        for sp in res.sheets:
            sheet_counts[(canonical_sheet(mat), sp.sheet_w_in, sp.sheet_h_in)] += 1

    for (mat, sw, sh), qty in sorted(sheet_counts.items()):
        price = sheet_price(mat, sw, sh, catalog)
        is_tbd = price <= 0
        ext = None if is_tbd else round(qty * price, 2)
        if ext is not None:
            sheet_cost += ext
        elif mat not in tbd_items:
            tbd_items.append(mat)
        total_sheets += qty
        lines.append(
            PurchaseLine(
                kind="sheet",
                item=mat,
                size_label=f"{sw:g}x{sh:g}",
                qty=qty,
                unit_cost=price if not is_tbd else None,
                extended_cost=ext,
                is_tbd=is_tbd,
            )
        )

    note = ""
    if tbd_items:
        note = f"this job's total excludes {len(tbd_items)} TBD item(s): {', '.join(tbd_items)}"
    unplaced_note = (
        f"Purchase order omits unplaced stock ({len(unplaced_items)} group(s)): {', '.join(unplaced_items)}"
        if unplaced_items
        else ""
    )

    return PurchaseSummary(
        lines=lines,
        lumber_cost=round(lumber_cost, 2),
        sheet_cost=round(sheet_cost, 2),
        total_cost=round(lumber_cost + sheet_cost, 2),
        total_boards=total_boards,
        total_sheets=total_sheets,
        total_board_feet=round(total_bf, 2),
        tbd_items=tbd_items,
        tbd_exclusion_note=note,
        unplaced_items=unplaced_items,
        unplaced_note=unplaced_note,
    )
