# -*- coding: utf-8 -*-
"""Read-only audit: export VBA modules and key Designer cells of a workbook into this folder.
Usage: python _export_audit.py <workbook.xlsm>"""
import argparse
import os, re, json, sys
from pathlib import Path

import win32com.client as win32
import pythoncom

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from _safe_xl import _KEYS, _NAMES, _get, _set  # noqa: E402

_ap = argparse.ArgumentParser(description=__doc__)
_ap.add_argument("target", help="workbook to audit (opened read-only)")
wb_path = str(Path(_ap.parse_args().target).resolve())
out_dir = Path(__file__).resolve().parent
out_dir.mkdir(parents=True, exist_ok=True)
_reg_snapshot = {(p, n): _get(p, n) for p in _KEYS for n in _NAMES}

vbext_ct_StdModule = 1
vbext_ct_ClassModule = 2
vbext_ct_MSForm = 3
vbext_ct_Document = 100

ext_map = {
    vbext_ct_StdModule: ".bas",
    vbext_ct_ClassModule: ".cls",
    vbext_ct_MSForm: ".frm",
    vbext_ct_Document: ".cls",
}

pythoncom.CoInitialize()
excel = None
wb = None
results = {
    "exported": [],
    "export_errors": [],
    "cells": {},
    "component_count": 0,
}


def ser(o):
    if isinstance(o, (str, int, float, bool)) or o is None:
        return o
    if isinstance(o, tuple):
        return [ser(x) for x in o]
    if isinstance(o, list):
        return [ser(x) for x in o]
    if isinstance(o, dict):
        return {str(k): ser(v) for k, v in o.items()}
    try:
        return str(o)
    except Exception:
        return repr(o)


try:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AutomationSecurity = 1  # msoAutomationSecurityLow

    wb = excel.Workbooks.Open(wb_path, ReadOnly=True, UpdateLinks=0)

    # --- Export VBA ---
    try:
        vbproj = wb.VBProject
    except Exception as e:
        results["export_errors"].append(f"Cannot access VBProject: {e}")
        vbproj = None

    if vbproj is not None:
        for i in range(1, vbproj.VBComponents.Count + 1):
            comp = vbproj.VBComponents(i)
            name = comp.Name
            ctype = comp.Type
            ext = ext_map.get(ctype, f".type{ctype}")
            safe = re.sub(r'[<>:"/\\|?*]', "_", name)
            dest = out_dir / f"{safe}{ext}"
            try:
                comp.Export(str(dest))
                results["exported"].append(str(dest))
            except Exception as e:
                try:
                    cm = comp.CodeModule
                    text = ""
                    if cm.CountOfLines > 0:
                        text = cm.Lines(1, cm.CountOfLines)
                    dest.write_text(text, encoding="utf-8", errors="replace")
                    results["exported"].append(str(dest) + " (fallback write)")
                except Exception as e2:
                    results["export_errors"].append(f"{name}: export={e}; fallback={e2}")
            results["component_count"] += 1

    # --- Dump key cells from Designer Calculator ---
    sheet_names = [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)]
    results["sheet_names"] = sheet_names

    def find_sheet(candidates):
        for n in sheet_names:
            for c in candidates:
                if n.lower() == c.lower() or c.lower() in n.lower():
                    return n
        return None

    dc_name = find_sheet(["Designer Calculator", "DesignerCalculator", "Calculator"])
    results["designer_sheet"] = dc_name

    def cell_dump(ws, addr):
        rng = ws.Range(addr)
        return {"value": rng.Value, "formula": rng.Formula}

    if dc_name:
        ws = wb.Worksheets(dc_name)
        dumps = {
            "AD1:AH14": "AD1:AH14",
            "D3_kerf": "D3",
            "C7_cost": "C7",
            "AD12": "AD12",
            "AD13": "AD13",
            "AE3": "AE3",
            "AE10": "AE10",
            "AE11": "AE11",
            "AF10": "AF10",
            "AG10": "AG10",
            "AH10": "AH10",
            "AD10": "AD10",
        }
        for key, addr in dumps.items():
            try:
                results["cells"][key] = cell_dump(ws, addr)
            except Exception as e:
                results["cells"][key] = {"error": str(e)}

        detail = {}
        for r in range(1, 15):
            for col in ["AD", "AE", "AF", "AG", "AH"]:
                addr = f"{col}{r}"
                try:
                    cell = ws.Range(addr)
                    detail[addr] = {
                        "value": cell.Value,
                        "formula": cell.Formula if cell.HasFormula else None,
                        "number_format": cell.NumberFormat,
                    }
                except Exception as e:
                    detail[addr] = {"error": str(e)}
        results["generate_block_detail"] = detail

        # KPI rows 6-7 (A:AH)
        for row in (6, 7):
            row_data = {}
            for col_i in range(1, 35):
                cell = ws.Cells(row, col_i)
                val = cell.Value
                if val is not None and str(val).strip() != "":
                    row_data[cell.Address.replace("$", "")] = {
                        "value": val,
                        "formula": cell.Formula if cell.HasFormula else None,
                    }
            results[f"KPI_row{row}_nonempty"] = row_data

        lumber_h = {}
        for col_i in range(1, 35):
            cell = ws.Cells(12, col_i)
            val = cell.Value
            if val is not None and str(val).strip() != "":
                lumber_h[cell.Address.replace("$", "")] = val
        results["lumber_headers_row12"] = lumber_h

        panel_h = {}
        for r in range(12, 16):
            for col_i in range(14, 35):
                cell = ws.Cells(r, col_i)
                val = cell.Value
                if val is not None and str(val).strip() != "":
                    panel_h[cell.Address.replace("$", "")] = {
                        "value": val,
                        "formula": cell.Formula if cell.HasFormula else None,
                    }
        results["panel_headers_area"] = panel_h

    dump_path = out_dir / "_audit_dump.json"
    with open(dump_path, "w", encoding="utf-8") as f:
        json.dump(ser(results), f, indent=2, ensure_ascii=False)
    print("DUMP_JSON", dump_path)
    print("EXPORTED", len(results["exported"]))
    print("ERRORS", results["export_errors"])
    print("SHEETS", sheet_names)
    print("DESIGNER", dc_name)

finally:
    try:
        if wb is not None:
            wb.Close(SaveChanges=False)
    except Exception:
        pass
    try:
        if excel is not None:
            excel.Quit()
    except Exception:
        pass
    for (_p, _n), _v in _reg_snapshot.items():
        if _get(_p, _n) != _v:
            _set(_p, _n, _v)
    pythoncom.CoUninitialize()

print("DONE")
