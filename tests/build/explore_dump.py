"""Read-only dump of a workbook: VBA modules, cell formulas/values, validation, names, shapes."""
from __future__ import annotations

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from xl_safe import ROOT, export_modules, open_readonly  # noqa: E402


def main(path: str, out: str) -> None:
    out_dir = Path(out)
    out_dir.mkdir(parents=True, exist_ok=True)
    with open_readonly(path, need_vbom=True) as (xl, wb):
        export_modules(wb, out_dir / "vba")
        info = {"sheets": [], "names": []}
        for i in range(1, wb.Names.Count + 1):
            n = wb.Names(i)
            info["names"].append([n.Name, n.RefersTo])
        for i in range(1, wb.Worksheets.Count + 1):
            ws = wb.Worksheets(i)
            ur = ws.UsedRange
            sh = {"name": ws.Name, "visible": ws.Visible, "used": ur.Address, "shapes": [], "dv": []}
            for s in range(1, ws.Shapes.Count + 1):
                shp = ws.Shapes(s)
                try:
                    act = shp.OnAction
                except Exception:
                    act = None
                try:
                    txt = shp.TextFrame2.TextRange.Text if shp.HasTextFrame else ""
                except Exception:
                    txt = ""
                sh["shapes"].append([shp.Name, shp.TopLeftCell.Address, act, txt[:60]])
            lines = []
            vals = ur.Formula
            r0, c0 = ur.Row, ur.Column
            if not isinstance(vals, tuple):
                vals = ((vals,),)
            for ri, row in enumerate(vals):
                for ci, f in enumerate(row):
                    if f not in (None, ""):
                        addr = ws.Cells(r0 + ri, c0 + ci).Address.replace("$", "")
                        s = str(f)
                        if s.startswith("="):
                            v = ws.Cells(r0 + ri, c0 + ci).Text
                            lines.append(f"{addr}\t{s}\t=> {v}")
                        else:
                            lines.append(f"{addr}\t{s}")
            (out_dir / f"cells_{ws.Name.replace(' ', '_')}.txt").write_text("\n".join(lines), encoding="utf-8")
            # data validation scan over used range
            try:
                for area_cell in ur.SpecialCells(-4174):  # xlCellTypeAllValidation
                    v = area_cell.Validation
                    try:
                        sh["dv"].append([area_cell.Address.replace("$", ""), v.Type, v.Operator, v.Formula1, v.Formula2 if v.Operator in (1, 2) else ""])
                    except Exception as e:
                        sh["dv"].append([area_cell.Address.replace("$", ""), "err", str(e)])
            except Exception:
                pass
            info["sheets"].append(sh)
        (out_dir / "info.json").write_text(json.dumps(info, indent=1, default=str), encoding="utf-8")
    print("ok", out_dir)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else str(ROOT / "Lumber_Efficiency_Designer_Calculator_RevS.xlsm"),
         sys.argv[2] if len(sys.argv) > 2 else str(Path.home() / "AppData/Local/Temp/crate_explore"))
