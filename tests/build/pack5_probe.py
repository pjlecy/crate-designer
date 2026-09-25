"""Read-only look at the Designer cells that pack 5 relabels / retires (values, formulas, merges, DV).
Usage: python pack5_probe.py <xlsm> [range ...]"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from xl_safe import open_readonly  # noqa: E402

DES = "Designer Calculator"


def main() -> None:
    rngs = sys.argv[2:] or ["I2:T11", "AD13:AH24", "AD33:AH60", "A44:B60"]
    with open_readonly(sys.argv[1]) as (xl, wb):
        ws = wb.Worksheets(DES)
        for addr in rngs:
            for c in ws.Range(addr):
                f = c.Formula
                if f in (None, ""):
                    continue
                m = c.MergeArea.Address.replace("$", "") if c.MergeCells else ""
                try:
                    dv = c.Validation.Formula1
                except Exception:
                    dv = ""
                print(f"{c.Address.replace('$', '')}: {str(f)[:110]!r} merge={m} dv={dv!r} locked={c.Locked}")
        print("Print_Area:", ws.PageSetup.PrintArea)


if __name__ == "__main__":
    main()
