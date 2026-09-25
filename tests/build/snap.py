"""Render a sheet range to PNG (read-only open). Usage: snap.py <wb> <sheet> <range> <out.png>"""
from __future__ import annotations

import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from xl_safe import open_readonly  # noqa: E402


def snap(wb, sheet: str, rng: str, out: str) -> None:
    ws = wb.Worksheets(sheet)
    ws.Activate()
    r = ws.Range(rng)
    for attempt in range(5):
        try:
            r.CopyPicture(1, 2)  # xlScreen, xlBitmap
            break
        except Exception:
            time.sleep(1)
    ch = ws.ChartObjects().Add(0, 0, r.Width, r.Height)
    try:
        ch.Chart.ChartArea.Format.Line.Visible = False
        ch.Activate()
        for attempt in range(5):
            try:
                ch.Chart.Paste()
                break
            except Exception:
                time.sleep(1)
        ch.Chart.Export(str(Path(out).resolve()))
    finally:
        ch.Delete()


if __name__ == "__main__":
    with open_readonly(sys.argv[1]) as (xl, wb):
        xl.Visible = True
        xl.ScreenUpdating = True
        wb.Worksheets(sys.argv[2]).Unprotect("")
        snap(wb, sys.argv[2], sys.argv[3], sys.argv[4])
    print("ok")
