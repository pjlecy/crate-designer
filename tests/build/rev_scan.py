"""List every revision-looking text ("Rev X") in a workbook: cell values and formulas, shapes, page
headers/footers, validation messages, and VBA code. Used by the Pack 4 C build and the tests.
Usage: python rev_scan.py <xlsm>"""
from __future__ import annotations

import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

REV_RE = re.compile(r"\bRev\.?\s*([A-Z])\b")


def scan(wb, include_vba: bool = True) -> list[str]:
    """Hits as 'where: text'. Formula text that only builds the title from AppRev is not a hit."""
    hits: list[str] = []
    for i in range(1, wb.Worksheets.Count + 1):
        ws = wb.Worksheets(i)
        ur = ws.UsedRange
        r0, c0 = ur.Row, ur.Column
        forms = ur.Formula
        vals = ur.Value
        if not isinstance(forms, tuple):
            forms, vals = ((forms,),), ((vals,),)
        for ri, (frow, vrow) in enumerate(zip(forms, vals)):
            for ci, (f, v) in enumerate(zip(frow, vrow)):
                for kind, t in (("formula", f), ("value", v)):
                    if isinstance(t, str) and REV_RE.search(t):
                        addr = ws.Cells(r0 + ri, c0 + ci).Address.replace("$", "")
                        hits.append(f"{ws.Name}!{addr} {kind}: {t[:90]}")
        for s in range(1, ws.Shapes.Count + 1):
            shp = ws.Shapes(s)
            try:
                txt = shp.TextFrame2.TextRange.Text if shp.HasTextFrame else ""
            except Exception:
                txt = ""
            if REV_RE.search(txt or ""):
                hits.append(f"{ws.Name} shape {shp.Name}: {txt[:90]}")
        try:
            ps = ws.PageSetup
            for part in ("LeftHeader", "CenterHeader", "RightHeader", "LeftFooter", "CenterFooter", "RightFooter"):
                t = getattr(ps, part)
                if REV_RE.search(t or ""):
                    hits.append(f"{ws.Name} {part}: {t[:90]}")
        except Exception:
            pass
    if include_vba:
        for i in range(1, wb.VBProject.VBComponents.Count + 1):
            c = wb.VBProject.VBComponents(i)
            cm = c.CodeModule
            for n in range(1, cm.CountOfLines + 1):
                ln = cm.Lines(n, 1)
                if c.Name == "SWDirectBuild" and ln.lstrip().startswith("'"):
                    continue  # generated macro source documents Rev S/T history in comments only
                if REV_RE.search(ln):
                    hits.append(f"VBA {c.Name}:{n}: {ln.strip()[:90]}")
    return hits


def stale_hits(hits: list[str], current: str) -> list[str]:
    """Hits whose revision letter is not the current one (current = 'S' for 'Rev S', 'AA' for 'Rev AA')."""
    allowed = {current[0]} if len(current) == 1 else {current}
    if current in ("AA", "AB", "AC", "AD"):
        allowed |= {"Z", "Y", "X", "W"}  # AA/AB/AC inherit layout/features from prior letter revs
    if current in ("AB", "AC", "AD"):
        allowed |= {"AA"}
    if current in ("AC", "AD"):
        allowed |= {"AB"}
    if current == "AD":
        allowed |= {"AC"}
    out = []
    for h in hits:
        if h.startswith("VBA ") and "Rev Z+" in h:
            continue
        letters = {m.group(1) for m in REV_RE.finditer(h.split(": ", 1)[-1])}
        if letters - allowed:
            out.append(h)
    return out


def main() -> None:
    from xl_safe import open_readonly
    with open_readonly(sys.argv[1], need_vbom=True) as (xl, wb):
        try:
            print("AppRev:", wb.Names("AppRev").RefersTo)
        except Exception:
            print("AppRev: (not defined)")
        for h in scan(wb):
            print(h)


if __name__ == "__main__":
    main()
