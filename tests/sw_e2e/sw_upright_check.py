"""Read-only: check a SW part stands upright (Y-up), base under walls; save iso/front shots.
usage: sw_upright_check.py <doc title> <out prefix (no ext)>"""
import sys, types, re, json, subprocess, os, time, pythoncom, win32com.client as w
from win32com.client import VARIANT
sw = w.dynamic.Dispatch(pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
def FM(o, *n): o._FlagAsMethod(*n); return o
def val(x): return x() if isinstance(x, types.MethodType) else x
title, prefix = sys.argv[1:3]
if "120204" in title or "134126" in title: sys.exit("refusing Peter's part")
doc = None; d = sw.GetFirstDocument
while d is not None:
    if d.GetTitle.lower().startswith(title.lower()): doc = d
    d = d.GetNext
if doc is None: sys.exit("doc not found " + title)
FM(sw, "ActivateDoc3")
sw.ActivateDoc3(doc.GetTitle, False, 0, VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0))
FM(doc, "GetBodies2", "ShowNamedView2", "ViewZoomtofit2")
M = 1/0.0254
bodies = list(doc.GetBodies2(0, True))
B = [(b.Name, [v*M for v in val(b.GetBodyBox)]) for b in bodies]
lo = [min(b[1][i] for b in B) for i in range(3)]; hi = [max(b[1][i+3] for b in B) for i in range(3)]
R = {"title": doc.GetTitle, "n": len(B), "bbox_min": [round(v,4) for v in lo], "bbox_max": [round(v,4) for v in hi],
     "bbox_XYZ": [round(hi[i]-lo[i],4) for i in range(3)]}
def cls(n):
    s = n.lower()
    if re.match(r"(skid|stringer|deck)", s): return "base"
    if "lid" in s: return "lid"
    if re.match(r"(side|end|panel ?side|panel ?end|panelside|panelend)", s): return "wall"
    return "other"
groups = {}
for n, bb in B: groups.setdefault(cls(n), []).append((n, bb))
R["counts"] = {k: len(v) for k, v in groups.items()}
R["names_other"] = [n for n, _ in groups.get("other", [])][:10]
base = groups.get("base", []); walls = groups.get("wall", []); lid = groups.get("lid", [])
wall_bot = min(bb[1] for _, bb in walls) if walls else None
lid_bot = min(bb[1] for _, bb in lid) if lid else None
skid_top = max((bb[4] for n, bb in base if n.lower().startswith("skid")), default=None)
base_top = max((bb[4] for _, bb in base), default=None)
bad = []
for n, bb in base:
    if bb[1] < lo[1]-1e-3 or (lid_bot is not None and bb[4] > lid_bot+1e-3): bad.append(n+" Y")
    if bb[0] < lo[0]-1e-3 or bb[3] > hi[0]+1e-3 or bb[2] < lo[2]-1e-3 or bb[5] > hi[2]+1e-3: bad.append(n+" footprint")
R.update({"min_Y": round(lo[1],4), "skid_top_Y": skid_top, "base_top_Y": base_top, "wall_bottom_Y": wall_bot,
          "lid_bottom_Y": lid_bot, "base_bad": bad,
          "upright_ok": bool(base) and abs(lo[1]) < 1e-3 and skid_top is not None and wall_bot is not None
                        and skid_top <= wall_bot+1e-3 and lid_bot is not None and base_top < lid_bot and not bad})
for view, vid, tag in (("*Isometric", 7, "iso"), ("*Front", 1, "front")):
    doc.ShowNamedView2(view, vid); doc.ViewZoomtofit2(); time.sleep(1.5)
    out = f"{prefix}_{tag}.png"
    r = subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "shot_sw.py"), out], capture_output=True, text=True)
    R[tag] = out if os.path.exists(out) else ("shot failed " + r.stdout + r.stderr)
print(json.dumps(R, indent=1, default=str))
