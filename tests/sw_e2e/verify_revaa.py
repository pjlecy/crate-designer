"""Read-only checks on one of MY new SW parts: body count vs Excel pieces, bbox vs OD, upright (Y up, base under),
floating bodies, rule-1 frame spans (max clear bay <= PanelSpanMax), family counts vs Excel BOM.
usage: verify_revaa.py <doc title> <gen.json> <tag> <span_max> <out json>"""
import sys, types, re, json, collections, pythoncom, win32com.client as w
from win32com.client import VARIANT
title, genj, tag, span, outj = sys.argv[1], sys.argv[2], sys.argv[3], float(sys.argv[4]), sys.argv[5]
if any(k in title for k in ("134126", "120204", "184618", "184916")): sys.exit("refusing Peter's part")
sw = w.dynamic.Dispatch(pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
def val(x): return x() if isinstance(x, types.MethodType) else x
doc = None; d = sw.GetFirstDocument
while d is not None:
    if d.GetTitle.lower().startswith(title.lower()): doc = d
    d = d.GetNext
if doc is None: sys.exit("doc not found " + title)
doc._FlagAsMethod("GetBodies2")
M = 1 / 0.0254
bodies = list(doc.GetBodies2(0, True))
B = [(b.Name, [v * M for v in val(b.GetBodyBox)]) for b in bodies]
g = json.load(open(genj))[tag]
R = {"title": doc.GetTitle, "n_bodies": len(B), "excel_pieces": g["pieces_C6_P6"],
     "excel_cutlist_rows": len(g["cl_cuts"]) + len(g["cl_panels"])}
R["count_ok"] = R["n_bodies"] == R["excel_pieces"] == R["excel_cutlist_rows"]
lo = [min(b[1][i] for b in B) for i in range(3)]; hi = [max(b[1][i + 3] for b in B) for i in range(3)]
XYZ = [round(hi[i] - lo[i], 4) for i in range(3)]
od = [float(v) for v in g["OD"]]  # L, W, H
R["bbox_XYZ"] = XYZ; R["OD_LWH"] = od; R["bbox_min"] = [round(v, 4) for v in lo]
R["bbox_ok"] = abs(XYZ[1] - od[2]) < 1e-3 and sorted([round(XYZ[0], 3), round(XYZ[2], 3)]) == sorted([round(od[0], 3), round(od[1], 3)])
def fam(n):
    s = n.lower()
    for k in ("runner", "skid", "stringer", "deck", "lid cleat", "lid cross", "lid osb", "lid ply", "lid"):
        if s.startswith(k): return k
    m = re.match(r"(side [lr]|end front|end back) (vert|rail|wall)", s)
    if m: return m.group(2)
    m = re.match(r"(side wall|end wall)", s)
    if m: return "wall"
    return "other:" + n
fams = collections.Counter(fam(n) for n, _ in B)
R["families"] = dict(fams)
base = [(n, bb) for n, bb in B if fam(n) in ("skid", "stringer", "deck")]
walls = [(n, bb) for n, bb in B if fam(n) in ("vert", "rail", "wall")]
lid = [(n, bb) for n, bb in B if n.lower().startswith("lid")]
skid_bot = min(bb[1] for n, bb in base if n.lower().startswith("skid")) if base else None
base_top = max(bb[4] for _, bb in base) if base else None
wall_bot = min(bb[1] for _, bb in walls) if walls else None
lid_top = max(bb[4] for _, bb in lid) if lid else None
lid_bot = min(bb[1] for _, bb in lid) if lid else None
R.update({"skid_bottom_Y": skid_bot, "base_top_Y": base_top, "wall_bottom_Y": wall_bot, "lid_bottom_Y": lid_bot, "lid_top_Y": lid_top})
run = [(n, bb) for n, bb in B if fam(n) == "runner"]
R["runners"] = len(run)
R["runner_top_Y"] = max((bb[4] for _, bb in run), default=None)
R["runners_ok"] = (not run) or (abs(min(bb[1] for _, bb in run) - lo[1]) < 1e-3 and abs(R["runner_top_Y"] - lo[1] - 0.75) < 1e-3
                                and skid_bot is not None and abs(skid_bot - R["runner_top_Y"]) < 1e-3)
floor = R["runner_top_Y"] if run else lo[1]
R["upright_ok"] = (skid_bot is not None and abs(skid_bot - floor) < 1e-3 and lid_top is not None and abs(lid_top - hi[1]) < 1e-3
                   and wall_bot is not None and wall_bot >= skid_bot + 1.0 and base_top <= lid_bot + 1e-3)
# floating: bbox must touch (gap <= 0.002 in) at least one other body
def touch(a, b, tol=2e-3):
    return all(min(a[k + 3], b[k + 3]) - max(a[k], b[k]) > -tol for k in range(3))
R["floating"] = [n for i, (n, bb) in enumerate(B) if not any(touch(bb, B[j][1]) for j in range(len(B)) if j != i)]
# rule 1 spans: per wall panel, framing members whose box overlaps the panel face
def gaps(intervals, a, b):
    iv = sorted(intervals); cur = a; worst = 0.0
    for s, e in iv:
        if s > cur: worst = max(worst, s - cur)
        cur = max(cur, e)
    return round(max(worst, b - cur), 4)
spans = {}
panels = [(n, bb) for n, bb in B if fam(n) in ("wall", "lid osb", "lid ply", "lid") and min(bb[3]-bb[0], bb[4]-bb[1], bb[5]-bb[2]) < 0.8]
frame = [(n, bb) for n, bb in B if fam(n) in ("vert", "rail", "lid cleat", "lid cross")]
for pn, pb in panels:
    dims = [pb[3] - pb[0], pb[4] - pb[1], pb[5] - pb[2]]
    nrm = dims.index(min(dims)); ax = [k for k in range(3) if k != nrm]
    mem = []
    for fn, fb in frame:
        # member adjacent to panel face (within 4 in along normal) and inside its extent
        near = min(abs(fb[nrm] - pb[nrm + 3]), abs(fb[nrm + 3] - pb[nrm]), abs(fb[nrm] - pb[nrm]), abs(fb[nrm+3]-pb[nrm+3])) < 4.0
        inside = all(fb[k + 3] > pb[k] - 1e-3 and fb[k] < pb[k + 3] + 1e-3 for k in ax)
        if near and inside: mem.append(fb)
    res = {}
    for k in ax:
        other = [j for j in ax if j != k][0]
        # members running along 'other' axis that span most of the panel split the panel along k
        iv = [(fb[k], fb[k + 3]) for fb in mem if (fb[other + 3] - fb[other]) > (fb[k + 3] - fb[k])]
        res["XYZ"[k]] = gaps(iv, pb[k], pb[k + 3])
    spans[pn] = {"members": len(mem), "max_clear_gap": res}
R["spans"] = spans
R["span_max_input"] = span
worst = max((v for s in spans.values() for v in s["max_clear_gap"].values()), default=None)
R["worst_clear_gap"] = worst
R["rule1_ok"] = worst is not None and worst <= span + 1e-3
R["bom"] = g["lumber_bom"]; R["panel_bom"] = g["panel_bom"]
json.dump(R, open(outj, "w"), indent=1, default=str)
print(json.dumps({k: v for k, v in R.items() if k not in ("bom", "panel_bom", "spans")}, default=str))
for k, v in spans.items(): print("  SPAN", k, v)
