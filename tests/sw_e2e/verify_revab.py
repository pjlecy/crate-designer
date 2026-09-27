"""Rev AB / AC read-only checks on one of MY new SW parts: runners (count, on the floor, skids on top, clear of 4-way
fork openings, positions match the SW Export), 1/4 in lengths of every square-cut body, Rev AC wall joinery
(rails full length, verticals between the rails).
usage: verify_revab.py <doc title> <gen.json> <tag> <out json>"""
import sys, types, json, pythoncom, win32com.client as w
title, genj, tag, outj = sys.argv[1:5]
sw = w.dynamic.Dispatch(pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
def val(x): return x() if isinstance(x, types.MethodType) else x
doc = None; d = sw.GetFirstDocument
while d is not None:
    if d.GetTitle.lower().startswith(title.lower()) and "revab_sw" in d.GetPathName.lower(): doc = d
    d = d.GetNext
if doc is None: sys.exit("doc not found / not mine " + title)
doc._FlagAsMethod("GetBodies2")
M = 1 / 0.0254
B = [(b.Name, [v * M for v in val(b.GetBodyBox)]) for b in doc.GetBodies2(0, True)]
g = json.load(open(genj))[tag]
rows = g["sw_export"]; hdr = rows[0]; ix = {h: i for i, h in enumerate(hdr)}
data = [dict(zip(hdr, r)) for r in rows[1:]]
od = [float(v) for v in g["OD"]]
lo = [min(b[1][i] for b in B) for i in range(3)]; hi = [max(b[1][i + 3] for b in B) for i in range(3)]
ext = [hi[i] - lo[i] for i in range(3)]
wax = min((0, 2), key=lambda k: abs(ext[k] - od[1]))  # horizontal axis along the crate width
R = {"title": doc.GetTitle}
run_rows = [r for r in data if r["Group"] == "Runner"]
notch = [r for r in data if r["Group"] == "Notch"]
run_b = [(n, bb) for n, bb in B if n.lower().startswith("runner")]
R["runner_rows"] = len(run_rows); R["runner_bodies"] = len(run_b)
ok = len(run_rows) == len(run_b)
if run_b:
    skid_bot = min(bb[1] for n, bb in B if n.lower().startswith("skid"))
    ok &= all(abs(bb[1] - lo[1]) < 1e-3 and abs(bb[4] - lo[1] - 0.75) < 1e-3 for _, bb in run_b)
    ok &= abs(skid_bot - lo[1] - 0.75) < 1e-3
    ok &= all(abs(bb[wax + 3] - bb[wax] - 3.5) < 1e-3 for _, bb in run_b)
    sw_c = sorted(round((bb[wax] + bb[wax + 3]) / 2 - lo[wax], 3) for _, bb in run_b)
    ex_c = sorted(round(float(r["Y1"]), 3) for r in run_rows)
    ex_cm = sorted(round(od[1] - y, 3) for y in ex_c)
    R["runner_centres_sw"] = sw_c; R["runner_centres_export"] = ex_c
    ok &= sw_c == ex_c or sw_c == ex_cm
    R["runner_skid_contact"] = abs(skid_bot - lo[1] - 0.75) < 1e-3
spans = sorted({(min(float(n["Y1"]), float(n["Y2"])), max(float(n["Y1"]), float(n["Y2"]))) for n in notch})
clash = [(float(r["Y1"]), a, b) for r in run_rows for a, b in spans if float(r["Y1"]) + 1.75 > a + 1e-6 and float(r["Y1"]) - 1.75 < b - 1e-6]
R["fork_spans"] = spans; R["runner_opening_clash"] = clash
R["runners_ok"] = bool(ok) and not clash if run_rows else (not run_b)
def q(v): return abs(v * 4 - round(v * 4)) < 2e-3
bad = []
for n, bb in B:
    if "diag" in n.lower(): continue
    dims = sorted(bb[i + 3] - bb[i] for i in range(3))
    chk = dims[1:] if min(dims) < 0.8 else dims[2:]   # panels: both sheet sizes; lumber: length
    if not all(q(v) for v in chk): bad.append((n, [round(v, 4) for v in dims]))
R["quarter_inch_bad"] = bad[:12]; R["quarter_inch_ok"] = not bad
# Rev AC joinery (Peter's reference crate): in every wall the rails (top, bottom and mid) run the full frame length and
# every vertical fills exactly one gap between rail bands (verticals butt between the rails, never cross one).
lax = 2 if wax == 0 else 0
def bands(rs):
    out = []
    for a, b in sorted(rs):
        if out and a <= out[-1][1] + 1e-3: out[-1][1] = max(out[-1][1], b)
        else: out.append([a, b])
    return out
jp = []; walls = {}
for n, bb in B:
    t = n.split()
    if len(t) >= 3 and t[0] in ("Side", "End") and t[2] in ("rail", "vert"):
        walls.setdefault((t[0], t[1]), {"rail": [], "vert": []})[t[2]].append((n, bb))
for (kind, side), d in sorted(walls.items()):
    run = lax if kind == "Side" else wax
    if not d["rail"] or not d["vert"]: jp.append(f"{kind} {side}: rails {len(d['rail'])} verts {len(d['vert'])}"); continue
    ext_r = [round(bb[run + 3] - bb[run], 3) for _, bb in d["rail"]]
    if len(set(ext_r)) != 1: jp.append(f"{kind} {side} rails not all full length {sorted(set(ext_r))}")
    lo_r = min(bb[run] for _, bb in d["rail"]); hi_r = max(bb[run + 3] for _, bb in d["rail"])
    bd = bands([(bb[1], bb[4]) for _, bb in d["rail"]])
    gaps = {(round(bd[i][1], 3), round(bd[i + 1][0], 3)) for i in range(len(bd) - 1)}
    for n, bb in d["vert"]:
        if (round(bb[1], 3), round(bb[4], 3)) not in gaps: jp.append(f"{n} y {bb[1]:.3f}-{bb[4]:.3f} not between rails")
        if bb[run] < lo_r - 1e-3 or bb[run + 3] > hi_r + 1e-3: jp.append(f"{n} outside the rail length")
    R.setdefault("joinery_walls", {})[f"{kind} {side}"] = {"rails": len(d["rail"]), "verts": len(d["vert"]), "rail_len": ext_r[0], "rail_bands": len(bd)}
R["joinery_problems"] = jp[:12]; R["joinery_ok"] = not jp and len(walls) == 4
R["n_bodies"] = len(B)
json.dump(R, open(outj, "w"), indent=1)
print(json.dumps(R))
