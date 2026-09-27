"""Verify a pack-6 part in the running SolidWorks: bodies/bbox vs previous run, SW intersect over touching pairs,
names, folders, weldment cut list vs the Excel Cut List grouping. Saves the iso PNG. Usage:
sw_verify_v2.py <doc title> <prev bodies.json> <gen json> <gen key> <iso png> <out json>"""
import sys, types, itertools, os, json, re, collections, pythoncom, win32com.client as w
from win32com.client import VARIANT
sw = w.dynamic.Dispatch(pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
def FM(o, *n): o._FlagAsMethod(*n); return o
def val(x): return x() if isinstance(x, types.MethodType) else x
title, prevj, genj, gkey, png, outj = sys.argv[1:7]
doc = None; d = sw.GetFirstDocument
while d is not None:
    if d.GetTitle.lower() == title.lower() or d.GetTitle.lower().startswith(title.lower() + "."): doc = d
    d = d.GetNext
if doc is None: sys.exit("doc not found " + title)
FM(doc, "GetBodies2", "SaveAs3", "ShowNamedView2", "ViewZoomtofit2")
M = 1/0.0254
R = {}
bodies = list(doc.GetBodies2(0, True))
boxes = [[v*M for v in val(b.GetBodyBox)] for b in bodies]
names = [b.Name for b in bodies]
R["n_bodies"] = len(bodies)
lo = [min(b[i] for b in boxes) for i in range(3)]; hi = [max(b[i+3] for b in boxes) for i in range(3)]
R["bbox_XYZ"] = [round(hi[i]-lo[i], 4) for i in range(3)]
prev = json.load(open(prevj)) if os.path.exists(prevj) else []
used = set(); unmatched = 0
for o in prev:
    m = next((k for k, c in enumerate(boxes) if k not in used and all(abs(c[i]-o["bb"][i]) < 2e-4 for i in range(6))), None)
    if m is None: unmatched += 1
    else: used.add(m)
R["prev_n"] = len(prev); R["bb_identical_to_prev"] = (unmatched == 0 and len(prev) == len(boxes)); R["bb_unmatched"] = unmatched
# interference
touch = [(i, j) for i, j in itertools.combinations(range(len(bodies)), 2)
         if all(min(boxes[i][k+3], boxes[j][k+3]) - max(boxes[i][k], boxes[j][k]) > -1e-4 for k in range(3))]
hits = []; errs = 0
for i, j in touch:
    a = val(bodies[i].Copy); t = val(bodies[j].Copy); FM(a, "Operations2")
    try: res = a.Operations2(15901, t, VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0))
    except Exception: errs += 1; continue
    for r in (res or []):
        if r is None: continue
        FM(r, "GetMassProperties"); v = r.GetMassProperties(1.0)[3]*M**3
        if v > 1e-6: hits.append((names[i], names[j], round(v, 6)))
R["n_touch"] = len(touch); R["hits"] = hits; R["api_errs"] = errs
# names
bad = [n for n in names if re.search(r"imported|body-move|^body\d|boss-extrude", n, re.I)]
R["bad_names"] = bad; R["dup_names"] = [n for n, c in collections.Counter(names).items() if c > 1]
R["names_sample"] = names[:4] + names[-3:]
# tree: folders and cut list
def exp_folder(n):
    s = n.lower()
    if s.startswith(("skid", "stringer", "deck")): return "Base"
    if s.startswith("side"): return "Side walls"
    if s.startswith("end"): return "End walls"
    if s.startswith("lid"): return "Lid"
    if s.startswith("runner"): return "Runners"  # Rev AB 1x4 runners
    return "Other"
folders = collections.OrderedDict(); cur = None; stack = []; wf = False; cutfeat = None
f = val(doc.FirstFeature)
while f is not None:
    tn = val(f.GetTypeName2); nm = f.Name
    if tn == "WeldmentFeature": wf = True
    if tn == "SolidBodyFolder": cutfeat = f
    if tn == "FtrFolder":
        if nm.endswith("___EndTag___"): cur = None
        else: cur = nm; folders[cur] = []
    elif tn == "BaseBody" and cur is not None: folders[cur].append(nm)
    elif tn == "BaseBody": folders.setdefault("(none)", []).append(nm)
    f = val(f.GetNextFeature)
R["weldment_feature"] = wf
R["folders"] = {k: len(v) for k, v in folders.items()}
R["folder_misplaced"] = [(n, k) for k, v in folders.items() for n in v if exp_folder(n) != k]
# expected grouping from Excel Cut List (RevU: any profile)
g = json.load(open(genj))[gkey]
PROF = {"1x4": (0.75, 3.5), "2x4": (1.5, 3.5), "2x6": (1.5, 5.5), "2x8": (1.5, 7.25), "4x4": (3.5, 3.5), "4x6": (3.5, 5.5), "6x6": (5.5, 5.5)}
PT = {0.4375: "OSB 7/16", 0.5: "PLY 1/2", 0.75: "PLY 3/4"}
def r4(x): return round(float(x), 4)
def nprof(s):
    s = s.lower().replace(" ", "")
    for k in PROF:
        if s.startswith(k): return k
    return s
exp = collections.Counter()
for c in g["cl_cuts"]:
    if c[0].startswith("CUT") or c[0].startswith("EXCEED"): exp[(nprof(c[1]), r4(c[3]))] += 1
for p in g["cl_panels"]: exp[("panel",) + tuple(sorted((r4(p[2]), r4(p[3]))))] += 1
def key_of(bb):
    dims = sorted([bb[3]-bb[0], bb[4]-bb[1], bb[5]-bb[2]])
    if abs(dims[0]-0.75) < 1e-3 and abs(dims[1]-3.5) < 1e-3: return ("1x4", r4(dims[2]))  # Rev AB runner, not a 3/4 ply panel
    for t in PT:
        if abs(dims[0]-t) < 1e-3: return ("panel", r4(dims[1]), r4(dims[2]))
    for k, (a, b) in PROF.items():
        if abs(dims[0]-a) < 1e-3 and abs(dims[1]-b) < 1e-3: return (k, r4(dims[2]))
    # 6x6 / 4x4 skids shorter than their section are not expected; fall through
    return ("other%.3fx%.3f" % (dims[0], dims[1]), r4(dims[2]))
def mat_of(bb):
    dims = sorted([bb[3]-bb[0], bb[4]-bb[1], bb[5]-bb[2]])
    if abs(dims[0]-0.75) < 1e-3 and abs(dims[1]-3.5) < 1e-3: return "1x4"
    for t, m in PT.items():
        if abs(dims[0]-t) < 1e-3: return m
    return key_of(bb)[0]
items = []
BR = lambda v, t: VARIANT(pythoncom.VT_BYREF | t, v)
if cutfeat is not None:
    sf = val(cutfeat.GetFirstSubFeature)
    while sf is not None:
        if val(sf.GetTypeName2) == "CutListFolder":
            ibf = val(sf.GetSpecificFeature2)
            bl = val(ibf.GetBodies) or []
            bbs = [[v*M for v in val(b.GetBodyBox)] for b in bl]
            keys = collections.Counter(key_of(x) for x in bbs)
            mats = set(mat_of(x) for x in bbs)
            cpm = val(sf.CustomPropertyManager); FM(cpm, "Get6")
            props = {}
            for pn in (val(cpm.GetNames) or []):
                a, b = BR("", pythoncom.VT_BSTR), BR("", pythoncom.VT_BSTR)
                cpm.Get6(pn, False, a, b, BR(False, pythoncom.VT_BOOL), BR(False, pythoncom.VT_BOOL))
                props[pn] = b.value
            items.append({"name": sf.Name, "count": val(ibf.GetBodyCount), "keys": {str(k): v for k, v in keys.items()},
                          "props": props, "mixed": len(keys) > 1, "key": list(keys)[0] if len(keys) == 1 else None,
                          "mat": list(mats)[0] if len(mats) == 1 else None})
        sf = val(sf.GetNextSubFeature)
R["cut_items"] = items
got = collections.Counter({tuple(it["key"]): it["count"] for it in items if it["key"] is not None})
R["n_items"] = len(items); R["n_expected_groups"] = len(exp); R["excel_pieces"] = sum(exp.values())
R["cutlist_match"] = (got == exp) and not any(it["mixed"] for it in items) and len(got) == len(items)
R["cutlist_diff"] = {"sw_only": {str(k): v for k, v in (got - exp).items()}, "excel_only": {str(k): v for k, v in (exp - got).items()}}
R["qty_prop_ok"] = all(str(it["props"].get("QUANTITY", "")) == str(it["count"]) for it in items)
R["desc_material_exact"] = all(it["props"].get("Description") == it["mat"] for it in items)
R["desc_values"] = sorted(set(str(it["props"].get("Description")) for it in items))
R["length_ok"] = all(it["props"].get("LENGTH") for it in items)
R["total_qty"] = sum(it["count"] for it in items)
odx = [float(v) for v in g["OD"]]  # Excel OD L, W, H
R["od_excel_LWH"] = odx
R["bbox_matches_od"] = all(abs(a-b) < 1e-3 for a, b in zip(R["bbox_XYZ"], (odx[1], odx[2], odx[0])))
doc.ShowNamedView2("*Isometric", 7); doc.ViewZoomtofit2()
R["png_err"] = None; R["png_ok"] = None  # no SaveAs on test parts
R["dirty"] = doc.GetSaveFlag
json.dump(R, open(outj, "w"), indent=1)
print(json.dumps({k: v for k, v in R.items() if k not in ("cut_items",)}, indent=None)[:3000])
for it in items: print("  ITEM", it["name"], it["count"], it["key"], {k: it["props"].get(k) for k in ("Description", "LENGTH", "PANEL SIZE", "QUANTITY")})
