"""Read-only: colour per body in one of MY new SW parts vs the SW Export Color column (Rev AB).
usage: sw_colors.py <doc title> <file holding gen.json path> <out json>"""
import sys, json, types, collections, pythoncom, win32com.client as w
title, ptr, outj = sys.argv[1:4]
if any(k in title for k in ("134126", "120204", "184618", "184916")): sys.exit("refusing Peter's part")
genj = open(ptr).read().strip(); g = list(json.load(open(genj)).values())[0]
rows = g.get("sw_export") or []
hdr = rows[0] if rows else []
ci = hdr.index("Color") if "Color" in hdr else None
want = collections.Counter(str(r[ci]) for r in rows[1:] if ci is not None and r[1] != "Notch" and r[ci])
sw = w.dynamic.Dispatch(pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
doc = None; d = sw.GetFirstDocument
while d is not None:
    if d.GetTitle.lower().startswith(title.lower()): doc = d
    d = d.GetNext
if doc is None: sys.exit("doc not found " + title)
doc._FlagAsMethod("GetBodies2")
def val(x): return x() if isinstance(x, types.MethodType) else x
def rgb(v):
    try:
        v = list(v)
        return "%d;%d;%d" % tuple(round(x * 255) for x in v[:3]) if len(v) >= 3 and v[0] >= 0 else None
    except Exception:
        return None
got = collections.Counter(); per = collections.defaultdict(collections.Counter); none = []
for b in doc.GetBodies2(0, True):
    c = None
    try:
        c = rgb(val(b.MaterialPropertyValues2))
    except Exception:
        c = None
    if c is not None:
        got[c] += 1; per[b.Name.split(" ")[0].lower()][c] += 1
        continue
    try:
        faces = val(b.GetFaces)
        f = faces[0]
        c = rgb(f.MaterialPropertyValues)
        if c is None:
            ft = val(f.GetFeature)
            ft._FlagAsMethod("GetMaterialPropertyValues2")
            c = rgb(ft.GetMaterialPropertyValues2(1, None))
    except Exception as e:
        c = None
    if c is None: none.append(b.Name)
    got[c] += 1
    per[b.Name.split(" ")[0].lower()][c] += 1
R = {"title": doc.GetTitle, "want_colours": dict(want), "got_colours": {str(k): v for k, v in got.items()},
     "per_prefix": {k: {str(a): b for a, b in v.items()} for k, v in per.items()}, "uncoloured": none[:20]}
R["colours_ok"] = bool(want) and not none and dict(want) == {k: v for k, v in got.items()}
json.dump(R, open(outj, "w"), indent=1)
print(json.dumps({k: R[k] for k in ("colours_ok", "want_colours", "got_colours", "uncoloured")}))
