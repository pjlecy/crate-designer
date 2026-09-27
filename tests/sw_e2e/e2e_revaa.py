"""RevAA/RevAB SW e2e: temp copy in its own folder, own DispatchEx Excel, Generate, ExportToSolidWorksEx (silent)
into <td>\\Exports (NOT the repo Exports). Records OD, pieces, T10, BOM rows, cut list; finds the new SW doc.
usage: e2e_revaa.py <workbook> <tag> L W H [opt=val ...]"""
import win32com.client as w, shutil, os, sys, tempfile, time, json, pythoncom
wbsrc, tag, L, W, H = sys.argv[1], sys.argv[2], *map(float, sys.argv[3:6])
opts = dict(a.split("=", 1) for a in sys.argv[6:])
td = os.path.join(tempfile.gettempdir(), os.environ.get("SW_E2E_DIR", "revab_sw"), tag)
os.makedirs(td, exist_ok=True)
for sub in ("Exports", "sw_macros"): os.makedirs(os.path.join(td, sub), exist_ok=True)
wbp = os.path.join(td, "Crate_%s.xlsm" % tag); shutil.copy2(wbsrc, wbp)
def getsw():
    return w.dynamic.Dispatch(pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
def titles():
    sw = getsw(); out = []; d = sw.GetFirstDocument
    while d is not None: out.append((d.GetTitle, d.GetPathName)); d = d.GetNext
    return out
before = {t for t, _ in titles()}
xl = w.DispatchEx("Excel.Application"); xl.Visible = False; xl.DisplayAlerts = False; xl.AutomationSecurity = 1
r = {"tag": tag, "size": [L, W, H], "opts": opts}
try:
    wb = xl.Workbooks.Open(wbp); d = wb.Worksheets("Designer Calculator"); cl = wb.Worksheets("Cut List")
    for k in ["opt_Skid","opt_StrProf","opt_StrOrient","opt_Deck","opt_WallFrame","opt_LidCleat","opt_ForkEntry","opt_Runners"]:
        try: wb.Names(k).RefersToRange.MergeArea.ClearContents()
        except Exception: pass
    for k, v in opts.items():
        # cell_<addr>=value types into a Designer cell (events on), e.g. cell_J4=4x4 for the Rev AD panel dropdowns
        if k.startswith("cell_"): d.Range(k[5:]).Value = v
        else: wb.Names(k).RefersToRange.MergeArea.Cells(1, 1).Value = v
    r["option_cells"] = {a: d.Range(a).Text for a in ("J4", "J5", "AF64", "AF66", "AF68")}
    print("option cells after picks", r["option_cells"], flush=True)
    d.Range("K2").Value = L; d.Range("M2").Value = W; d.Range("K3").Value = H; d.Range("M3").Value = 0
    xl.Run("'" + wb.Name + "'!GenerateCrate", True); xl.CalculateFull()
    r["OD"] = [d.Range(a).Value for a in ("Q10", "R10", "S10")]
    r["P10"] = d.Range("P10").Text
    def n(v):
        try: return float(v)
        except Exception: return 0.0
    r["pieces_C6_P6"] = int(n(d.Range("C6").Value) + n(d.Range("P6").Value))
    r["price_C7"] = float(d.Range("C7").Value or 0)
    r["T10"] = str(d.Range("T10").Value or ""); r["J9"] = d.Range("J9").Text
    r["rule_results"] = {a: d.Range(a).Text for a in ("AH95", "AH96", "AH97", "AJ95", "AJ96", "AJ97")}
    bom = []
    for rr in range(13, 60):
        desc = d.Cells(rr, 2).Text
        if desc: bom.append([desc, d.Cells(rr, 3).Text, d.Cells(rr, 4).Text, d.Cells(rr, 5).Text])
    r["lumber_bom"] = bom
    pb = []
    for rr in range(13, 40):
        desc = d.Cells(rr, 15).Text
        if desc: pb.append([desc, d.Cells(rr, 16).Text, d.Cells(rr, 17).Text, d.Cells(rr, 18).Text, d.Cells(rr, 19).Text])
    r["panel_bom"] = pb
    cuts = []; rr = 6
    while rr < 3000:
        ty = cl.Cells(rr, 1).Text
        if ty == "" and cl.Cells(rr + 1, 1).Text == "": break
        if ty.startswith("CUT") or ty.startswith("EXCEED"): cuts.append([ty, cl.Cells(rr, 3).Text, cl.Cells(rr, 4).Text, cl.Cells(rr, 5).Value])
        rr += 1
    pc = []; rr = 5
    while rr < 3000:
        ty = cl.Cells(rr, 10).Text
        if ty == "" and cl.Cells(rr + 1, 10).Text == "": break
        if ty == "CUT": pc.append([cl.Cells(rr, 12).Text, cl.Cells(rr, 13).Text, cl.Cells(rr, 14).Value, cl.Cells(rr, 15).Value])
        rr += 1
    r["cl_cuts"] = cuts; r["cl_panels"] = pc
    print(tag, "OD", r["OD"], "pieces", r["pieces_C6_P6"], "cutlist", len(cuts) + len(pc), flush=True)
    print("T10:", r["T10"][:400], flush=True)
    t0 = time.time()
    if os.environ.get("NOEXPORT") != "1":
        xl.Run("'" + wb.Name + "'!ExportToSolidWorksEx", True)
    r["export_s"] = round(time.time() - t0, 1); r["P8"] = d.Range("P8").Text
    swx = wb.Worksheets("SW Export"); last = swx.Cells(swx.Rows.Count, 1).End(-4162).Row
    r["sw_export"] = [[swx.Cells(i, k).Value for k in range(1, 18)] for i in range(1, last + 1)]
    open(os.path.join(td, "export_csv_path.txt"), "w").write(os.path.join(td, "gen.json"))
    print("export %.1fs P8=%r" % (r["export_s"], r["P8"]), flush=True)
    wb.Close(False)
finally:
    xl.Quit()
new = [(t, p) for t, p in titles() if t not in before]
r["new_docs"] = new
print("new SW docs:", new)
json.dump({tag: r}, open(os.path.join(td, "gen.json"), "w"), indent=1, default=str)
