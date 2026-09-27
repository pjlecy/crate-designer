"""Run sw_e2e cases one at a time in the running SolidWorks: before each case stop if SW is gone or any document
not built by these tests is open; after each case close only my part.
usage: e2e_batch.py "<tag> L W H [opt=val ...]" ..."""
import sys, os, json, subprocess, time, pythoncom, win32com.client as w
PY = sys.executable; HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(os.environ["TEMP"], os.environ.get("SW_E2E_DIR", "revab_sw"))
def sw_docs():
    try:
        sw = w.dynamic.Dispatch(pythoncom.GetActiveObject("SldWorks.Application").QueryInterface(pythoncom.IID_IDispatch))
    except Exception as e:
        return None
    out = []; d = sw.GetFirstDocument
    while d is not None: out.append((d.GetTitle, d.GetPathName)); d = d.GetNext
    return out
def alive():
    return "sldworks.exe" in subprocess.run(["tasklist", "/FI", "IMAGENAME eq sldworks.exe"], capture_output=True, text=True).stdout.lower()
for spec in sys.argv[1:]:
    a = spec.split(); tag = a[0]
    docs = sw_docs()
    if docs is None or not alive(): print("STOP: SolidWorks not running before", tag, flush=True); sys.exit(3)
    foreign = [d for d in docs if "revab_sw" not in (d[1] or "").lower()]
    if foreign: print("STOP: user document open:", foreign, flush=True); sys.exit(4)
    mine = [d for d in docs if "revab_sw" in (d[1] or "").lower()]
    if mine: print("note: my leftover docs open", mine, flush=True)
    print("=== CASE", spec, flush=True)
    p = subprocess.run([PY, "-u", os.path.join(HERE, "run_case.py")] + a, capture_output=True, text=True, encoding="utf-8", errors="replace")
    print(p.stdout[-9000:]); print(p.stderr[-2000:])
    time.sleep(2)
    if not alive(): print("STOP: SolidWorks crashed during", tag, flush=True); sys.exit(5)
    title = next((l.split(" ", 1)[1].strip() for l in p.stdout.splitlines() if l.startswith("TITLE ")), None)
    if title:
        td = os.path.join(OUT, tag)
        v = subprocess.run([PY, "-u", os.path.join(HERE, "verify_revab.py"), title, os.path.join(td, "gen.json"), tag, os.path.join(td, "verify_ab.json")],
                           capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(v.stdout[-4000:]); print(v.stderr[-1500:])
        if os.environ.get("SW_E2E_WINSHOT"):  # SolidWorks main window only
            sh = subprocess.run([PY, "-u", os.path.join(HERE, "shot_sw.py"), os.path.join(OUT, "shots", os.environ["SW_E2E_WINSHOT"] + tag + "_window.png")],
                                capture_output=True, text=True, encoding="utf-8", errors="replace")
            print(sh.stdout[-500:], sh.stderr[-500:])
        c = subprocess.run([PY, "-u", os.path.join(HERE, "close_my.py"), title], capture_output=True, text=True, encoding="utf-8", errors="replace")
        print(c.stdout[-1500:])
    if not alive(): print("STOP: SolidWorks gone after", tag, flush=True); sys.exit(5)
print("BATCH DONE")
