"""Orchestrate one case: e2e build (unless title given), verify, shots, close MY doc only.
usage: run_case.py <tag> L W H [opt=val ...] [--title=<existing my title>]"""
import sys, os, json, subprocess, pythoncom, win32com.client as w
PY = sys.executable; HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", ".."))
WB = os.environ.get("SW_E2E_WB", os.path.join(ROOT, "Lumber_Efficiency_Designer_Calculator_RevAB.xlsm"))
DIRN = os.environ.get("SW_E2E_DIR", "revab_sw")
args = [a for a in sys.argv[1:] if not a.startswith("--title=")]
given = [a.split("=", 1)[1] for a in sys.argv[1:] if a.startswith("--title=")]
OUT = os.path.join(os.environ.get("TEMP", "."), DIRN); os.makedirs(OUT, exist_ok=True)
tag = args[0]; td = os.path.join(OUT, tag)
env = dict(os.environ, PYTHONIOENCODING="utf-8", SW_E2E_DIR=DIRN)
def run(cmd, extra=None):
    e = dict(env, **(extra or {}))
    p = subprocess.run(cmd, capture_output=True, text=True, env=e, encoding="utf-8", errors="replace")
    print(p.stdout[-6000:]); print(p.stderr[-3000:]) if p.returncode else None
    return p.returncode
if given:
    run([PY, "-u", os.path.join(HERE, "e2e_revaa.py"), WB] + args, {"NOEXPORT": "1"}); title = given[0]
else:
    run([PY, "-u", os.path.join(HERE, "e2e_revaa.py"), WB] + args)
    g = json.load(open(os.path.join(td, "gen.json")))[tag]
    new = [t for t, p in g["new_docs"] if DIRN in p.lower()]
    if len(new) != 1: sys.exit("expected one new doc, got %r" % g["new_docs"])
    title = new[0]
if any(k in title for k in ("134126", "120204", "184618", "184916")): sys.exit("refusing Peter's part")
print("TITLE", title, flush=True)
run([PY, "-u", os.path.join(HERE, "verify_revaa.py"), title, os.path.join(td, "gen.json"), tag, "24", os.path.join(td, "verify.json")])
run([PY, "-u", os.path.join(HERE, "sw_verify_u.py"), title, "none.json", os.path.join(td, "gen.json"), tag, "none.png", os.path.join(td, "verify_cl.json")])
os.makedirs(os.path.join(OUT, "shots"), exist_ok=True)
run([PY, "-u", os.path.join(HERE, "sw_upright_check.py"), title, os.path.join(OUT, "shots", os.environ.get("SW_E2E_SHOT", "RevAB_sw_") + tag)])
run([PY, "-u", os.path.join(HERE, "sw_colors.py"), title, os.path.join(td, "export_csv_path.txt"), os.path.join(td, "colors.json")])
