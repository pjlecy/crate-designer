#!/usr/bin/env bash
set -euo pipefail
ROOT=$(cd "$(dirname "$0")/../.." && pwd); T="$ROOT/tools/rev_ai"; W=$(mktemp -d)
mkdir -p "$W/wb" && (cd "$W/wb" && unzip -q "$ROOT/Lumber_Efficiency_Designer_Calculator_RevAH.xlsm")
cd "$T" && export REVAI_WORK="$W" REVAI_ROOT="$ROOT"
python3 extract.py && python3 transform.py && python3 build.py "$W/vbaProject_new.bin"
python3 - <<PY
import zipfile, os
W=os.environ['REVAI_WORK']; R=os.environ['REVAI_ROOT']
zi=zipfile.ZipFile(R+'/Lumber_Efficiency_Designer_Calculator_RevAH.xlsm')
zo=zipfile.ZipFile(R+'/Lumber_Efficiency_Designer_Calculator_RevAI.xlsm','w',zipfile.ZIP_DEFLATED)
for it in zi.infolist():
    d=zi.read(it.filename)
    if it.filename=='xl/vbaProject.bin': d=open(W+'/vbaProject_new.bin','rb').read()
    elif it.filename.endswith('.xml') and b'Rev AH' in d: d=d.replace(b'Rev AH',b'Rev AI')
    zo.writestr(it,d)
zo.close(); print('wrote Lumber_Efficiency_Designer_Calculator_RevAI.xlsm')
PY
