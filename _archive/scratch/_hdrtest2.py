import shutil, sys, tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from xl_safe import excel_app

src = Path(sys.argv[1]).resolve()
tmp = Path(tempfile.mkdtemp()) / src.name
shutil.copy2(src, tmp)
with excel_app() as xl:
    wb = xl.Workbooks.Open(str(tmp), UpdateLinks=0)
    try:
        ps = wb.Worksheets("Cut List").PageSetup
        for s in ("&BJob T-77&B", "&BJob T-77", "Job T-77", "&B Job T-77 &B  Test", "&""Arial,Bold""Job T-77"):
            ps.LeftHeader = s
            print(repr(s), "->", repr(ps.LeftHeader))
    finally:
        wb.Close(False)
