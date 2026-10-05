"""Build Rev AG by copying Rev U and changing the revision name only.

openpyxl is not used. Every zip entry is copied, including xl/vbaProject.bin.
AppRev and the cached title strings change from Rev U to Rev AG. Formulas that
already say AppRev are left alone.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SRC = ROOT / "Lumber_Efficiency_Designer_Calculator_RevU.xlsm"
DST = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAG.xlsm"


def main() -> int:
    if not SRC.is_file():
        print("missing", SRC, file=sys.stderr)
        return 1
    tmp = DST.with_suffix(".xlsm.partial")
    replaced = 0
    with zipfile.ZipFile(SRC, "r") as zin, zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/workbook.xml" or info.filename.startswith("xl/worksheets/"):
                text = data.decode("utf-8")
                n = text.count("Rev U")
                if n:
                    text = text.replace("Rev U", "Rev AG")
                    data = text.encode("utf-8")
                    replaced += n
                    print(f"replaced {n} in {info.filename}")
            zout.writestr(info, data)
    if replaced != 8:
        print("expected 8 Rev U strings, got", replaced, file=sys.stderr)
        tmp.unlink(missing_ok=True)
        return 1
    with zipfile.ZipFile(SRC) as old, zipfile.ZipFile(tmp) as new:
        if old.read("xl/vbaProject.bin") != new.read("xl/vbaProject.bin"):
            print("vbaProject.bin changed", file=sys.stderr)
            tmp.unlink(missing_ok=True)
            return 1
        wb = new.read("xl/workbook.xml").decode("utf-8")
        if '<definedName name="AppRev">"Rev AG"</definedName>' not in wb:
            print("AppRev was not updated", file=sys.stderr)
            tmp.unlink(missing_ok=True)
            return 1
    tmp.replace(DST)
    print("wrote", DST.name)
    return 0


if __name__ == "__main__":
    sys.exit(main())
