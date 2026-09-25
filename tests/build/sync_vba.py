"""The master VBA source is the repo-root vba/ folder. tests/build/vba/ is a generated, gitignored export
of whatever is inside the workbook, used only to diff the workbook against the master.

  python sync_vba.py check <xlsm>   export the workbook's modules to tests/build/vba and diff vs vba/
  python sync_vba.py push  <xlsm>   write every vba/ module into the workbook (backup first, save on success)
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from xl_safe import ROOT, edit_workbook, export_modules, open_readonly, set_module_code  # noqa: E402

MASTER = ROOT / "vba"
GENERATED = HERE / "vba"


def _norm(text: str) -> list[str]:
    lines = [ln.rstrip().lower() for ln in text.replace("\r\n", "\n").split("\n") if not ln.startswith("Attribute VB_")]
    while lines and not lines[0]:
        lines.pop(0)
    while lines and not lines[-1]:
        lines.pop()
    return lines


def diff_against_master(export_dir: Path) -> list[str]:
    """Modules whose code differs from vba/ (the VBE re-cases identifiers, so compare case-insensitively)."""
    bad = []
    for m in sorted(MASTER.iterdir()):
        if m.suffix.lower() not in (".bas", ".cls"):
            continue
        got = export_dir / m.name
        if not got.exists():
            bad.append(f"{m.name}: not in workbook")
        elif _norm(m.read_text(encoding="utf-8")) != _norm(got.read_text(encoding="utf-8")):
            bad.append(f"{m.name}: differs")
    return bad


def check(xlsm: str) -> list[str]:
    # Files are overwritten in place (never deleted); only modules present in vba/ are compared.
    with open_readonly(xlsm, need_vbom=True) as (xl, wb):
        export_modules(wb, GENERATED)
    return diff_against_master(GENERATED)


def push(xlsm: str) -> None:
    with edit_workbook(xlsm, need_vbom=True, tag="pre-vba-push") as (xl, wb):
        for m in sorted(MASTER.iterdir()):
            if m.suffix.lower() in (".bas", ".cls"):
                set_module_code(wb, m.stem, m.read_text(encoding="utf-8"))


def main() -> None:
    cmd, xlsm = sys.argv[1], sys.argv[2]
    if cmd == "push":
        push(xlsm)
    bad = check(xlsm)
    print("VBA matches vba/ master" if not bad else "VBA differs from vba/ master: " + "; ".join(bad))
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
