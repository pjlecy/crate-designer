"""Ad-hoc read-only probe: run python probe.py <workbook> <python-snippet-file>.

The snippet gets ``xl``, ``wb`` and ``out`` (a list to append lines to).
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from xl_safe import open_readonly  # noqa: E402


def main() -> None:
    path, snippet = sys.argv[1], Path(sys.argv[2]).read_text(encoding="utf-8-sig")
    out: list[str] = []
    with open_readonly(path, need_vbom=False) as (xl, wb):
        exec(snippet, {"xl": xl, "wb": wb, "out": out})
    sys.stdout.reconfigure(encoding="utf-8")
    print("\n".join(str(x) for x in out))


if __name__ == "__main__":
    main()
