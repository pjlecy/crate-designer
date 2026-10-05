"""Build the Rev AH workbook from Rev AG without opening Excel.

openpyxl is not used. Every zip entry is copied, including xl/vbaProject.bin.
AppRev and the cached title strings change from Rev AG to Rev AH. The Designer
sheet gains a Drawing template input and a Create drawing Yes/No input.
Formulas that already say AppRev are left alone.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SRC = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAG.xlsm"
DST = ROOT / "Lumber_Efficiency_Designer_Calculator_RevAH.xlsm"

REV_FILES = (
    "xl/workbook.xml",
    "xl/worksheets/sheet1.xml",
    "xl/worksheets/sheet2.xml",
    "xl/worksheets/sheet4.xml",
    "xl/worksheets/sheet5.xml",
    "xl/worksheets/sheet6.xml",
)

NOTE_STYLE = 273  # appended cellXf; Rev AG cellXfs count is 273 (indexes 0..272)

HEADER = "DRAWING"
LABEL_TEMPLATE = "Drawing template"
LABEL_EXPORT = "Create drawing"
VALUE_TEMPLATE = "(use folder)"
VALUE_EXPORT = "Yes"
NOTE = (
    "Put one .drwdot or .slddrt in drawing_templates. "
    "(use folder) uses that file, or drawing_template.txt. "
    "(browse) opens a file dialog. Type a path to keep one. Save before Export."
)

NAMES = (
    '<definedName name="DrawingExport">\'Designer Calculator\'!$AF$85</definedName>',
    '<definedName name="DrawingTemplate">\'Designer Calculator\'!$AF$84</definedName>',
)

DV_TEMPLATE = (
    '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="0" '
    'promptTitle="Drawing template" '
    'prompt="(use folder) uses drawing_templates or drawing_template.txt. '
    "(browse) opens a file dialog on Export. You can also type a file name or path. "
    'Save the workbook before Export." '
    'sqref="AF84" xr:uid="{C0A7E001-0A84-4D01-9A11-000000000084}">'
    '<formula1>"(use folder),(browse)"</formula1></dataValidation>'
)
DV_EXPORT = (
    '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" '
    'errorTitle="Create drawing" error="Enter Yes or No." '
    'promptTitle="Create drawing" '
    'prompt="Yes creates a drawing after the part is saved, when a template is set. '
    'No skips the drawing. The part export still runs." '
    'sqref="AF85" xr:uid="{C0A7E001-0A85-4D01-9A11-000000000085}">'
    '<formula1>"Yes,No"</formula1></dataValidation>'
)

NEW_XF = (
    '<xf numFmtId="0" fontId="61" fillId="0" borderId="0" xfId="0" '
    'applyFont="1" applyAlignment="1" applyProtection="1">'
    '<alignment wrapText="1" vertical="center"/>'
    '<protection locked="1"/></xf>'
)


def _inline(style: int, ref: str, text: str) -> str:
    escaped = (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{escaped}</t></is></c>'


def _style_only(style: int, ref: str) -> str:
    return f'<c r="{ref}" s="{style}"/>'


def _row_cells(row: int) -> str:
    if row == 83:
        return (
            _inline(186, "AD83", HEADER)
            + _style_only(186, "AE83")
            + _style_only(186, "AF83")
            + _style_only(186, "AG83")
            + _style_only(186, "AH83")
        )
    if row == 84:
        return (
            _inline(232, "AD84", LABEL_TEMPLATE)
            + _style_only(232, "AE84")
            + _inline(233, "AF84", VALUE_TEMPLATE)
            + _style_only(233, "AG84")
            + _style_only(233, "AH84")
        )
    if row == 85:
        return (
            _inline(232, "AD85", LABEL_EXPORT)
            + _style_only(232, "AE85")
            + _inline(233, "AF85", VALUE_EXPORT)
            + _style_only(233, "AG85")
            + _style_only(233, "AH85")
        )
    if row == 86:
        return (
            _inline(NOTE_STYLE, "AD86", NOTE)
            + _style_only(NOTE_STYLE, "AE86")
            + _style_only(NOTE_STYLE, "AF86")
            + _style_only(NOTE_STYLE, "AG86")
            + _style_only(NOTE_STYLE, "AH86")
        )
    raise ValueError(row)


def _patch_row(sheet: str, row: int) -> str:
    start = sheet.find(f'<row r="{row}"')
    end = sheet.find("</row>", start)
    if start < 0 or end < 0:
        raise SystemExit(f"row {row} missing")
    end += len("</row>")
    old = sheet[start:end]
    if f'r="AD{row}"' in old:
        raise SystemExit(f"row {row} already has an AD cell")
    if not old.endswith("</row>"):
        raise SystemExit(f"row {row} did not end at </row>")
    updated = old
    if row == 86:
        updated = updated.replace('ht="15"', 'ht="48"', 1)
    updated = updated[: -len("</row>")] + _row_cells(row) + "</row>"
    return sheet[:start] + updated + sheet[end:]


def patch_sheet(sheet: str) -> str:
    for row in (83, 84, 85, 86):
        sheet = _patch_row(sheet, row)
    old_merge = '<mergeCells count="110">'
    new_merge = (
        '<mergeCells count="114">'
        '<mergeCell ref="AD83:AH83"/>'
        '<mergeCell ref="AD84:AE84"/>'
        '<mergeCell ref="AF84:AH84"/>'
        '<mergeCell ref="AD85:AE85"/>'
        '<mergeCell ref="AF85:AH85"/>'
        '<mergeCell ref="AD86:AH86"/>'
    )
    if sheet.count(old_merge) != 1:
        raise SystemExit("mergeCells count marker missing")
    sheet = sheet.replace(old_merge, new_merge, 1)
    old_dv = '<dataValidations count="41">'
    if sheet.count(old_dv) != 1:
        raise SystemExit("dataValidations count marker missing")
    sheet = sheet.replace(old_dv, '<dataValidations count="43">', 1)
    close = "</dataValidations>"
    if sheet.count(close) != 1:
        raise SystemExit("dataValidations close missing")
    sheet = sheet.replace(close, DV_TEMPLATE + DV_EXPORT + close, 1)
    return sheet


def patch_styles(styles: str) -> str:
    marker = '<cellXfs count="273">'
    if styles.count(marker) != 1:
        raise SystemExit("cellXfs count marker missing")
    styles = styles.replace(marker, '<cellXfs count="274">', 1)
    close = "</cellXfs>"
    if styles.count(close) != 1:
        raise SystemExit("cellXfs close missing")
    return styles.replace(close, NEW_XF + close, 1)


def patch_workbook(workbook: str) -> str:
    close = "</definedNames>"
    if workbook.count(close) != 1:
        raise SystemExit("definedNames close missing")
    block = "".join(NAMES)
    return workbook.replace(close, block + close, 1)


def main() -> int:
    if not SRC.is_file():
        print("missing", SRC, file=sys.stderr)
        return 1
    tmp = DST.with_suffix(".xlsm.partial")
    replaced = 0
    with zipfile.ZipFile(SRC, "r") as zin, zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in REV_FILES:
                text = data.decode("utf-8")
                n = text.count("Rev AG")
                if n:
                    text = text.replace("Rev AG", "Rev AH")
                    replaced += n
                    print(f"replaced {n} in {info.filename}")
                if info.filename == "xl/workbook.xml":
                    text = patch_workbook(text)
                if info.filename == "xl/worksheets/sheet1.xml":
                    text = patch_sheet(text)
                data = text.encode("utf-8")
            elif info.filename == "xl/styles.xml":
                data = patch_styles(data.decode("utf-8")).encode("utf-8")
            zout.writestr(info, data)
    if replaced != 8:
        print("expected 8 Rev AG strings, got", replaced, file=sys.stderr)
        tmp.unlink(missing_ok=True)
        return 1
    with zipfile.ZipFile(SRC) as old, zipfile.ZipFile(tmp) as new:
        if old.read("xl/vbaProject.bin") != new.read("xl/vbaProject.bin"):
            print("vbaProject.bin changed", file=sys.stderr)
            tmp.unlink(missing_ok=True)
            return 1
        wb = new.read("xl/workbook.xml").decode("utf-8")
        if '<definedName name="AppRev">"Rev AH"</definedName>' not in wb:
            print("AppRev was not updated", file=sys.stderr)
            tmp.unlink(missing_ok=True)
            return 1
        if 'name="DrawingTemplate"' not in wb or 'name="DrawingExport"' not in wb:
            print("drawing names missing", file=sys.stderr)
            tmp.unlink(missing_ok=True)
            return 1
        sheet = new.read("xl/worksheets/sheet1.xml").decode("utf-8")
        if "Drawing template" not in sheet or "(use folder)" not in sheet:
            print("drawing cells missing", file=sys.stderr)
            tmp.unlink(missing_ok=True)
            return 1
        if "Rev AG" in sheet or "Rev AG" in wb:
            print("Rev AG still present", file=sys.stderr)
            tmp.unlink(missing_ok=True)
            return 1
    tmp.replace(DST)
    print("wrote", DST.name)
    return 0


if __name__ == "__main__":
    sys.exit(main())
