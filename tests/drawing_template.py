"""How Rev AH chooses a SolidWorks drawing template.

sw_macros/ExportCrateWeldment.bas follows these rules. The Excel cell is read
from the saved workbook (the macro runs while Excel is inside RunMacro2, so it
does not call back into Excel). A path inside the project folder is stored
relative to that folder. An absolute path that is missing on this PC falls
back to the same file name under drawing_templates\\.
"""
from __future__ import annotations

import html
import re
from dataclasses import dataclass
from pathlib import PureWindowsPath

FOLDER_NAME = "drawing_templates"
SELECTION_FILE = "drawing_template.txt"
TEMPLATE_SUFFIXES = (".drwdot", ".slddrt")

FOLDER_TOKENS = frozenset({"", "(use folder)", "use folder", "folder"})
BROWSE_TOKENS = frozenset({"(browse)", "browse"})
OFF_TOKENS = frozenset({"no", "off", "false", "0", "skip"})


@dataclass(frozen=True)
class DrawingDecision:
    action: str  # skip, browse, draw
    template: str
    source: str
    reason: str


def _token(value: str | None) -> str:
    return (value or "").strip().lower()


def is_template_file(name: str) -> bool:
    base = PureWindowsPath(name).name
    if base.startswith("~$"):
        return False
    return PureWindowsPath(base).suffix.lower() in TEMPLATE_SUFFIXES


def selection_path_from_text(text: str | None) -> str | None:
    if not text:
        return None
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or stripped.startswith("'"):
            continue
        return stripped
    return None


def prefer_relative(root: str, absolute: str) -> str:
    root_p = PureWindowsPath(root)
    abs_p = PureWindowsPath(absolute)
    try:
        rel = abs_p.relative_to(root_p)
    except ValueError:
        return str(abs_p)
    return str(rel)


def resolve_stored_path(root: str, stored: str, exists) -> str | None:
    """Return the first existing candidate for a cell or selection-file path."""
    text = (stored or "").strip()
    if len(text) >= 2 and text[0] == '"' and text[-1] == '"':
        text = text[1:-1].strip()
    if _token(text) in FOLDER_TOKENS or _token(text) in BROWSE_TOKENS:
        return None
    path = PureWindowsPath(text)
    root_p = PureWindowsPath(root)
    if path.is_absolute():
        candidates = (
            path,
            root_p / FOLDER_NAME / path.name,
            root_p / path.name,
        )
    else:
        candidates = (
            root_p / path,
            root_p / FOLDER_NAME / path,
            root_p / FOLDER_NAME / path.name,
        )
    seen: set[str] = set()
    for candidate in candidates:
        key = str(candidate).lower()
        if key in seen:
            continue
        seen.add(key)
        if exists(str(candidate)):
            return str(candidate)
    return None


def decide_drawing(
    *,
    root: str,
    export_flag: str | None,
    cell_text: str | None,
    selection_text: str | None,
    folder_names: list[str],
    exists,
) -> DrawingDecision:
    if _token(export_flag) in OFF_TOKENS:
        return DrawingDecision(
            "skip",
            "",
            "",
            "Create drawing is No. The part export still stands.",
        )

    cell = (cell_text or "").strip()
    if _token(cell) in BROWSE_TOKENS:
        return DrawingDecision("browse", "", "cell", "Drawing template is (browse).")

    if _token(cell) not in FOLDER_TOKENS:
        found = resolve_stored_path(root, cell, exists)
        if found:
            return DrawingDecision("draw", found, "cell", "Using the Drawing template cell.")
        return DrawingDecision(
            "skip",
            "",
            "cell",
            f"Drawing template was not found: {cell}. The part export still stands.",
        )

    warning = ""
    selected = selection_path_from_text(selection_text)
    if selected:
        found = resolve_stored_path(root, selected, exists)
        if found:
            return DrawingDecision(
                "draw",
                found,
                "file",
                "Using drawing_templates\\drawing_template.txt.",
            )
        warning = f"drawing_template.txt points at a missing file ({selected}). "

    names = sorted((n for n in folder_names if is_template_file(n)), key=str.lower)
    if len(names) == 1:
        found = str(PureWindowsPath(root) / FOLDER_NAME / names[0])
        return DrawingDecision(
            "draw",
            found,
            "folder",
            warning + f"Using the only template in drawing_templates\\ ({names[0]}).",
        )
    if not names:
        return DrawingDecision(
            "skip",
            "",
            "",
            warning
            + "No drawing template is set. Copy a .drwdot or .slddrt into "
            "drawing_templates\\, type a path in the Drawing template cell and save, "
            "or choose (browse).",
        )
    listing = ", ".join(names)
    return DrawingDecision(
        "skip",
        "",
        "",
        warning
        + "drawing_templates\\ has more than one template ("
        + listing
        + "). Type a file name in the Drawing template cell and save, or choose (browse).",
    )


_T_RE = re.compile(r"<t\b[^>]*>(.*?)</t>", re.IGNORECASE | re.DOTALL)
_SI_RE = re.compile(r"<si\b[^>]*>(.*?)</si>", re.IGNORECASE | re.DOTALL)


def _xml_text(fragment: str) -> str:
    parts = [html.unescape(piece) for piece in _T_RE.findall(fragment)]
    return "".join(parts)


def shared_string_table(shared_xml: str | None) -> list[str]:
    if not shared_xml:
        return []
    return [_xml_text(body) for body in _SI_RE.findall(shared_xml)]


def defined_name_refers_to(workbook_xml: str, name: str) -> str | None:
    match = re.search(
        rf'<definedName\b[^>]*\bname="{re.escape(name)}"[^>]*>(.*?)</definedName>',
        workbook_xml,
        re.IGNORECASE | re.DOTALL,
    )
    if not match:
        return None
    return html.unescape(match.group(1)).strip()


def address_from_refers_to(refers: str) -> str:
    if "!" not in refers:
        return ""
    return refers.split("!")[-1].replace("$", "")


def _attr(tag: str, name: str) -> str:
    match = re.search(rf'\b{re.escape(name)}="([^"]*)"', tag, re.IGNORECASE)
    return match.group(1) if match else ""


def sheet_zip_entry(workbook_xml: str, rels_xml: str, sheet_name: str) -> str | None:
    for tag in re.findall(r"<sheet\b[^>]*/>", workbook_xml, re.IGNORECASE):
        if _attr(tag, "name") != sheet_name:
            continue
        rel_id = _attr(tag, "r:id") or _attr(tag, "id")
        if not rel_id:
            return None
        for rel in re.findall(r"<Relationship\b[^>]*/>", rels_xml, re.IGNORECASE):
            if _attr(rel, "Id") != rel_id:
                continue
            target = _attr(rel, "Target").replace("\\", "/")
            if target.lower().startswith("xl/"):
                return target
            return "xl/" + target.lstrip("/")
    return None


def cell_text(sheet_xml: str, addr: str, strings: list[str]) -> str:
    """Cell text. A self-closing ``<c .../>`` is empty, matching the VBA reader.

    The slash has to stay out of the attribute scan. A greedy ``[^>]*`` eats it
    and then treats the next cell's ``</c>`` as this cell's end.
    """
    match = re.search(
        rf'<c\b([^>]*\br="{re.escape(addr)}"[^>]*?)(/?)>',
        sheet_xml,
        re.IGNORECASE,
    )
    if not match:
        return ""
    tag = match.group(1)
    if match.group(2) == "/":
        return ""
    end = re.search(r"</c>", sheet_xml[match.end():], re.IGNORECASE)
    if not end:
        return ""
    body = sheet_xml[match.end(): match.end() + end.start()]
    kind = _attr(tag, "t").lower()
    if kind == "inlinestr":
        return _xml_text(body)
    value_match = re.search(r"<v>(.*?)</v>", body, re.IGNORECASE | re.DOTALL)
    value = html.unescape(value_match.group(1)) if value_match else ""
    if kind == "s":
        if not value.strip():
            return ""
        index = int(value)
        if index < 0 or index >= len(strings):
            return ""
        return strings[index]
    return value


def read_named_cells(files: dict[str, str], names: tuple[str, ...]) -> dict[str, str]:
    """Read Designer Calculator defined names from already-extracted workbook parts.

    ``files`` keys are zip entries (xl/workbook.xml, the rels, the sheet, shared strings).
    A missing name is absent from the result. A present empty cell is "".
    """
    workbook_xml = files.get("xl/workbook.xml", "")
    rels_xml = files.get("xl/_rels/workbook.xml.rels", "")
    strings = shared_string_table(files.get("xl/sharedStrings.xml"))
    entry = sheet_zip_entry(workbook_xml, rels_xml, "Designer Calculator")
    sheet_xml = files.get(entry or "", "")
    found: dict[str, str] = {}
    for name in names:
        refers = defined_name_refers_to(workbook_xml, name)
        if refers is None or not sheet_xml:
            continue
        addr = address_from_refers_to(refers)
        if not addr:
            continue
        found[name] = cell_text(sheet_xml, addr, strings)
    return found
