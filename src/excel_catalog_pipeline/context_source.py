"""Lossless text and relationship evidence for one OOXML worksheet."""

from __future__ import annotations

import contextlib
import copy
import hashlib
import io
import posixpath
import re
import zipfile
from typing import Any
from xml.etree import ElementTree as ET

from .adapters.cell_styles import (
    StyleTable,
    dxf_references,
    element_bytes,
    is_red,
    is_yellow,
    serial_text,
    used_style_indices,
    uses_1904_dates,
)
from .adapters.sheet_parts import chart_details, discussions, legacy_shapes, rich_text
from .adapters.sheet_text import cell_runs

__all__ = [
    "ContextError",
    "ImageLimitError",
    "InputLimitError",
    "SheetSkipError",
    "extract_sheet",
    "rendering_snapshot",
    "rich_text",
    "sheet_list",
]

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
X = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
# Comments, CDATA and processing instructions are matched only to be kept as they are.
# Quoted attribute values may contain ">" or "/>". sheetProtection has no children, but
# an empty element with a closing tag is valid XML.
SHEET_PROTECTION = re.compile(
    rb"<!--.*?-->|<!\[CDATA\[.*?\]\]>|<\?.*?\?>"
    rb"|<((?:[\w.-]+:)?)sheetProtection(?=[\s/>])"
    rb"(?:\s+[\w.:-]+\s*=\s*(?:\"[^\"]*\"|'[^']*'))*\s*"
    rb"(?:/>|>\s*</\1sheetProtection\s*>)",
    re.DOTALL,
)


def _drop_sheet_protection(match: re.Match[bytes]) -> bytes:
    return match.group(0) if match.group(1) is None else b""


def _without_sheet_protection(content: bytes) -> bytes:
    """Drop the worksheet's own protection, or return the XML unchanged if not exact."""
    try:
        before = ET.fromstring(content)
    except ET.ParseError:
        return content
    protections = len(before.findall(S + "sheetProtection"))
    if not protections:
        return content
    changed = SHEET_PROTECTION.sub(_drop_sheet_protection, content)
    try:
        after = ET.fromstring(changed)
    except ET.ParseError:
        return content
    # Only the protection directly under <worksheet> may go; anything else keeps the XML.
    removed = sum(1 for _ in before.iter()) - sum(1 for _ in after.iter())
    if removed != protections or after.find(S + "sheetProtection") is not None:
        return content
    return changed


class ContextError(ValueError):
    """A context build cannot safely continue."""


class SheetSkipError(ContextError):
    """One sheet exceeds a per-sheet limit or has nothing to render; no AI was called.

    The other sheets and the workbook summary can still be generated.
    """


class NothingToDrawError(SheetSkipError):
    """The evidence leaves no visible cell or shape to draw."""


class ImageLimitError(SheetSkipError):
    """The sheet needs more images than generation.limits.max_images allows.

    `wider_scale`, when set, is the smallest tile enlargement that fits the limit.
    """

    def __init__(self, message: str, wider_scale: float | None = None) -> None:
        super().__init__(message)
        # Kept in __dict__, so it survives pickling back from the rendering process.
        self.wider_scale = wider_scale


class InputLimitError(SheetSkipError):
    """The evidence is longer than generation.limits.max_input_chars allows."""


def relationships(archive: zipfile.ZipFile, part: str) -> dict[str, str]:
    location = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if location not in archive.namelist():
        return {}
    return {
        str(node.get("Id")): posixpath.normpath(
            posixpath.join(posixpath.dirname(part), str(node.get("Target")))
        ).lstrip("/")
        for node in ET.fromstring(archive.read(location))
        if node.get("TargetMode") != "External"
    }


def sheet_list(data: bytes) -> list[dict[str, str]]:
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        if archive.testzip():
            raise ContextError("Workbook ZIP integrity check failed")
        root = ET.fromstring(archive.read("xl/workbook.xml"))
        rels = relationships(archive, "xl/workbook.xml")
        result = [
            {
                "name": str(sheet.get("name")),
                "id": str(sheet.get("sheetId")),
                "state": sheet.get("state", "visible"),
                "part": rels.get(str(sheet.get(R + "id")), ""),
            }
            for sheet in root.findall(S + "sheets/" + S + "sheet")
        ]
        if any(not sheet["id"].isdigit() for sheet in result):
            raise ContextError("Invalid worksheet ID")
        if len({sheet["id"] for sheet in result}) != len(result):
            raise ContextError("Duplicate worksheet IDs")
        return result


# Saving after browsing changes these, but they affect neither images nor values.
VIEW_STATE_ATTRIBUTES = (
    "tabSelected",
    "topLeftCell",
    "view",
    "zoomScale",
    "zoomScaleNormal",
    "zoomScalePageLayoutView",
    "zoomScaleSheetLayoutView",
)
PANE_STATE_ATTRIBUTES = ("topLeftCell", "activePane")


def without_view_state(root: ET.Element) -> bytes:
    """Serialize a worksheet without its selected tab, selection, scroll position and zoom."""
    if root.find(S + "sheetViews") is None:
        return ET.tostring(root)
    return ET.tostring(_neutral_copy(root))


def _neutral_copy(root: ET.Element) -> ET.Element:
    neutral = copy.deepcopy(root)
    for view in neutral.iter(S + "sheetView"):
        for name in VIEW_STATE_ATTRIBUTES:
            view.attrib.pop(name, None)
        for selection in view.findall(S + "selection"):
            view.remove(selection)
        for pane in view.findall(S + "pane"):
            for name in PANE_STATE_ATTRIBUTES:
                pane.attrib.pop(name, None)
    return neutral


def _content_xml(root: ET.Element, shared_entries: list[ET.Element], styles: StyleTable) -> bytes:
    """The worksheet without view state and without the numbering Excel may redo on save.

    Cell, row and column formats and differential formats are written as tokens, shared
    strings as hashes of their content; merged ranges are put in order.
    """
    neutral = _neutral_copy(root)
    strings: dict[int, str] = {}
    for element in neutral.iter():
        if element.tag == S + "c":
            style = element.get("s", "0")
            if style.isdigit():
                element.set("s", styles.token(int(style)))
            value = element.find(S + "v")
            if element.get("t") == "s" and value is not None and (value.text or "").isdigit():
                index = int(value.text or "")
                if index < len(shared_entries):
                    # A hash, not the text: many cells may repeat one long string.
                    if index not in strings:
                        strings[index] = hashlib.sha256(
                            element_bytes(shared_entries[index])
                        ).hexdigest()
                    value.text = strings[index]
        elif element.tag in {S + "row", S + "col"}:
            name = "s" if element.tag == S + "row" else "style"
            if element.get(name, "").isdigit():
                element.set(name, styles.token(int(element.get(name, ""))))
    styles.name_dxfs(neutral)
    for merges in neutral.iter(S + "mergeCells"):
        merges[:] = sorted(merges, key=lambda item: item.get("ref", ""))
    return ET.tostring(neutral)


DXF_REFERENCE = re.compile(rb"dxfid", re.IGNORECASE)


def _content_part(content: bytes, styles: StyleTable) -> bytes:
    """A part related to the sheet, without the numbering Excel may redo on save.

    Differential format references (tables, pivot tables) become tokens, and a pivot
    table loses its cache number, which Excel renumbers on every save.
    """
    if not DXF_REFERENCE.search(content) and b"pivotTableDefinition" not in content:
        return content
    try:
        root = ET.fromstring(content)
    except ET.ParseError:
        return content
    changed = styles.name_dxfs(root)
    if root.tag.rsplit("}", 1)[-1] == "pivotTableDefinition" and "cacheId" in root.attrib:
        del root.attrib["cacheId"]
        changed = True
    return ET.tostring(root) if changed else content


REVISION_POLICY = (
    "Text with strike in styles or richText is struck through in the workbook: read it as "
    "deleted, not as current content. richText lists cells whose parts differ from the cell "
    "style in strike or font color, as runs in order. threads holds threaded comments with "
    "author, time (UTC) and replies in order; resolved is true for a thread marked as done. "
    "Red text (fontColor) and a yellow fill usually mark what an editor changed or wants "
    "noticed; other colors are mostly decoration."
)


def _emphasized(styles: dict[str, dict[str, Any]], rich: list[dict[str, Any]]) -> bool:
    """Whether a cell style or a part of a cell shows red text or a yellow fill."""

    def rgb(value: object) -> str | None:
        return value[1:] if isinstance(value, str) and value.startswith("#") else None

    return (
        any(is_red(rgb(style.get("fontColor"))) for style in styles.values())
        or any(is_yellow(rgb(style.get("fill"))) for style in styles.values())
        or any(is_red(rgb(run.get("fontColor"))) for item in rich for run in item["runs"])
    )


def _partial_marks(
    cell: ET.Element, shared: list[ET.Element], styles: StyleTable, date1904: bool
) -> list[dict[str, Any]]:
    """Runs of a cell whose strike or text color differs from the cell style, else nothing."""
    if cell.get("t") not in {"s", "inlineStr"}:
        return []
    style = cell.get("s", "0")
    base = styles.marks(int(style) if style.isdigit() else 0)
    runs: list[tuple[str, tuple[bool, str | None]]] = []
    for text, marks in cell_runs(cell, shared, styles, date1904=date1904):
        if runs and runs[-1][1] == marks:
            runs[-1] = (runs[-1][0] + text, marks)
        elif text:
            runs.append((text, marks))
    if all(marks == base for _, marks in runs):
        return []
    return [
        {
            "text": text,
            **({"strike": True} if strike else {}),
            **({"fontColor": "#" + color} if color else {}),
        }
        for text, (strike, color) in runs
    ]


def extract_sheet(
    data: bytes,
    sheet: dict[str, str],
    *,
    max_cells: int | None,
    max_objects: int,
    include_charts: bool = False,
) -> dict[str, Any]:
    """Cells, drawings and fingerprints of one worksheet.

    `fingerprint` ignores view state and the numbering Excel may redo when it saves:
    style and shared string positions, pivot cache numbers and the order of merged
    ranges. Earlier versions' records can still be recognized: `previousFingerprint`
    ignores only view state, and `legacyFingerprint` hashes the saved XML as it is.
    `max_cells=None`
    reads every cell, for callers that shorten long data ranges themselves.
    `include_charts` adds chart types and series ranges, for evidence without images.
    """
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        if not sheet["part"].startswith("xl/worksheets/"):
            # Chart, dialog and macro sheets have no cells; the other sheets still go on.
            kind = "a chart sheet" if sheet["part"].startswith("xl/chartsheets/") else "not a worksheet"
            raise SheetSkipError(f"Only worksheets are supported; this sheet is {kind}")
        root = ET.fromstring(archive.read(sheet["part"]))
        shared_entries = (
            list(ET.fromstring(archive.read("xl/sharedStrings.xml")))
            if "xl/sharedStrings.xml" in archive.namelist()
            else []
        )
        strings = [rich_text(node) for node in shared_entries]
        styles = StyleTable.read(archive)
        date1904 = uses_1904_dates(archive)
        cells: list[dict[str, Any]] = []
        used_strings: dict[int, str] = {}
        cell_styles: set[int] = set()
        rich: list[dict[str, Any]] = []
        for cell in root.iter(S + "c"):
            partial = _partial_marks(cell, shared_entries, styles, date1904)
            if partial:
                rich.append({"cell": cell.get("r"), "runs": partial})
            value = cell.findtext(S + "v", "")
            kind = cell.get("t", "n")
            style = cell.get("s", "0")
            display = None
            if kind == "s":
                index = int(value)
                value = strings[index]
                used_strings[index] = ET.tostring(shared_entries[index], encoding="unicode")
            elif kind == "inlineStr":
                inline = cell.find(S + "is")
                value = rich_text(inline) if inline is not None else ""
            elif kind == "n" and value and style.isdigit():
                display = serial_text(value, styles.kind(int(style), value), date1904=date1904)
            formula = cell.findtext(S + "f")
            if value or formula:
                item: dict[str, Any] = {
                    "cell": cell.get("r"),
                    "text": value,
                    "type": kind,
                    "style": style,
                    "formula": formula,
                }
                if display is not None:
                    item["display"] = display
                cells.append(item)
                if style.isdigit():
                    cell_styles.add(int(style))
                if max_cells is not None and len(cells) > max_cells:
                    raise SheetSkipError(
                        f"Sheet exceeds generation.limits.max_cells ({max_cells}); no content was truncated"
                    )
        objects: list[dict[str, Any]] = []
        for drawing in root.findall(S + "drawing"):
            path = relationships(archive, sheet["part"])[str(drawing.get(R + "id"))]
            for anchor in ET.fromstring(archive.read(path)):
                names = anchor.findall(".//" + X + "cNvPr")
                objects.append(
                    {
                        "names": [node.get("name") for node in names],
                        "from": {
                            node.tag.rsplit("}", 1)[-1]: node.text
                            for node in anchor.findall(X + "from/*")
                        },
                        "to": {
                            node.tag.rsplit("}", 1)[-1]: node.text
                            for node in anchor.findall(X + "to/*")
                        },
                        "text": "\n".join(
                            "".join(t.text or "" for t in p.iter(A + "t"))
                            for p in anchor.iter(A + "p")
                        ).strip(),
                        "geometry": [node.attrib for node in anchor.iter(A + "prstGeom")],
                    }
                )
                if len(objects) > max_objects:
                    raise SheetSkipError(
                        f"Sheet exceeds generation.limits.max_objects ({max_objects}); no content was truncated"
                    )
        # Hash the selected sheet's complete internal dependency graph. Shared strings
        # and styles are limited to used entries, so edits elsewhere in the workbook
        # (new strings, new cell formats) do not mark this sheet as changed.
        digest = hashlib.sha256()
        previous_digest = hashlib.sha256()
        legacy_digest = hashlib.sha256()

        def update(
            chunk: bytes, legacy_chunk: bytes | None = None, content_chunk: bytes | None = None
        ) -> None:
            digest.update(chunk if content_chunk is None else content_chunk)
            previous_digest.update(chunk)
            legacy_digest.update(chunk if legacy_chunk is None else legacy_chunk)
        pending = [sheet["part"]]
        if "xl/theme/theme1.xml" in archive.namelist():
            pending.append("xl/theme/theme1.xml")
        seen: set[str] = set()
        dxf_ids: set[int] = set()
        while pending:
            part = pending.pop()
            if part in seen or part not in archive.namelist() or part == "xl/styles.xml":
                continue
            seen.add(part)
            content = archive.read(part)
            update(part.encode())
            if part == sheet["part"]:
                update(
                    without_view_state(root), content, _content_xml(root, shared_entries, styles)
                )
            else:
                update(content, content_chunk=_content_part(content, styles))
            if part.endswith(".xml"):
                with contextlib.suppress(ET.ParseError):
                    dxf_ids |= dxf_references(ET.fromstring(content))
            rel_path = posixpath.join(
                posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
            )
            if rel_path in archive.namelist():
                update(archive.read(rel_path))
            pending.extend(sorted(relationships(archive, part).values()))
        # The content fingerprint has strings and styles in the sheet XML already.
        update(repr(sorted(used_strings.items())).encode(), content_chunk=b"")
        update(
            b"styles\0" + styles.identity(used_style_indices(root), dxf_ids),
            content_chunk=b"styles\0" + styles.content_identity(dxf_ids),
        )
        update(sheet["name"].encode())
        workbook_properties = ET.fromstring(archive.read("xl/workbook.xml")).find(S + "workbookPr")
        if workbook_properties is not None:
            update(ET.tostring(workbook_properties))
        warnings = []
        legacy = legacy_shapes(archive, sheet["part"], root)
        if root.find(S + "legacyDrawing") is not None and not legacy:
            warnings.append("Legacy VML drawing text may be available only in rendered images.")
        if sheet["state"] != "visible":
            warnings.append("This worksheet is hidden in the source workbook.")
        result: dict[str, Any] = {
            "sheet": sheet["name"],
            "sheetId": sheet["id"],
            "cells": cells,
            "objects": objects,
            "fingerprint": digest.hexdigest(),
            "previousFingerprint": previous_digest.hexdigest(),
            "legacyFingerprint": legacy_digest.hexdigest(),
            "warnings": warnings,
            "formulaPolicy": "Saved cached values; no refresh or recalculation requested.",
        }
        described = {
            str(index): styles.describe(index)
            for index in sorted(cell_styles)
            if styles.describe(index)
        }
        if described:
            result["styles"] = described
        threaded, notes = discussions(archive, sheet["part"])
        if notes:
            result["comments"] = notes
        if threaded:
            result["threads"] = threaded
        if rich:
            result["richText"] = rich
        if (
            threaded
            or rich
            or any(style.get("strike") for style in described.values())
            or _emphasized(described, rich)
        ):
            result["revisionPolicy"] = REVISION_POLICY
        if legacy:
            result["legacyShapes"] = legacy
        if include_charts:
            charts = chart_details(archive, sheet["part"], root)
            if charts:
                result["charts"] = charts
        return result


def _xml_attributes(content: bytes, local_name: str, attributes: dict[str, str]) -> bytes:
    # Byte patching preserves namespace declarations (including prefixes referenced
    # only by mc:Ignorable), encodings and all unrelated XML. OOXML from Excel is UTF-8.
    pattern = re.compile(rb"(<(?:[\w.-]+:)?" + local_name.encode() + rb"\b)([^>]*?)(/?>)")

    def replace(match: re.Match[bytes]) -> bytes:
        body = match.group(2)
        for name, value in attributes.items():
            key = name.encode()
            attr = re.compile(rb"\s" + key + rb"\s*=\s*([\"']).*?\1", re.DOTALL)
            body = attr.sub(b"", body)
            body += b" " + key + b'="' + value.encode() + b'"'
        return match.group(1) + body + match.group(3)

    return pattern.sub(replace, content)


def rendering_snapshot(data: bytes, *, unprotect_sheets: bool = False) -> bytes:
    """Disable recalculation and refresh-on-open only in the disposable render copy.

    With unprotect_sheets, worksheet protection is also dropped from the copy, so a
    renderer can add temporary shapes. Protection does not change how cells print.
    """
    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as source, zipfile.ZipFile(output, "w") as target:
        if any(name.startswith("xl/macrosheets/") for name in source.namelist()):
            raise ContextError(
                "Legacy Excel 4 macro sheets are not supported for automated rendering"
            )
        for entry in source.infolist():
            content = source.read(entry.filename)
            if entry.filename == "xl/workbook.xml":
                root = ET.fromstring(content)
                if b"\x00" in content[:100]:
                    raise ContextError("Automated rendering requires UTF-8 workbook XML")
                if root.find(S + "calcPr") is None:
                    closing = re.search(rb"</([\w.-]+:)?workbook\s*>", content)
                    if closing is None:
                        raise ContextError("Invalid workbook XML")
                    addition = b"<" + (closing.group(1) or b"") + b"calcPr/>"
                    content = content[: closing.start()] + addition + content[closing.start() :]
                content = _xml_attributes(
                    content,
                    "calcPr",
                    {
                        "calcMode": "manual",
                        "fullCalcOnLoad": "0",
                        "forceFullCalc": "0",
                        "calcOnSave": "0",
                    },
                )
            elif (
                entry.filename == "xl/connections.xml"
                or entry.filename.startswith(
                    ("xl/queryTables/", "xl/pivotCache/pivotCacheDefinition")
                )
                and entry.filename.endswith(".xml")
            ):
                if b"\x00" in content[:100]:
                    raise ContextError("Automated rendering requires UTF-8 connection XML")
                for tag in ("connection", "queryTable", "pivotCacheDefinition"):
                    content = _xml_attributes(
                        content,
                        tag,
                        {"refreshOnLoad": "0", "enableRefresh": "0", "backgroundRefresh": "0"},
                    )
            elif (
                unprotect_sheets
                and entry.filename.startswith("xl/worksheets/")
                and entry.filename.endswith(".xml")
                and b"\x00" not in content[:100]
            ):
                content = _without_sheet_protection(content)
            target.writestr(entry, content)
    return output.getvalue()
