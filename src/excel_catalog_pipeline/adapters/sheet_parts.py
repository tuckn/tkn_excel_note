"""Read text that belongs to one worksheet: cell strings, comments, drawings and charts."""

from __future__ import annotations

import posixpath
import re
import zipfile
from datetime import UTC, datetime
from typing import Any
from xml.etree import ElementTree as ET

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
X = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
V = "{urn:schemas-microsoft-com:vml}"
XL = "{urn:schemas-microsoft-com:office:excel}"
TC = "{http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments}"
ANCHORS = {X + "twoCellAnchor", X + "oneCellAnchor", X + "absoluteAnchor"}
A1 = re.compile(r"([A-Z]{1,3})(\d+)")
# The note Excel saves beside a threaded comment starts with this notice, in English in
# every display language, followed by the comment and its replies.
THREAD_COPY_NOTICE = re.compile(r"\A\[Threaded comment\].*?\n\s*Comment:\s*\n", re.DOTALL)


def rich_text(element: ET.Element) -> str:
    # Descendant t nodes also include rPh (phonetic guides), which are not cell text.
    return "".join(
        node.text or "" for node in element.findall(S + "t") + element.findall(S + "r/" + S + "t")
    )


def normalize_space(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def shared_strings(archive: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    return [rich_text(item) for item in root if item.tag == S + "si"]


def relationship_entries(archive: zipfile.ZipFile, part: str) -> list[tuple[str, str, str]]:
    """Return internal (id, type, target part) relationships of one package part."""
    location = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    try:
        root = ET.fromstring(archive.read(location))
    except KeyError:
        return []
    result = []
    for node in root:
        if node.get("TargetMode") == "External":
            continue
        target = str(node.get("Target", ""))
        resolved = (
            target.lstrip("/")
            if target.startswith("/")
            else posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
        )
        result.append((str(node.get("Id")), str(node.get("Type", "")), resolved))
    return result


def cell_ref(column: int, row: int) -> str:
    """Convert zero-based column and row indexes to an A1 reference."""
    name = ""
    number = column + 1
    while number:
        number, remainder = divmod(number - 1, 26)
        name = chr(65 + remainder) + name
    return f"{name}{row + 1}"


def _anchor_cell(anchor: ET.Element) -> str | None:
    start = anchor.find(X + "from")
    if start is None:
        return None
    try:
        column = int(start.findtext(X + "col", ""))
        row = int(start.findtext(X + "row", ""))
        return cell_ref(column, row) if column >= 0 and row >= 0 else None
    except ValueError:
        return None


def _notes(archive: zipfile.ZipFile, sheet_part: str) -> list[dict[str, str]]:
    """Cell notes; the copy Excel keeps of a threaded comment also names its `thread`.

    Excel saves each threaded comment a second time as a note, for versions that cannot
    read threads. The note's author is `tc=` and the id of the thread, and its text
    starts with a notice, which is left out here.
    """
    result = []
    for _, kind, target in relationship_entries(archive, sheet_part):
        if not kind.endswith("/comments") or target not in archive.namelist():
            continue
        try:
            root = ET.fromstring(archive.read(target))
        except ET.ParseError:
            continue
        authors = [node.text or "" for node in root.iter(S + "author")]
        for comment in root.iter(S + "comment"):
            text_node = comment.find(S + "text")
            raw = rich_text(text_node) if text_node is not None else ""
            author = comment.get("authorId", "")
            name = authors[int(author)] if author.isdigit() and int(author) < len(authors) else ""
            note = {"cell": str(comment.get("ref", ""))}
            if name.startswith("tc="):
                note["thread"] = name[3:].strip().casefold()
                raw = THREAD_COPY_NOTICE.sub("", raw, count=1)
            note["text"] = normalize_space(raw)
            result.append(note)
    return result


def _people(archive: zipfile.ZipFile) -> dict[str, str]:
    """Display names of comment authors by id; account identifiers are never read."""
    parts = [
        target
        for _, kind, target in relationship_entries(archive, "xl/workbook.xml")
        if kind.endswith("/person")
    ] or [
        name
        for name in archive.namelist()
        if name.startswith("xl/persons/") and name.endswith(".xml")
    ]
    names: dict[str, str] = {}
    for name in parts:
        try:
            root = ET.fromstring(archive.read(name))
        except (KeyError, ET.ParseError):
            continue
        for person in root.iter(TC + "person"):
            names[str(person.get("id", ""))] = normalize_space(person.get("displayName", ""))
    return names


def _thread_time(value: str) -> str:
    """Saved comment time to the minute; Excel saves it in UTC without a zone."""
    try:
        moment = datetime.fromisoformat(value)
    except ValueError:
        return ""
    if moment.tzinfo is not None:
        moment = moment.astimezone(UTC)
    return moment.strftime("%Y-%m-%dT%H:%MZ")


def _threads(archive: zipfile.ZipFile, sheet_part: str) -> list[dict[str, Any]]:
    """Threads with the `id` of their first comment; replies follow in saved order."""
    result: list[dict[str, Any]] = []
    names: dict[str, str] | None = None
    for _, kind, target in relationship_entries(archive, sheet_part):
        if not kind.endswith("/threadedComment") or target not in archive.namelist():
            continue
        try:
            root = ET.fromstring(archive.read(target))
        except ET.ParseError:
            continue
        if names is None:
            names = _people(archive)
        items = list(root.iter(TC + "threadedComment"))
        parents = {str(item.get("id", "")): str(item.get("parentId") or "") for item in items}

        def first_comment(identifier: str, parents: dict[str, str] = parents) -> str:
            # A reply names the comment it answers, which may itself be a reply, may be
            # saved after it, or may be missing; then the reply starts a thread.
            seen = {identifier}
            while (parent := parents.get(identifier, "")) in parents and parent not in seen:
                seen.add(parent)
                identifier = parent
            return identifier

        roots: dict[str, dict[str, Any]] = {}
        for starting in (True, False):
            for item in items:
                identifier = str(item.get("id", ""))
                start = first_comment(identifier)
                if (start == identifier) != starting:
                    continue
                entry = {
                    "author": names.get(str(item.get("personId", "")), ""),
                    "time": _thread_time(str(item.get("dT", ""))),
                    "text": normalize_space(item.findtext(TC + "text", "")),
                }
                if starting:
                    thread = {
                        "id": identifier,
                        "cell": str(item.get("ref", "")),
                        "resolved": item.get("done") in {"1", "true"},
                        **entry,
                        "replies": [],
                    }
                    roots[identifier] = thread
                    result.append(thread)
                elif start in roots:
                    roots[start]["replies"].append(entry)
    return [thread for thread in result if thread["text"] or thread["replies"]]


def discussions(
    archive: zipfile.ZipFile, sheet_part: str
) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    """Threaded comments and cell notes of one worksheet, with each comment given once.

    A thread has `cell`, `resolved` (marked as done), and the `author`, `time` and `text`
    of its first comment and of each of its `replies`. The copy Excel keeps of a thread
    as a note is left out; a copy whose thread cannot be read is given as a note.
    """
    found = _threads(archive, sheet_part)
    notes = _notes(archive, sheet_part)
    identifiers = {thread["id"].casefold() for thread in found}
    copies: dict[str, str] = {}
    for note in notes:
        if "thread" in note:
            copies.setdefault(note["thread"], note["cell"])
    for thread in found:
        # An older Excel moves only the note with its cell, so the note knows the place.
        thread["cell"] = copies.get(thread.pop("id").casefold()) or thread["cell"]
    return found, [
        {"cell": note["cell"], "text": note["text"]}
        for note in notes
        if note["text"] and note.get("thread") not in identifiers
    ]


def table_parts(archive: zipfile.ZipFile, sheet_part: str) -> list[dict[str, Any]]:
    """Excel tables (ListObjects) of one worksheet: name, range (1-based) and column names."""
    result = []
    for _, kind, target in relationship_entries(archive, sheet_part):
        if not kind.endswith("/table") or target not in archive.namelist():
            continue
        try:
            root = ET.fromstring(archive.read(target))
        except ET.ParseError:
            continue
        first, _, last = str(root.get("ref", "")).partition(":")
        start, end = _position(first), _position(last or first)
        if start is None or end is None:
            continue
        try:
            header = int(root.get("headerRowCount", "1"))
            totals = int(root.get("totalsRowCount", "0"))
        except ValueError:
            continue
        result.append(
            {
                "name": root.get("displayName") or root.get("name"),
                "top": start[0],
                "left": start[1],
                "bottom": end[0],
                "right": end[1],
                "headerRows": max(0, header),
                "totalsRows": max(0, totals),
                "columns": [str(column.get("name", "")) for column in root.iter(S + "tableColumn")],
            }
        )
    return result


def _position(reference: str | None) -> tuple[int, int] | None:
    """1-based (row, column) of an A1 reference."""
    match = A1.fullmatch((reference or "").replace("$", ""))
    if match is None:
        return None
    column = 0
    for char in match[1]:
        column = column * 26 + ord(char) - 64
    return int(match[2]), column


def legacy_shapes(
    archive: zipfile.ZipFile, sheet_part: str, root: ET.Element, *, preserve_spaces: bool = False
) -> list[dict[str, Any]]:
    """Text boxes and form controls stored as VML; comment boxes are read from comments."""
    targets = dict(
        (rel_id, target) for rel_id, _, target in relationship_entries(archive, sheet_part)
    )
    result: list[dict[str, Any]] = []
    for legacy in root.findall(S + "legacyDrawing"):
        target = targets.get(str(legacy.get(R + "id")))
        if not target or target not in archive.namelist():
            continue
        try:
            drawing = ET.fromstring(archive.read(target))
        except ET.ParseError:
            # Old VML is not always well-formed XML; its text stays visible in rendered images.
            continue
        for shape in drawing.iter(V + "shape"):
            data = shape.find(XL + "ClientData")
            kind = data.get("ObjectType", "") if data is not None else ""
            if kind == "Note":
                continue
            box = shape.find(V + "textbox")
            if box is None:
                continue
            if preserve_spaces:
                # Keep the existing separator between fragments only where needed.
                fragments: list[str] = []
                for fragment in box.itertext():
                    if fragments and not fragments[-1][-1:].isspace() and not fragment[:1].isspace():
                        fragments.append(" ")
                    fragments.append(fragment)
                text = " ".join(line.rstrip() for line in "".join(fragments).splitlines() if line.strip())
            else:
                text = normalize_space(" ".join(box.itertext()))
            if not text:
                continue
            cell = None
            anchor = data.findtext(XL + "Anchor", "") if data is not None else ""
            numbers = [part.strip() for part in anchor.split(",")]
            if len(numbers) >= 4 and numbers[0].isdigit() and numbers[2].isdigit():
                cell = cell_ref(int(numbers[0]), int(numbers[2]))
            result.append({"cell": cell, "kind": kind or "shape", "text": text})
    return result


def _chart_title(archive: zipfile.ZipFile, part: str) -> str:
    try:
        root = ET.fromstring(archive.read(part))
    except (KeyError, ET.ParseError):
        return ""
    title = root.find(f"{C}chart/{C}title")
    if title is None:
        return ""
    texts = [node.text or "" for node in title.iter() if node.tag in {A + "t", C + "v"}]
    return normalize_space("".join(texts))


def _solid_rgb(element: ET.Element | None) -> str | None:
    """RGB of a solid fill saved as RGB on the element; theme colors are not resolved.

    A partly transparent color is the color over white. A color that is changed in
    another way (shade, luminance and so on) is not read.
    """
    solid = element.find(A + "solidFill") if element is not None else None
    color = solid.find(A + "srgbClr") if solid is not None else None
    value = (color.get("val") or "").upper() if color is not None else ""
    if color is None or not re.fullmatch(r"[0-9A-F]{6}", value):
        return None
    opacity = 1.0
    for change in color:
        if change.tag != A + "alpha":
            return None
        try:
            opacity = min(1.0, max(0.0, int(change.get("val", "")) / 100000))
        except (ValueError, OverflowError):
            return None
    if opacity == 1.0:
        return value
    parts = (int(value[index : index + 2], 16) for index in (0, 2, 4))
    return "".join(f"{round(part * opacity + 255 * (1 - opacity)):02X}" for part in parts)


def _shape_paragraphs(
    element: ET.Element, fill: str | None = None
) -> list[tuple[ET.Element, str | None]]:
    """Paragraphs under an element in saved order, each with the fill of its own shape."""
    found: list[tuple[ET.Element, str | None]] = []
    for child in element:
        if child.tag == A + "p":
            found.append((child, fill))
        else:
            own = _solid_rgb(child.find(X + "spPr")) if child.tag == X + "sp" else fill
            found.extend(_shape_paragraphs(child, own))
    return found


def _paragraph_runs(
    paragraph: ET.Element, breaks: bool = False
) -> list[tuple[str, tuple[bool, str | None]]]:
    """Text of a paragraph in runs: struck through, and the RGB of a text color.

    Only what a run saves on itself is read; black and inherited colors give None.
    With `breaks`, a line break keeps the words around it apart.
    """
    runs: list[tuple[str, tuple[bool, str | None]]] = []
    for child in paragraph:
        if breaks and child.tag == A + "br":
            runs.append(("\n", (False, None)))
        text = "".join(node.text or "" for node in child.iter(A + "t"))
        properties = child.find(A + "rPr") if child.tag in {A + "r", A + "fld"} else None
        strike = properties is not None and properties.get("strike") in {
            "sngStrike",
            "dblStrike",
        }
        color = _solid_rgb(properties)
        if text:
            runs.append((text, (strike, None if color == "000000" else color)))
    return runs


def shape_label(shape: ET.Element) -> str:
    """Text of one shape on one line, for naming it."""
    return normalize_space(
        " ".join(
            "".join(text for text, _ in _paragraph_runs(paragraph, breaks=True))
            for paragraph in shape.iter(A + "p")
        )
    )


def anchor_text(
    anchor: ET.Element, cell: str | None, *, breaks: bool = False
) -> dict[str, Any] | None:
    parts = [
        (runs, fill)
        for runs, fill in (
            (_paragraph_runs(paragraph, breaks), fill)
            for paragraph, fill in _shape_paragraphs(anchor)
        )
        if normalize_space("".join(text for text, _ in runs))
    ]
    text = " / ".join(
        normalize_space("".join(text for text, _ in runs)) for runs, _ in parts
    )
    if text:
        kind = "group" if anchor.find(X + "grpSp") is not None else "shape"
        return {"cell": cell, "kind": kind, "text": text, "parts": parts}
    return None


def picture_description(picture: ET.Element) -> str:
    properties = picture.find(f"{X}nvPicPr/{X}cNvPr")
    return normalize_space(
        " ".join(
            value
            for value in (
                properties.get("title", "") if properties is not None else "",
                properties.get("descr", "") if properties is not None else "",
            )
            if value
        )
    )


def connection(connector: ET.Element) -> tuple[str | None, str | None, str]:
    props_path = f"{X}nvCxnSpPr/{X}cNvCxnSpPr/"
    start = connector.find(props_path + A + "stCxn")
    end = connector.find(props_path + A + "endCxn")
    left = start.get("id") if start is not None else None
    right = end.get("id") if end is not None else None
    line_path = f"{X}spPr/{A}ln/"
    head, tail = (connector.find(line_path + A + tag) for tag in ("headEnd", "tailEnd"))
    at_start = head is not None and head.get("type", "none") != "none"
    at_end = tail is not None and tail.get("type", "none") != "none"
    # A line without arrowheads joins the shapes, in no direction.
    arrow = "↔" if at_start and at_end else "→" if at_start or at_end else "—"
    if at_start and not at_end:
        left, right = right, left
    return left, right, arrow


def _connector_lines(root: ET.Element) -> list[str]:
    """Resolve endpoints within one drawing part, including shapes inside groups."""
    names = {}
    for shape in root.iter(X + "sp"):
        props = shape.find(f"{X}nvSpPr/{X}cNvPr")
        if props is not None and props.get("id"):
            label = normalize_space("".join(t.text or "" for t in shape.iter(A + "t")))
            names[props.get("id")] = label or props.get("name", "")

    lines = []
    for connector in root.iter(X + "cxnSp"):
        start_id, end_id, arrow = connection(connector)
        left, right = names.get(start_id), names.get(end_id)
        if not left or not right:
            continue
        lines.append(f"Connector: {left} {arrow} {right}")
    return lines


def drawing_items(
    archive: zipfile.ZipFile, sheet_part: str, root: ET.Element, *, connectors: list[str] | None = None
) -> list[dict[str, Any]]:
    """Readable text of DrawingML shapes, image alternative text and chart titles.

    A shape also has `parts`: for each paragraph with text, its runs with their marks
    and the fill of the shape that holds it (shapes of a group have their own fills).
    """
    targets = dict(
        (rel_id, target) for rel_id, _, target in relationship_entries(archive, sheet_part)
    )
    result: list[dict[str, Any]] = []
    for drawing in root.findall(S + "drawing"):
        part = targets.get(str(drawing.get(R + "id")))
        if not part or part not in archive.namelist():
            continue
        try:
            drawing_root = ET.fromstring(archive.read(part))
        except ET.ParseError:
            continue
        if connectors is not None:
            connectors.extend(_connector_lines(drawing_root))
        chart_targets = dict(
            (rel_id, target) for rel_id, _, target in relationship_entries(archive, part)
        )
        for anchor in drawing_root:
            if anchor.tag not in ANCHORS:
                continue
            cell = _anchor_cell(anchor)
            item = anchor_text(anchor, cell)
            if item:
                result.append(item)
            for picture in anchor.iter(X + "pic"):
                description = picture_description(picture)
                if description:
                    result.append({"cell": cell, "kind": "image", "text": description})
            for chart in anchor.iter(C + "chart"):
                target = chart_targets.get(str(chart.get(R + "id")))
                title = _chart_title(archive, target) if target else ""
                if title:
                    result.append({"cell": cell, "kind": "chart", "text": title})
    return result


def _chart_reference(element: ET.Element | None) -> str | None:
    """Formula of a series part, or its literal cached text when it has no formula."""
    if element is None:
        return None
    formula = element.find(f".//{C}f")
    if formula is not None and formula.text:
        return formula.text
    values = [node.text or "" for node in element.iter(C + "v")]
    return normalize_space(" ".join(values)) or None


def chart_details(
    archive: zipfile.ZipFile, sheet_part: str, root: ET.Element
) -> list[dict[str, Any]]:
    """Type, title and series ranges of each chart, for evidence without images."""
    targets = dict(
        (rel_id, target) for rel_id, _, target in relationship_entries(archive, sheet_part)
    )
    result: list[dict[str, Any]] = []
    for drawing in root.findall(S + "drawing"):
        part = targets.get(str(drawing.get(R + "id")))
        if not part or part not in archive.namelist():
            continue
        try:
            drawing_root = ET.fromstring(archive.read(part))
        except ET.ParseError:
            continue
        chart_targets = dict(
            (rel_id, target) for rel_id, _, target in relationship_entries(archive, part)
        )
        for anchor in drawing_root:
            if anchor.tag not in ANCHORS:
                continue
            for chart in anchor.iter(C + "chart"):
                target = chart_targets.get(str(chart.get(R + "id")))
                if not target or target not in archive.namelist():
                    continue
                try:
                    chart_root = ET.fromstring(archive.read(target))
                except ET.ParseError:
                    continue
                plot = chart_root.find(f"{C}chart/{C}plotArea")
                kinds = [
                    child.tag.rsplit("}", 1)[-1]
                    for child in (plot if plot is not None else [])
                    if child.tag.endswith("Chart")
                ]
                series = []
                for item in plot.iter(C + "ser") if plot is not None else []:
                    entry = {
                        "name": _chart_reference(item.find(C + "tx")),
                        "categories": _chart_reference(
                            item.find(C + "cat") if item.find(C + "cat") is not None
                            else item.find(C + "xVal")
                        ),
                        "values": _chart_reference(
                            item.find(C + "val") if item.find(C + "val") is not None
                            else item.find(C + "yVal")
                        ),
                    }
                    series.append({key: value for key, value in entry.items() if value})
                detail: dict[str, Any] = {"cell": _anchor_cell(anchor), "types": kinds}
                title = _chart_title(archive, target)
                if title:
                    detail["title"] = title
                pivot = chart_root.findtext(f"{C}pivotSource/{C}name")
                if pivot:
                    detail["pivotSource"] = pivot
                if series:
                    detail["series"] = series
                result.append(detail)
    return result
