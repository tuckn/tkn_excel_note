"""Drawing placements and connections for export only. No rendering or AI input."""

from __future__ import annotations

import hashlib
from collections import Counter
from collections.abc import Iterator
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from ..models import SheetInventory
from .cell_styles import StyleTable
from .drawing_grid import COLUMNS, POINT, ROWS, Bounds, Grid, Group, Pair, integer
from .sheet_inventory import _cells
from .sheet_parts import (
    ANCHORS,
    XL,
    A,
    C,
    R,
    S,
    V,
    X,
    _chart_title,
    _position,
    anchor_text,
    connection,
    normalize_space,
    picture_description,
    relationship_entries,
    shape_label,
)

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
OFFICE = "{urn:schemas-microsoft-com:office:office}"
KINDS = {
    X + "sp": "shape",
    X + "pic": "image",
    X + "graphicFrame": "chart",
    X + "grpSp": "group",
    X + "cxnSp": "connector",
}
STRUCTURE = {X + tag for tag in ("from", "to", "pos", "ext", "clientData", "nvGrpSpPr", "grpSpPr")}
LABELS = {"shape": "Shape", "image": "Image", "chart": "Chart", "group": "Shape group"}
READ_ERRORS = (ValueError, ET.ParseError, LookupError, OverflowError, RecursionError)


def _rounded(value: float) -> float | int:
    rounded = round(value, 2)
    return int(rounded) if rounded.is_integer() else rounded


def _short(text: str) -> str:
    return text[:40] + "…" if len(text) > 40 else text


@dataclass
class Drawing:
    kind: str
    identifier: str | None
    bounds: Bounds
    hidden: bool
    name: str | None = None
    parent: str | None = None
    text: str = ""
    rotation: int | None = None
    part: str | None = None
    edge: tuple[str | None, str | None, str] | None = None

    @property
    def position(self) -> Pair:
        col, row = self.bounds.first or (COLUMNS, ROWS)
        return row, col

    def label(self, counts: Counter[str]) -> str:
        cell = self.bounds.cell
        if self.kind == "shape" and self.text:
            return self.text + (f" ({cell})" if cell and counts[self.text] > 1 else "")
        where = f" at {cell}" if cell else ""
        return f"[{LABELS[self.kind]}{where}]"

    def record(self, archive: ZipFile, hashes: dict[str, str]) -> dict[str, Any]:
        values: dict[str, Any] = {
            "kind": self.kind,
            "id": self.identifier,
            "name": self.name,
            "range": self.bounds.area,
            "hidden": self.hidden or None,
            "group": self.parent,
            "text": _short(self.text),
        }
        if self.bounds.size:
            values["width"], values["height"] = (
                _rounded(length / POINT) for length in self.bounds.size
            )
        if self.rotation is not None:
            values["rotation"] = _rounded(self.rotation / 60000)
        if self.part:
            if self.part not in hashes:
                try:
                    with archive.open(self.part) as stream:
                        digest = hashlib.sha256()
                        while chunk := stream.read(1024 * 1024):
                            digest.update(chunk)
                        hashes[self.part] = digest.hexdigest()
                except (*READ_ERRORS, BadZipFile):
                    hashes[self.part] = ""
            if hashes[self.part]:
                values.update(part=self.part, sha256=hashes[self.part])
        if self.edge:
            values["from"], values["to"], values["arrow"] = self.edge
        return {key: value for key, value in values.items() if value is not None and value != ""}


@dataclass
class Drawings:
    items: list[dict[str, Any]] = field(default_factory=list)  # Markdown, one group per anchor
    objects: list[Drawing] = field(default_factory=list)  # JSONL, including group members
    unknown: bool = False
    corners: list[Pair] = field(default_factory=list)

    def include(self, bounds: Bounds) -> None:
        if bounds.first is None or bounds.last is None:
            self.unknown = True
        else:
            self.corners.extend((bounds.first, bounds.last))

    def area(self, content: str | None, archive: ZipFile, root: ET.Element) -> str | None:
        if (
            content is None
            and root.tag == S + "worksheet"
            and root.find(MC + "AlternateContent") is not None
        ):
            # Inventory deliberately skips sheets with alternate content. Read ordinary
            # cells for this export-only column without changing inventory or AI input.
            cells = SheetInventory()
            try:
                _cells(root, archive, cells)
            except READ_ERRORS:
                return None
            content = cells.content_range
        if self.unknown or content is None:
            return None
        corners = self.corners.copy()
        if content:
            for ref in content.split(":"):
                point = _position(ref)
                if point is None:
                    return None
                corners.append((point[1] - 1, point[0] - 1))
        if not corners:
            return ""
        cols, rows = zip(*corners, strict=True)
        return Bounds((min(cols), min(rows)), (max(cols), max(rows))).area

    def connectors(self) -> list[str]:
        counts = Counter(item.text for item in self.objects if item.kind == "shape")
        targets: dict[str, Drawing | None] = {}
        for item in self.objects:
            key = item.identifier
            if key:
                # An ambiguous ID must never silently connect two unrelated shapes.
                targets[key] = None if key in targets or item.edge else item
        edges = []
        for item in self.objects:
            if not item.edge or item.hidden:
                continue
            start, end, arrow = item.edge
            left, right = targets.get(start or ""), targets.get(end or "")
            if left and right:
                edges.append((left, right, arrow))
        edges.sort(key=lambda edge: (edge[0].position, edge[1].position))
        return [
            f"{left.label(counts)} {arrow} {right.label(counts)}" for left, right, arrow in edges
        ]


def _transform(node: ET.Element) -> ET.Element | None:
    if node.tag == X + "graphicFrame":
        return node.find(X + "xfrm")
    prop = "grpSpPr" if node.tag == X + "grpSp" else "spPr"
    return node.find(f"{X}{prop}/{A}xfrm")


def _read_anchor(
    archive: ZipFile, anchor: ET.Element, grid: Grid, targets: dict[str, str], result: Drawings
) -> None:
    bounds = grid.anchor(anchor)
    item = anchor_text(anchor, bounds.cell, breaks=True)
    if item:
        result.items.append(item)
    pictures, charts = [], []
    unnamed = 0

    def visit(container: ET.Element, parent: Drawing | None, group: Group | None) -> None:
        nonlocal unnamed
        for node in container:
            if node.tag in STRUCTURE:
                continue
            kind = KINDS.get(node.tag)
            if not kind:
                if parent is None and _visible(node):
                    result.include(bounds)
                # Older notes found captions even inside unsupported wrappers.
                for pic in node.iter(X + "pic"):
                    if description := picture_description(pic):
                        pictures.append(description)
                for chart_node in node.iter(C + "chart"):
                    target = targets.get(chart_node.get(R + "id", ""))
                    if target and (title := _chart_title(archive, target)):
                        charts.append((title, bounds))
                continue
            prop = node.find(f"*/{X}cNvPr")
            attrs = prop.attrib if prop is not None else {}
            hidden = attrs.get("hidden") in {"1", "true"} or bool(parent and parent.hidden)
            transform = _transform(node)
            place = bounds
            if parent:
                place = group.child(grid, transform) if group else Bounds()
                if not hidden and place.first and place.last:
                    # A turned member can reach beyond the box of its group.
                    result.include(place)
            elif not hidden:
                result.include(bounds)
            rotation = integer(transform.get("rot")) if transform is not None else None
            obj = Drawing(
                kind,
                attrs.get("id"),
                place,
                hidden,
                attrs.get("name"),
                parent.identifier if parent else None,
                rotation=rotation,
            )
            if kind == "chart" and node.find(f".//{C}chart") is None:
                continue  # Its anchor still counts even if we cannot read this graphic frame.
            result.objects.append(obj)
            if kind == "group":
                nested = Group.read(transform, place, group) if parent is None or group else None
                visit(node, obj, nested)
            elif kind == "connector":
                obj.edge = connection(node)
            elif kind == "shape":
                obj.text = _short(shape_label(node))
            elif kind == "image":
                blip = node.find(f".//{A}blip")
                if blip is not None:
                    obj.part = targets.get(blip.get(R + "embed", ""))
                obj.text = picture_description(node)
                if obj.text:
                    pictures.append(obj.text)
                elif not hidden:
                    unnamed += 1
            else:
                chart = node.find(f".//{C}chart")
                target = targets.get(chart.get(R + "id", "")) if chart is not None else None
                obj.text = _chart_title(archive, target) if target else ""
                if obj.text or not hidden:
                    charts.append((obj.text, place))

    visit(anchor, None, None)
    for text in pictures:
        result.items.append(dict(kind="image", text=text, cell=bounds.cell, area=bounds.area))
    if unnamed:
        result.items.append(
            dict(kind="image", text="", cell=bounds.cell, area=bounds.area, count=unnamed)
        )
    for text, place in charts:
        result.items.append(dict(kind="chart", text=text, cell=place.cell, area=place.area))


def _branch(wrapper: ET.Element) -> ET.Element | None:
    """Use the first Choice or, only when absent, its Fallback."""
    choice = wrapper.find(MC + "Choice")
    return choice if choice is not None else wrapper.find(MC + "Fallback")


def _selected(container: ET.Element) -> Iterator[ET.Element]:
    for child in container:
        if child.tag != MC + "AlternateContent":
            yield child
            continue
        branch = _branch(child)
        if branch is None or not len(branch):
            yield child
        else:
            yield from _selected(branch)


def _visible(node: ET.Element) -> bool:
    """An unknown kind still occupies space unless explicitly hidden."""
    if node.tag == MC + "AlternateContent":
        branch = _branch(node)
        if branch is not None and len(branch):
            return any(_visible(child) for child in _selected(branch))
    properties = node.find(f"*/{X}cNvPr")
    return properties is None or properties.get("hidden") not in {"1", "true"}


def _alternate_ranges(wrapper: ET.Element, grid: Grid, result: Drawings) -> None:
    """An alternate drawing contributes its placement only, never new content."""
    branch = _branch(wrapper)
    if branch is None or not len(branch):
        result.unknown = True
        return
    for anchor in _selected(branch):
        if anchor.tag not in ANCHORS:
            result.unknown = True
            continue
        objects = [node for node in _selected(anchor) if node.tag not in STRUCTURE]
        if not objects or any(_visible(node) for node in objects):
            result.include(grid.anchor(anchor))


@dataclass
class _Placements:
    """A control or OLE object can have both a worksheet and a VML representation."""

    located: set[str] = field(default_factory=set)
    missing: set[str] = field(default_factory=set)

    def add(self, result: Drawings, key: str, bounds: Bounds, hidden: bool = False) -> None:
        key = key.removeprefix("_x0000_s")
        if hidden or (bounds.first is not None and bounds.last is not None):
            if not hidden:
                result.include(bounds)
            if key:
                self.located.add(key)
        elif key:
            self.missing.add(key)
        else:
            result.unknown = True


def _worksheet_objects(
    container: ET.Element, grid: Grid, result: Drawings, placements: _Placements
) -> None:
    for node in _selected(container):
        if node.tag not in {S + "control", S + "oleObject"}:
            result.unknown = True
            continue
        anchor = next((a for prop in _selected(node) for a in prop.findall("{*}anchor")), None)
        bounds = grid.anchor(anchor) if anchor is not None else Bounds()
        placements.add(result, node.get("shapeId", ""), bounds)


def _legacy(root: ET.Element, result: Drawings, placements: _Placements) -> None:
    """VML comment boxes are comments. Preserve the existing separate legacy text lines."""
    for node in root.iter(V + "shape"):
        data = node.find(XL + "ClientData")
        if data is not None and data.get("ObjectType") == "Note":
            continue
        raw = data.findtext(XL + "Anchor", "") if data is not None else ""
        values = [integer(n) for n in raw.split(",")]
        bounds = Bounds()
        if len(values) == 8 and all(n is not None and n >= 0 for n in values):
            x, _, y, _, end_x, dx, end_y, dy = (int(n) for n in raw.split(","))
            if x <= end_x < COLUMNS and y <= end_y < ROWS:
                bounds = Bounds((x, y), (max(x, end_x - (dx == 0)), max(y, end_y - (dy == 0))))
        hidden = "visibility:hidden" in node.get("style", "").replace(" ", "")
        key = node.get(OFFICE + "spid") or node.get("id") or ""
        placements.add(result, key, bounds, hidden)
        box = node.find(V + "textbox")
        text = normalize_space(" ".join(box.itertext())) if box is not None else ""
        result.objects.append(Drawing("shape", node.get("id"), bounds, hidden, text=_short(text)))


def read_drawings(archive: ZipFile, part: str, root: ET.Element, styles: StyleTable) -> Drawings:
    result = Drawings()
    objects = []
    refs = []
    for node in _selected(root):
        if node.tag == MC + "AlternateContent":
            result.unknown = True
        elif node.tag in {S + "oleObjects", S + "controls"}:
            objects.append(node)
        elif node.tag in {S + "drawing", S + "legacyDrawing"}:
            refs.append(node)
    if not refs and not objects:
        return result
    grid = Grid(root, styles)
    placements = _Placements()
    for container in objects:
        _worksheet_objects(container, grid, result, placements)
    try:
        paths = {key: path for key, _, path in relationship_entries(archive, part)}
    except READ_ERRORS:
        result.unknown = True
        return result
    for ref in refs:
        try:
            path = paths[ref.get(R + "id", "")]
            drawing = ET.fromstring(archive.read(path))
            if ref.tag == S + "legacyDrawing":
                _legacy(drawing, result, placements)
                continue
            if drawing.tag != X + "wsDr":
                result.unknown = True
        except READ_ERRORS:
            result.unknown = True
            continue
        try:
            targets = {key: target for key, _, target in relationship_entries(archive, path)}
        except READ_ERRORS:
            targets = {}  # The anchors and shape text do not depend on image relationships.
        for anchor in drawing:
            try:
                if anchor.tag == MC + "AlternateContent":
                    _alternate_ranges(anchor, grid, result)
                elif anchor.tag in ANCHORS:
                    _read_anchor(archive, anchor, grid, targets, result)
                else:
                    result.unknown = True
            except READ_ERRORS:
                result.unknown = True
    if placements.missing - placements.located:
        result.unknown = True
    return result
