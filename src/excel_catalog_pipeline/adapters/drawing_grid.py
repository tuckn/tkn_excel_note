"""Locate DrawingML anchors and grouped objects on the saved worksheet grid."""

from __future__ import annotations

from bisect import bisect_right
from contextlib import suppress
from dataclasses import dataclass
from math import ceil, cos, radians, sin
from xml.etree import ElementTree as ET

from .cell_styles import StyleTable
from .sheet_parts import A, S, X, cell_ref

POINT = 12700  # English Metric Units
PIXEL = 9525  # 96 dpi
COLUMNS, ROWS = 16384, 1048576
Pair = tuple[int, int]  # column and row, or x and y, zero based


def integer(value: str | None) -> int | None:
    try:
        number = int(value or "")
        return number if abs(number) < 2**63 else None
    except ValueError:
        return None


def _number(value: str) -> float:
    number = float(value)
    if not 0 <= number <= 1_000_000:
        raise ValueError("Invalid grid size")
    return number


# Width of a digit in ems. They give the widths measured in Excel at 96 dpi with 9 to 12
# points; other fonts get the width of Calibri.
DIGIT_EMS = {
    "メイリオ": 0.62,
    "meiryo": 0.62,
    "meiryo ui": 0.62,
    "游ゴシック": 0.555,
    "yu gothic": 0.555,
    "yu gothic ui": 0.555,
    "游明朝": 0.555,
    "yu mincho": 0.555,
    "noto sans jp": 0.555,
    "century gothic": 0.555,
    "arial": 0.555,
    "segoe ui": 0.54,
    "biz udpゴシック": 0.75,
    "biz udpgothic": 0.75,
}
# Digits of these are half of the font size in whole pixels.
HALF_WIDTH_FONTS = {
    "ｍｓ ゴシック",
    "ms gothic",
    "ｍｓ ｐゴシック",
    "ms pgothic",
    "ｍｓ 明朝",
    "ms mincho",
    "ｍｓ ｐ明朝",
    "ms pmincho",
    "biz udゴシック",
    "biz udgothic",
}


def _digit_width(styles: StyleTable) -> int:
    """Pixels of the widest digit of the Normal font, without needing the font itself."""
    name, size = styles.normal_font()
    try:
        points = _number(size)
    except ValueError:
        points = 11
    pixels = (points if 0 < points <= 409 else 11) * 96 / 72
    name = name.casefold()
    if name in HALF_WIDTH_FONTS:
        return max(1, (round(pixels) + 1) // 2)
    return max(1, round(DIGIT_EMS.get(name, 0.507) * pixels))


class _Axis:
    """Runs of equal size. Both lookups cost O(log runs), even for the last row."""

    def __init__(self, changes: dict[int, int], limit: int):
        self.starts = sorted(changes)
        self.sizes = [changes[i] for i in self.starts]
        self.offsets = [0]
        for i, start in enumerate(self.starts):
            end = self.starts[i + 1] if i + 1 < len(self.starts) else limit
            self.offsets.append(self.offsets[-1] + (end - start) * self.sizes[i])

    def offset(self, index: int) -> int:
        run = bisect_right(self.starts, index) - 1
        return self.offsets[run] + (index - self.starts[run]) * self.sizes[run]

    def index(self, offset: int) -> int:
        if not 0 <= offset < self.offsets[-1]:
            raise ValueError("Outside worksheet")
        run = bisect_right(self.offsets, offset) - 1
        return self.starts[run] + (offset - self.offsets[run]) // self.sizes[run]


def _axes(root: ET.Element, digit: int) -> tuple[_Axis, _Axis]:
    fmt = root.find(S + "sheetFormatPr")
    attrs = fmt.attrib if fmt is not None else {}

    def width(value: str) -> int:
        return int((_number(value) * 256 + 128 // digit) * digit / 256) * PIXEL

    if "defaultColWidth" in attrs:
        default = width(attrs["defaultColWidth"])
    else:
        # baseColWidth excludes padding. Round the padded standard width up to 8 pixels.
        default = ceil((_number(attrs.get("baseColWidth", "8")) * digit + 5) / 8) * 8 * PIXEL
    columns = {0: default}
    for col in root.findall(f"{S}cols/{S}col"):
        left, right = int(col.get("min", "")) - 1, int(col.get("max", ""))
        if not 0 <= left < right <= COLUMNS:
            raise ValueError("Invalid column span")
        size = width(col.attrib["width"]) if "width" in col.attrib else default
        columns[left] = 0 if col.get("hidden") in {"1", "true"} else size
        if right < COLUMNS:
            columns.setdefault(right, default)

    height = round(_number(attrs.get("defaultRowHeight", "15")) * POINT)
    default = 0 if attrs.get("zeroHeight") in {"1", "true"} else height
    rows = {0: default}
    number = 0
    for row in root.findall(f"{S}sheetData/{S}row"):
        number = int(row.get("r", str(number + 1)))
        if not 1 <= number <= ROWS:
            raise ValueError("Invalid row")
        if default and "ht" not in row.attrib and "hidden" not in row.attrib:
            continue  # With zeroHeight, a saved row that is not hidden is shown.
        size = round(_number(row.attrib["ht"]) * POINT) if "ht" in row.attrib else height
        rows[number - 1] = 0 if row.get("hidden") in {"1", "true"} else size
        if number < ROWS:
            rows.setdefault(number, default)
    return _Axis(columns, COLUMNS), _Axis(rows, ROWS)


def pair(node: ET.Element | None, *, extent: bool = False) -> Pair | None:
    if node is None:
        return None
    x = integer(node.get("cx" if extent else "x"))
    y = integer(node.get("cy" if extent else "y"))
    if x is None or y is None or (extent and min(x, y) < 0):
        return None
    return x, y


def _marker(node: ET.Element | None) -> tuple[Pair | None, Pair | None]:
    if node is None:
        return None, None
    col = integer(node.findtext("{*}col"))
    row = integer(node.findtext("{*}row"))
    if col is None or row is None or not (0 <= col < COLUMNS and 0 <= row < ROWS):
        return None, None
    x = integer(node.findtext("{*}colOff", "0"))
    y = integer(node.findtext("{*}rowOff", "0"))
    # Excel sometimes saves -1 at a boundary, including the bottom-right corner.
    return (col, row), None if x is None or y is None else (max(0, x), max(0, y))


@dataclass(frozen=True)
class Bounds:
    first: Pair | None = None
    last: Pair | None = None
    origin: Pair | None = None
    size: Pair | None = None

    @property
    def cell(self) -> str:
        return cell_ref(*self.first) if self.first else ""

    @property
    def area(self) -> str:
        if not self.first or not self.last or self.first == self.last:
            return self.cell
        return self.cell + ":" + cell_ref(*self.last)


class Grid:
    def __init__(self, root: ET.Element, styles: StyleTable):
        self.axes: tuple[_Axis, _Axis] | None = None
        # Even when a width or height is corrupt, explicit markers remain usable.
        with suppress(ValueError):
            self.axes = _axes(root, _digit_width(styles))

    def _point(self, cell: Pair, offset: Pair) -> Pair | None:
        if self.axes is None:
            return None
        return self.axes[0].offset(cell[0]) + offset[0], self.axes[1].offset(cell[1]) + offset[1]

    def locate(self, origin: Pair | None, size: Pair | None, first: Pair | None = None) -> Bounds:
        if self.axes is None or origin is None:
            return Bounds(first, None, origin, size)
        cols, rows = self.axes
        x, y = origin
        try:
            if size:
                # The last occupied EMU lies just before an exact cell boundary.
                last = cols.index(x + max(0, size[0] - 1)), rows.index(y + max(0, size[1] - 1))
                # A turned object can begin before the sheet; what is on the sheet counts.
                x, y = max(0, x), max(0, y)
            first = first or (cols.index(x), rows.index(y))
            if size:
                return Bounds(first, last, origin, size)
        except ValueError:
            pass
        return Bounds(first, None, origin, size)

    def anchor(self, anchor: ET.Element) -> Bounds:
        size = pair(anchor.find(X + "ext"), extent=True)
        if anchor.tag == X + "absoluteAnchor":
            return self.locate(pair(anchor.find(X + "pos")), size)
        # Worksheet control anchors use spreadsheet tags around DrawingML markers.
        first, offset = _marker(anchor.find("{*}from"))
        if not first:
            return Bounds()
        origin = self._point(first, offset) if offset else None
        if anchor.tag == X + "oneCellAnchor":
            return self.locate(origin, size, first)
        end, delta = _marker(anchor.find("{*}to"))
        if not end or not delta or end[0] < first[0] or end[1] < first[1]:
            return Bounds(first, None, origin)
        last = (max(first[0], end[0] - (delta[0] == 0)), max(first[1], end[1] - (delta[1] == 0)))
        corner = self._point(end, delta)
        # Measured sizes can disagree with the markers, e.g. across hidden columns.
        # Only the size is uncertain in that case; the saved cells still define the area.
        size = None
        if corner and origin and corner[0] >= origin[0] and corner[1] >= origin[1]:
            size = corner[0] - origin[0], corner[1] - origin[1]
        return Bounds(first, last, origin, size)


@dataclass(frozen=True)
class Group:
    """A local origin and two unit vectors expressed in worksheet EMUs.

    Compose the transform once per group, so locating a child takes the same
    work at any depth. Keep fractional units until the final grid lookup.
    """

    origin: tuple[float, float]
    horizontal: tuple[float, float]
    vertical: tuple[float, float]

    def point(self, x: float, y: float) -> tuple[float, float]:
        return (
            self.origin[0] + x * self.horizontal[0] + y * self.vertical[0],
            self.origin[1] + x * self.horizontal[1] + y * self.vertical[1],
        )

    @classmethod
    def read(
        cls, transform: ET.Element | None, bounds: Bounds, parent: Group | None = None
    ) -> Group | None:
        if transform is None:
            return None
        offset = pair(transform.find(A + "off"))
        size = pair(transform.find(A + "ext"), extent=True)
        if parent is None:
            size = size or bounds.size
            if bounds.origin and bounds.size and size:
                # Excel saves the anchor of a group turned by 90 degrees as the turned box,
                # and the transform as the box before it. Both have the same centre.
                offset = (
                    bounds.origin[0] + (bounds.size[0] - size[0]) // 2,
                    bounds.origin[1] + (bounds.size[1] - size[1]) // 2,
                )
            else:
                offset = bounds.origin or offset
            parent = cls((0, 0), (1, 0), (0, 1))
        start = pair(transform.find(A + "chOff"))
        extent = pair(transform.find(A + "chExt"), extent=True)
        if not offset or not size or not start or not extent:
            return None

        # Scale about chOff, then flip and rotate about the group's centre.
        angle = radians((integer(transform.get("rot")) or 0) / 60000)
        c, s = cos(angle), sin(angle)
        sx = size[0] / extent[0] if extent[0] else 1.0
        sy = size[1] / extent[1] if extent[1] else 1.0
        if transform.get("flipH") in {"1", "true"}:
            sx = -sx
        if transform.get("flipV") in {"1", "true"}:
            sy = -sy
        x = (start[0] + extent[0] / 2) * sx
        y = (start[1] + extent[1] / 2) * sy
        origin = parent.point(
            offset[0] + size[0] / 2 - c * x + s * y,
            offset[1] + size[1] / 2 - s * x - c * y,
        )
        u, v = parent.horizontal, parent.vertical
        return cls(
            origin,
            (sx * (c * u[0] + s * v[0]), sx * (c * u[1] + s * v[1])),
            (sy * (c * v[0] - s * u[0]), sy * (c * v[1] - s * u[1])),
        )

    def child(self, grid: Grid, transform: ET.Element | None) -> Bounds:
        if transform is None:
            return Bounds()
        offset = pair(transform.find(A + "off"))
        size = pair(transform.find(A + "ext"), extent=True)
        if offset is None:
            return Bounds()
        if size is None:
            x, y = self.point(*offset)
            return grid.locate((round(x), round(y)), None)
        # The saved box is that of the object before it is turned about its own centre.
        angle = radians((integer(transform.get("rot")) or 0) / 60000)
        c, s = cos(angle), sin(angle)
        x, y = offset[0] + size[0] / 2, offset[1] + size[1] / 2
        corners = [
            self.point(x + c * dx - s * dy, y + s * dx + c * dy)
            for dx in (-size[0] / 2, size[0] / 2)
            for dy in (-size[1] / 2, size[1] / 2)
        ]
        xs, ys = zip(*corners, strict=True)
        left, top = round(min(xs)), round(min(ys))
        return grid.locate((left, top), (round(max(xs)) - left, round(max(ys)) - top))
