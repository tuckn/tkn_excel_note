"""Resolve saved cell styles for readable values, AI evidence and sheet fingerprints."""

from __future__ import annotations

import colorsys
import copy
import hashlib
import re
import zipfile
from collections.abc import Iterable
from datetime import datetime, timedelta
from typing import Any
from xml.etree import ElementTree as ET

from .sheet_parts import relationship_entries

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
THEME_PATH = "xl/theme/theme1.xml"
# Order of a color's theme attribute; the first four are not in the order of the theme part.
THEME_SLOTS = (
    "lt1",
    "dk1",
    "lt2",
    "dk2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)
# Default palette of a color's indexed attribute; 64 and above are system colors.
INDEXED_COLORS = re.findall(
    r"[0-9A-F]{6}",
    "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF "
    "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF "
    "800000 008000 000080 808000 800080 008080 C0C0C0 808080 "
    "9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF "
    "000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF "
    "00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 "
    "3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 "
    "003366 339966 003300 333300 993300 993366 333399 333333",
)
# Theme colors of ordinary text and of hyperlinks, which do not mark a revision.
PLAIN_THEME_COLORS = {"1", "10", "11"}

# Built-in number formats that display dates or times (including East Asian locales).
BUILTIN_DATE_IDS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))
BUILTIN_CODES = {
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    12: "# ?/?",
    13: "# ??/??",
    14: "m/d/yyyy",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "m/d/yyyy h:mm",
    37: "#,##0 ;(#,##0)",
    38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)",
    40: "#,##0.00;[Red](#,##0.00)",
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mmss.0",
    48: "##0.0E+0",
    49: "@",
}
_DATE_EPOCH = datetime(1899, 12, 30)
_DATE_EPOCH_1904 = datetime(1904, 1, 1)


def _children(root: ET.Element | None, name: str) -> list[ET.Element]:
    container = root.find(S + name) if root is not None else None
    return list(container) if container is not None else []


def _strip_format(code: str) -> str:
    """Remove literals, padding and bracketed tags that never decide date-ness."""
    code = re.sub(r'"[^"]*"', "", code)
    code = re.sub(r"\\.|_.|\*.", "", code)
    return re.sub(r"\[[^\]]*\]", "", code)


_CONDITION = re.compile(r"\[(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)\]")


def _sections(code: str) -> list[str]:
    """Split a format at semicolons outside quotes, escapes and brackets."""
    parts: list[str] = []
    current: list[str] = []
    quoted = bracket = escaped = False
    for char in code:
        if escaped:
            escaped = False
        elif char == "\\" and not quoted:
            escaped = True
        elif char == '"':
            quoted = not quoted
        elif not quoted and char == "[":
            bracket = True
        elif not quoted and char == "]":
            bracket = False
        elif char == ";" and not quoted and not bracket:
            parts.append("".join(current))
            current = []
            continue
        current.append(char)
    parts.append("".join(current))
    return parts


def _matches(value: float, operator: str, limit: float) -> bool:
    return {
        "<": value < limit,
        "<=": value <= limit,
        ">": value > limit,
        ">=": value >= limit,
        "=": value == limit,
        "<>": value != limit,
    }[operator]


def applied_section(code: str, value: float) -> str:
    """The section Excel uses for a number: conditions first, else positive;negative;zero."""
    numeric = _sections(code)[:3]
    conditions = [_CONDITION.search(section) for section in numeric]
    if any(conditions):
        for section, condition in zip(numeric, conditions, strict=True):
            if condition and _matches(value, condition.group(1), float(condition.group(2))):
                return section
        remaining = [s for s, c in zip(numeric, conditions, strict=True) if c is None]
        return remaining[0] if remaining else numeric[-1]
    if value > 0 or len(numeric) == 1:
        return numeric[0]
    if value < 0:
        return numeric[1]
    return numeric[2] if len(numeric) > 2 else numeric[0]


def format_kind(number_format_id: int, code: str | None, value: float | None = None) -> str:
    """Classify a number format as number, date, time, datetime or duration."""
    if code is not None and value is not None:
        code = applied_section(code, value)
    if code is None:
        if number_format_id in BUILTIN_DATE_IDS:
            if number_format_id in {18, 19, 20, 21, 45, 47} or 32 <= number_format_id <= 35:
                return "time"
            if number_format_id == 46:
                return "duration"
            return "datetime" if number_format_id == 22 else "date"
        return "number"
    if re.search(r"\[(?:h+|m+|s+)\]", code, re.IGNORECASE):
        return "duration"
    stripped = _strip_format(code).lower()
    if not stripped or stripped == "general" or "general" in stripped:
        return "number"
    has_date = bool(re.search(r"[ydg]", stripped))
    has_time = bool(re.search(r"[hs]", stripped))
    if not has_date and "m" in stripped and not has_time:
        has_date = True
    if has_date and has_time:
        return "datetime"
    if has_date:
        return "date"
    if has_time:
        return "time"
    return "number"


def serial_text(value: str, kind: str, *, date1904: bool = False) -> str | None:
    """Show an Excel date serial in ISO form; return None when it is not a valid serial."""
    try:
        serial = float(value)
    except ValueError:
        return None
    if kind not in {"date", "time", "datetime"} or serial < 0 or serial >= 2958466:
        return None
    if date1904:
        moment = _DATE_EPOCH_1904 + timedelta(days=serial)
    else:
        # Excel's 1900 system counts a nonexistent 1900-02-29 (serial 60).
        moment = _DATE_EPOCH + timedelta(days=serial + (1 if serial < 61 else 0))
    moment = moment.replace(microsecond=0) + timedelta(
        seconds=round(moment.microsecond / 1_000_000)
    )
    if kind == "time" or (kind == "datetime" and serial < 1):
        return moment.strftime("%H:%M:%S" if moment.second else "%H:%M")
    if kind == "datetime" and (moment.hour or moment.minute or moment.second):
        return moment.strftime("%Y-%m-%d %H:%M:%S" if moment.second else "%Y-%m-%d %H:%M")
    return moment.strftime("%Y-%m-%d")


def number_text(value: str) -> str:
    """Use the shortest decimal that Excel itself would show for a stored double."""
    try:
        number = float(value)
    except ValueError:
        return value
    if number != number or number in {float("inf"), float("-inf")}:
        return value
    return format(number, ".15g")


def _color(element: ET.Element | None) -> str | None:
    if element is None:
        return None
    if element.get("rgb"):
        rgb = element.get("rgb", "")
        return "#" + rgb[-6:].upper()
    if element.get("theme") is not None:
        tint = element.get("tint")
        suffix = ""
        if tint:
            try:
                suffix = f"{float(tint):+.2f}"
            except ValueError:
                suffix = ""
        return f"theme{element.get('theme')}{suffix}"
    if element.get("indexed") is not None:
        return f"indexed{element.get('indexed')}"
    return None


def _hex(value: str | None) -> str | None:
    text = (value or "")[-6:].upper()
    return text if re.fullmatch(r"[0-9A-F]{6}", text) else None


def _hue(rgb: str | None) -> tuple[float, float, float] | None:
    """Hue in degrees, saturation and brightness (both 0 to 1) of six hex digits."""
    if rgb is None or not re.fullmatch(r"[0-9A-Fa-f]{6}", rgb):
        return None
    red, green, blue = (int(rgb[index : index + 2], 16) / 255 for index in (0, 2, 4))
    hue, saturation, value = colorsys.rgb_to_hsv(red, green, blue)
    return hue * 360, saturation, value


# Editors mark what they changed or want noticed in vivid red text and on a vivid
# yellow fill. Dull reds, pale yellows and every other color are mostly decoration.


def is_red(rgb: str | None) -> bool:
    """Vivid red, such as FF0000 or C00000; not a dull red (9B4043) or an orange (FF6600)."""
    color = _hue(rgb)
    if color is None:
        return False
    hue, saturation, value = color
    return min(hue, 360 - hue) <= 12 and saturation >= 0.85 and value >= 0.6


def is_yellow(rgb: str | None) -> bool:
    """Vivid yellow, such as FFFF00; not a pale yellow (FFFF99) or a gold (FFC000)."""
    color = _hue(rgb)
    if color is None:
        return False
    hue, saturation, value = color
    return 50 <= hue <= 65 and saturation >= 0.85 and value >= 0.9


def _tinted(rgb: str, tint: float) -> str:
    """Lighten (tint above 0) or darken a color by its luminance, as Excel does."""
    red, green, blue = (int(rgb[index : index + 2], 16) / 255 for index in (0, 2, 4))
    hue, light, saturation = colorsys.rgb_to_hls(red, green, blue)
    light = light * (1 + tint) if tint < 0 else light * (1 - tint) + tint
    parts = colorsys.hls_to_rgb(hue, min(1.0, max(0.0, light)), saturation)
    return "".join(f"{round(part * 255):02X}" for part in parts)


class Palette:
    """Turn a saved color (RGB, theme with tint, or indexed) into six RGB hex digits."""

    def __init__(self, theme: ET.Element | None = None, indexed: ET.Element | None = None) -> None:
        self.theme: dict[str, str] = {}
        scheme = theme.find(f"{A}themeElements/{A}clrScheme") if theme is not None else None
        for slot in scheme if scheme is not None else []:
            color = slot.find(A + "srgbClr")
            system = slot.find(A + "sysClr")
            value = _hex(
                color.get("val")
                if color is not None
                else system.get("lastClr")
                if system is not None
                else None
            )
            if value:
                self.theme[slot.tag.removeprefix(A)] = value
        custom = [_hex(item.get("rgb")) for item in indexed] if indexed is not None else []
        self.indexed = [
            (custom[index] if index < len(custom) else None) or default
            for index, default in enumerate(INDEXED_COLORS)
        ]

    def rgb(self, element: ET.Element | None) -> str | None:
        """Six hex digits, or None for an automatic or unknown color."""
        if element is None:
            return None
        value = _hex(element.get("rgb")) if element.get("rgb") else None
        theme = element.get("theme") or ""
        if value is None and theme.isdigit() and int(theme) < len(THEME_SLOTS):
            value = self.theme.get(THEME_SLOTS[int(theme)])
        indexed = element.get("indexed") or ""
        if value is None and indexed.isdigit() and int(indexed) < len(self.indexed):
            value = self.indexed[int(indexed)]
        if value is None:
            return None
        try:
            tint = float(element.get("tint", "0"))
        except ValueError:
            tint = 0.0
        return _tinted(value, max(-1.0, min(1.0, tint))) if tint else value


def element_bytes(element: ET.Element) -> bytes:
    """The element as XML, without the text that follows it (`tail`).

    Line breaks between saved elements are formatting, not content.
    """
    tail = element.tail
    element.tail = None
    try:
        return ET.tostring(element)
    finally:
        element.tail = tail


class StyleTable:
    """Saved style definitions from xl/styles.xml; missing parts resolve to defaults."""

    def __init__(self, root: ET.Element | None, theme: ET.Element | None = None) -> None:
        self.number_formats = {
            int(item.get("numFmtId", "-1")): item.get("formatCode", "")
            for item in _children(root, "numFmts")
            if item.get("numFmtId", "").isdigit()
        }
        self.fonts = _children(root, "fonts")
        self.fills = _children(root, "fills")
        self.borders = _children(root, "borders")
        self.cell_xfs = _children(root, "cellXfs")
        self.style_xfs = _children(root, "cellStyleXfs")
        self.cell_styles = _children(root, "cellStyles")
        self.dxfs = _children(root, "dxfs")
        self.theme = theme
        colors = root.find(S + "colors") if root is not None else None
        indexed = colors.find(S + "indexedColors") if colors is not None else None
        table_styles = root.find(S + "tableStyles") if root is not None else None
        # Recently used colors change with editing alone; only the palette affects display.
        self.shared = [item for item in (indexed, table_styles) if item is not None]
        self.table_style_dxfs = dxf_references(table_styles) if table_styles is not None else set()
        self.palette = Palette(theme, indexed)
        self._marks: dict[int, tuple[bool, str | None]] = {}
        self._fills: dict[int, str | None] = {}
        self._kinds: dict[int, str] = {}
        self._descriptions: dict[int, dict[str, Any]] = {}
        self._tokens: dict[int, str] = {}

    @classmethod
    def read(cls, archive: zipfile.ZipFile) -> StyleTable:
        def part(name: str) -> ET.Element | None:
            try:
                return ET.fromstring(archive.read(name))
            except (KeyError, ET.ParseError):
                return None

        # The workbook names its theme part; the usual path is the fallback.
        themes = [
            target
            for _, kind, target in relationship_entries(archive, "xl/workbook.xml")
            if kind.endswith("/theme")
        ]
        return cls(part("xl/styles.xml"), part(themes[0] if themes else THEME_PATH))

    def _color_text(self, element: ET.Element | None) -> str | None:
        """`#RRGGBB` where the color resolves; otherwise how it was saved (theme or index)."""
        rgb = self.palette.rgb(element)
        return "#" + rgb if rgb else _color(element)

    def font_marks(self, font: ET.Element | None) -> tuple[bool, str | None]:
        """Whether a font or text run is struck through, and the RGB of an unusual text color.

        Automatic and black text, the theme's text color and hyperlink colors give None.
        """
        if font is None:
            return False, None
        node = font.find(S + "strike")
        strike = node is not None and node.get("val", "1") not in {"0", "false"}
        color = font.find(S + "color")
        if color is None or (color.get("theme") in PLAIN_THEME_COLORS and not color.get("tint")):
            return strike, None
        rgb = self.palette.rgb(color)
        return strike, None if rgb in {None, "000000"} else rgb

    def marks(self, index: int) -> tuple[bool, str | None]:
        """`font_marks` of a cell style."""
        if index not in self._marks:
            xf = self._xf(index)
            font = self._item(self.fonts, xf.get("fontId")) if xf is not None else None
            self._marks[index] = self.font_marks(font)
        return self._marks[index]

    def normal_font(self) -> tuple[str, str]:
        """Name and size of the font that column widths are measured in.

        It is the font of Normal, built-in style zero. For a font that follows the theme,
        Excel in Japanese shows the theme's East Asian font, whatever name is saved.
        """
        normal = next((s for s in self.cell_styles if s.get("builtinId") == "0"), None)
        xf = self._item(self.style_xfs, normal.get("xfId") if normal is not None else "0")
        font = self._item(self.fonts, xf.get("fontId")) if xf is not None else None
        if font is None:
            font = self._item(self.fonts, "0")
        if font is None:
            return "", "11"
        saved = {
            tag: item.get("val", "")
            for tag in ("name", "sz", "scheme")
            if (item := font.find(S + tag)) is not None
        }
        name = saved.get("name", "")
        if self.theme is not None and saved.get("scheme") in {"major", "minor"}:
            fonts = self.theme.find(
                f"{A}themeElements/{A}fontScheme/{A}{saved['scheme']}Font"
            )
            if fonts is not None:
                east_asian = fonts.find(A + "ea")
                japanese = next((f for f in fonts if f.get("script") == "Jpan"), None)
                name = next(
                    (
                        face
                        for item in (east_asian, japanese)
                        if item is not None and (face := item.get("typeface"))
                    ),
                    name,
                )
        return name, saved.get("sz", "11")

    def indent(self, index: int) -> int:
        """Left indent in levels. Excel accepts at most 250."""
        xf = self._xf(index)
        if xf is None:
            return 0
        alignment = xf.find(S + "alignment")
        if alignment is None or xf.get("applyAlignment") in {"0", "false"}:
            parent = self._item(self.style_xfs, xf.get("xfId"))
            alignment = parent.find(S + "alignment") if parent is not None else None
        if alignment is None or alignment.get("horizontal") == "right":
            return 0
        raw = alignment.get("indent", "")
        return int(raw) if re.fullmatch(r"[0-9]{1,3}", raw) and int(raw) <= 250 else 0

    def fill(self, index: int) -> str | None:
        """RGB of the solid fill of a cell style; None without one.

        Fills that conditional formats and table styles show are not in the cell style.
        """
        if index not in self._fills:
            xf = self._xf(index)
            fill = self._item(self.fills, xf.get("fillId")) if xf is not None else None
            pattern = fill.find(S + "patternFill") if fill is not None else None
            self._fills[index] = (
                self.palette.rgb(pattern.find(S + "fgColor"))
                if pattern is not None and pattern.get("patternType") == "solid"
                else None
            )
        return self._fills[index]

    def _xf(self, index: int) -> ET.Element | None:
        return self.cell_xfs[index] if 0 <= index < len(self.cell_xfs) else None

    @staticmethod
    def _item(items: list[ET.Element], value: str | None) -> ET.Element | None:
        if value is None or not value.isdigit():
            return None
        index = int(value)
        return items[index] if index < len(items) else None

    def number_format(self, index: int) -> tuple[int, str | None]:
        xf = self._xf(index)
        raw = xf.get("numFmtId", "0") if xf is not None else "0"
        number_id = int(raw) if raw.isdigit() else 0
        return number_id, self.number_formats.get(number_id)

    def kind(self, index: int, value: str | None = None) -> str:
        """Kind of display for a style; multi-section formats depend on the value."""
        number_id, code = self.number_format(index)
        if value is not None and code is not None and len(_sections(code)) > 1:
            try:
                return format_kind(number_id, code, float(value))
            except ValueError:
                return "number"
        if index not in self._kinds:
            self._kinds[index] = format_kind(number_id, code)
        return self._kinds[index]

    def describe(self, index: int) -> dict[str, Any]:
        """Return only display properties that differ from Excel defaults."""
        if index in self._descriptions:
            return self._descriptions[index]
        xf = self._xf(index)
        result: dict[str, Any] = {}
        if xf is not None:
            number_id, code = self.number_format(index)
            if number_id:
                result["numberFormat"] = code or BUILTIN_CODES.get(
                    number_id, f"builtin:{number_id}"
                )
            font = self._item(self.fonts, xf.get("fontId"))
            default_font = self.fonts[0] if self.fonts else None
            if font is not None:
                for tag, name in (("b", "bold"), ("i", "italic"), ("strike", "strike")):
                    node = font.find(S + tag)
                    if node is not None and node.get("val", "1") not in {"0", "false"}:
                        result[name] = True
                if font.find(S + "u") is not None:
                    result["underline"] = True
                saved = font.find(S + "color")
                color = self._color_text(saved)
                ordinary = saved is not None and saved.get("theme") == "1" and not saved.get("tint")
                if color and not ordinary and color not in {"theme1", "#000000", "indexed64"}:
                    result["fontColor"] = color
                size = font.find(S + "sz")
                default_size = default_font.find(S + "sz") if default_font is not None else None
                if (
                    size is not None
                    and default_size is not None
                    and size.get("val") != default_size.get("val")
                ):
                    result["fontSize"] = size.get("val")
            fill = self._item(self.fills, xf.get("fillId"))
            pattern = fill.find(S + "patternFill") if fill is not None else None
            if pattern is not None and pattern.get("patternType") not in {None, "none", "gray125"}:
                color = self._color_text(pattern.find(S + "fgColor"))
                kind = pattern.get("patternType")
                result["fill"] = color if kind == "solid" and color else f"{kind}:{color or ''}"
            elif fill is not None and fill.find(S + "gradientFill") is not None:
                result["fill"] = "gradient"
            border = self._item(self.borders, xf.get("borderId"))
            if border is not None:
                sides = "".join(
                    letter
                    for letter, side in (
                        ("L", "left"),
                        ("R", "right"),
                        ("T", "top"),
                        ("B", "bottom"),
                    )
                    if (node := border.find(S + side)) is not None and node.get("style")
                )
                if sides:
                    result["border"] = sides
            alignment = xf.find(S + "alignment")
            if alignment is not None:
                horizontal = alignment.get("horizontal")
                if horizontal and horizontal != "general":
                    result["align"] = horizontal
                indent = alignment.get("indent", "0")
                if indent.isdigit() and int(indent):
                    result["indent"] = int(indent)
                if alignment.get("wrapText") in {"1", "true"}:
                    result["wrap"] = True
                rotation = alignment.get("textRotation", "0")
                if rotation not in {"0", ""}:
                    result["rotation"] = rotation
        self._descriptions[index] = result
        return result

    def identity(self, indices: Iterable[int], dxf_ids: Iterable[int]) -> bytes:
        """Serialize only the styles a sheet uses, so unrelated sheets keep their identity."""
        parts: list[bytes] = []
        if self.fonts:
            parts.append(b"font0:" + ET.tostring(self.fonts[0]))
        for index in sorted(set(indices)):
            xf = self._xf(index)
            if xf is None:
                continue
            parts.append(f"xf{index}:".encode() + ET.tostring(xf))
            _, code = self.number_format(index)
            if code is not None:
                parts.append(b"fmt:" + code.encode())
            references = [xf]
            parent = self._item(self.style_xfs, xf.get("xfId"))
            if parent is not None:
                parts.append(b"parent:" + ET.tostring(parent))
                references.append(parent)
            for element in references:
                for attribute, items in (
                    ("fontId", self.fonts),
                    ("fillId", self.fills),
                    ("borderId", self.borders),
                ):
                    item = self._item(items, element.get(attribute))
                    if item is not None:
                        parts.append(attribute.encode() + b":" + ET.tostring(item))
        for index in sorted(set(dxf_ids) | self.table_style_dxfs):
            if 0 <= index < len(self.dxfs):
                parts.append(f"dxf{index}:".encode() + ET.tostring(self.dxfs[index]))
        parts.extend(ET.tostring(item) for item in self.shared)
        return b"\0".join(parts)

    # Excel may renumber cell formats and differential formats when it saves a workbook.
    # Tokens name a format by what it contains, so renumbering alone keeps them.

    def token(self, index: int) -> str:
        """The cell format at `index`, with its font, fill, border, number format and
        cell style written out instead of their positions in styles.xml."""
        if index not in self._tokens:
            xf = self._xf(index)
            content = b"missing" if xf is None else self._written_out(xf, parent=True)
            self._tokens[index] = hashlib.sha256(content).hexdigest()
        return self._tokens[index]

    def _written_out(self, xf: ET.Element, *, parent: bool) -> bytes:
        element = copy.deepcopy(xf)
        parts: list[bytes] = []
        for attribute, items in (
            ("fontId", self.fonts),
            ("fillId", self.fills),
            ("borderId", self.borders),
        ):
            value = element.attrib.pop(attribute, None)
            item = self._item(items, value)
            parts.append(
                attribute.encode()
                + b":"
                + (element_bytes(item) if item is not None else str(value).encode())
            )
        number = element.attrib.pop("numFmtId", "0")
        code = self.number_formats.get(int(number)) if number.isdigit() else None
        # Built-in formats without a saved code are known by their number, kept apart
        # from codes: built-in 0 is General, while the code "0" rounds to a whole number.
        parts.append(
            b"fmt-code:" + code.encode() if code is not None else b"fmt-id:" + number.encode()
        )
        style = self._item(self.style_xfs, element.attrib.pop("xfId", None))
        if parent and style is not None:
            parts.append(b"parent:" + self._written_out(style, parent=False))
        return b"\0".join([element_bytes(element), *parts])

    def dxf_token(self, index: int) -> str:
        """The differential format at `index`, named by its content."""
        if 0 <= index < len(self.dxfs):
            return hashlib.sha256(element_bytes(self.dxfs[index])).hexdigest()
        return f"missing{index}"

    def name_dxfs(self, element: ET.Element) -> bool:
        """Replace differential format references in `element` by tokens, in place.

        Returns whether any reference was replaced.
        """
        replaced = False
        for node in element.iter():
            for name, value in list(node.attrib.items()):
                if name.rsplit("}", 1)[-1].lower().endswith("dxfid") and value.isdigit():
                    node.set(name, self.dxf_token(int(value)))
                    replaced = True
        return replaced

    def content_identity(self, dxf_ids: Iterable[int]) -> bytes:
        """Like `identity`, without positions; cell formats are named in the sheet by token."""
        parts: list[bytes] = []
        if self.fonts:
            parts.append(b"font0:" + element_bytes(self.fonts[0]))
        # The default cell format also applies to blank cells that are not saved.
        parts.append(b"default:" + self.token(0).encode())
        tokens = {self.dxf_token(index) for index in set(dxf_ids) | self.table_style_dxfs}
        parts.extend(b"dxf:" + token.encode() for token in sorted(tokens))
        for item in self.shared:
            named = copy.deepcopy(item)
            self.name_dxfs(named)
            parts.append(element_bytes(named))
        return b"\0".join(parts)


def used_style_indices(root: ET.Element) -> set[int]:
    """Styles applied by cells, row formats and column formats in one worksheet."""
    indices = {0}
    for cell in root.iter(S + "c"):
        value = cell.get("s", "0")
        if value.isdigit():
            indices.add(int(value))
    for row in root.iter(S + "row"):
        value = row.get("s", "")
        if row.get("customFormat") in {"1", "true"} and value.isdigit():
            indices.add(int(value))
    for column in root.iter(S + "col"):
        value = column.get("style", "")
        if value.isdigit():
            indices.add(int(value))
    return indices


def dxf_references(root: ET.Element) -> set[int]:
    """Differential formats referenced by conditional formats, tables and pivots."""
    found: set[int] = set()
    for element in root.iter():
        for name, value in element.attrib.items():
            if name.rsplit("}", 1)[-1].lower().endswith("dxfid") and value.isdigit():
                found.add(int(value))
    return found


def uses_1904_dates(archive: zipfile.ZipFile) -> bool:
    try:
        root = ET.fromstring(archive.read("xl/workbook.xml"))
    except (KeyError, ET.ParseError):
        return False
    properties = root.find(S + "workbookPr")
    return properties is not None and properties.get("date1904") in {"1", "true"}
