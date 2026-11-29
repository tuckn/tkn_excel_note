"""Cell-addressed sheet text for proxy notes and exports, read without Excel or AI."""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree as ET

from .cell_styles import StyleTable, number_text, serial_text, uses_1904_dates
from .sheet_parts import (
    S,
    discussions,
    drawing_items,
    legacy_shapes,
    normalize_space,
    rich_text,
    shared_strings,
    table_parts,
)

OBJECT_LABELS = {"shape": "Shape", "group": "Shape group", "image": "Image", "chart": "Chart"}
# Keys that records of a table use for themselves (see table_records).
RECORD_KEYS = {"_table", "_sheet", "_range", "_columns", "_row", "_formulas"}
# Struck through, and the RGB of an unusual text color (see StyleTable.font_marks).
Marks = tuple[bool, str | None]


@dataclass(frozen=True)
class TextOptions:
    """What an export adds to the cell text that proxy notes show."""

    # ~~struck through~~ and {color:RRGGBB}colored{/color} text, also for part of a cell.
    marks: bool = False
    # Line breaks inside a cell as <br>, instead of a space.
    line_breaks: bool = False
    # Excel tables as TableBlock, with their cells left out of the cell lines.
    tables: bool = False


@dataclass
class TableRow:
    number: int  # worksheet row
    cells: list[str]  # value, then its formula in code
    values: list[str]  # values as data: line feeds for line breaks, no Markdown escapes
    formulas: list[str | None]


@dataclass
class TableBlock:
    """An Excel table (ListObject), row by row as saved; filtered rows are included."""

    name: str
    area: str
    columns: list[tuple[str, str]]  # column letter and header text
    headers: list[str]  # header text with its marks
    rows: list[TableRow]  # rows that hold a value


@dataclass
class SheetText:
    # Cell lines (one worksheet row each) and tables, top to bottom.
    lines: list[str | TableBlock] = field(default_factory=list)
    drawings: list[str] = field(default_factory=list)
    discussions: list[str] = field(default_factory=list)  # threads and comments
    struck: list[tuple[str, str]] = field(default_factory=list)  # cell and its text
    colored: list[tuple[str, str]] = field(default_factory=list)
    status: str = "complete"


def _code(text: str) -> str:
    """Inline code keeps formulas such as Table1[[#This Row],[x]] from becoming links or tags."""
    fence = "``" if "`" in text else "`"
    padding = " " if fence == "``" else ""
    return f"{fence}{padding}{text}{padding}{fence}"


def _safe(text: str) -> str:
    # A cell must never open an HTML comment that could swallow managed markers.
    return text.replace("<!--", "&lt;!--")


def _column_number(reference: str) -> int:
    number = 0
    for char in reference:
        if not char.isalpha():
            break
        number = number * 26 + ord(char.upper()) - 64
    return number


def _column_name(number: int) -> str:
    name = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        name = chr(65 + remainder) + name
    return name


def cell_display(cell: ET.Element, shared: list[str], styles: StyleTable, *, date1904: bool) -> str:
    """Saved value as Excel shows its kind: dates in ISO form, numbers without float noise."""
    kind = cell.get("t", "n")
    raw = cell.findtext(S + "v", "")
    if kind == "s":
        index = int(raw) if raw.isdigit() else -1
        return shared[index] if 0 <= index < len(shared) else ""
    if kind == "inlineStr":
        node = cell.find(S + "is")
        return rich_text(node) if node is not None else ""
    if kind == "b":
        return {"1": "TRUE", "0": "FALSE"}.get(raw, raw)
    if kind in {"n", ""} and raw:
        style = cell.get("s", "0")
        index = int(style) if style.isdigit() else 0
        return serial_text(raw, styles.kind(index, raw), date1904=date1904) or number_text(raw)
    return raw


def _cell_lines(
    root: ET.Element, shared: list[str], styles: StyleTable, *, date1904: bool
) -> list[str]:
    lines = []
    for row in root.iter(S + "row"):
        row_number = row.get("r", "")
        column = 0
        entries = []
        for cell in row.findall(S + "c"):
            reference = cell.get("r", "")
            if reference:
                column = _column_number(reference)
            else:
                column += 1
                reference = f"{_column_name(column)}{row_number}"
            text = normalize_space(cell_display(cell, shared, styles, date1904=date1904))
            formula = cell.findtext(S + "f")
            text = _code(text) if cell.get("t") == "e" and text else _safe(text)
            if formula:
                shown = _code("=" + _safe(normalize_space(formula)))
                text = f"{text} ({shown})" if text else f"({shown})"
            if text:
                entries.append(f"{reference}: {text}")
        if entries:
            lines.append(" | ".join(entries))
    return lines


def _position(item: dict[str, object]) -> tuple[int, int, int]:
    """Reading order: top to bottom, then left to right; unanchored objects last."""
    reference = str(item.get("cell") or "")
    column = _column_number(reference)
    digits = reference[len(reference.rstrip("0123456789")) :]
    if not column or not digits:
        return (1, 0, 0)
    return (0, int(digits), column)


def _said(entry: dict[str, Any]) -> str:
    who = " ".join(
        part for part in (entry["author"], f"({entry['time']})" if entry["time"] else "") if part
    )
    return _safe(f"{who}: {entry['text']}" if who else entry["text"])


def _drawing_lines(archive: zipfile.ZipFile, part: str, root: ET.Element) -> list[str]:
    lines = []
    try:
        for item in sorted(drawing_items(archive, part, root), key=_position):
            label = OBJECT_LABELS.get(item["kind"], "Drawing")
            where = f" at {item['cell']}" if item["cell"] else ""
            lines.append(f"{label}{where}: {_safe(item['text'])}")
    except (KeyError, ET.ParseError, ValueError):
        pass
    try:
        for item in legacy_shapes(archive, part, root):
            where = f" at {item['cell']}" if item["cell"] else ""
            lines.append(f"Legacy {item['kind']}{where}: {_safe(item['text'])}")
    except (KeyError, ET.ParseError, ValueError):
        pass
    return lines


def _discussion_lines(archive: zipfile.ZipFile, part: str) -> list[str]:
    """Threaded comments with their replies on following lines, then cell notes."""
    try:
        found, notes = discussions(archive, part)
    except (KeyError, ET.ParseError, ValueError):
        return []
    lines = []
    for thread in found:
        state = " [resolved]" if thread["resolved"] else ""
        replies = ["Reply: " + _said(reply) for reply in thread["replies"]]
        lines.append("\n".join([f"Thread at {thread['cell']}{state}: {_said(thread)}", *replies]))
    lines.extend(f"Comment at {item['cell']}: {_safe(item['text'])}" for item in notes)
    return lines


def _object_lines(archive: zipfile.ZipFile, part: str, root: ET.Element) -> list[str]:
    return _drawing_lines(archive, part, root) + _discussion_lines(archive, part)


def _take(lines: list[str], quota: int) -> tuple[list[str], bool]:
    taken: list[str] = []
    used = 0
    for line in lines:
        if used + len(line) <= quota:
            taken.append(line)
            used += len(line)
            continue
        if quota - used > 0:
            taken.append(line[: quota - used])
        return taken, True
    return taken, False


def fit_lines(cells: list[str], objects: list[str], limit: int) -> tuple[list[str], bool]:
    """Apply one sheet's limit; drawings and comments keep up to half when both overflow."""
    cell_need = sum(len(line) for line in cells)
    object_need = sum(len(line) for line in objects)
    if cell_need + object_need <= limit:
        return cells + objects, False
    object_quota = min(object_need, max(limit // 2, limit - cell_need))
    taken_cells, cut_cells = _take(cells, limit - object_quota)
    taken_objects, cut_objects = _take(objects, object_quota)
    return taken_cells + taken_objects, cut_cells or cut_objects


def read_sheet_text(
    archive: zipfile.ZipFile,
    sheets: list[dict[str, str]],
    max_text_chars: int,
    *,
    statuses: dict[str, str] | None = None,
) -> dict[str, list[str]]:
    """Return text lines per sheet; the character limit applies to each sheet separately."""
    statuses = statuses if statuses is not None else {}
    try:
        shared = shared_strings(archive)
    except ET.ParseError:
        shared = []
    styles = StyleTable.read(archive)
    date1904 = uses_1904_dates(archive)
    result: dict[str, list[str]] = {}
    for sheet in sheets:
        path = sheet.get("path", "")
        name = sheet.get("name", path)
        if not path.startswith("xl/worksheets/"):
            statuses[name] = "unavailable"
            continue
        try:
            root = ET.fromstring(archive.read(path))
        except (KeyError, ET.ParseError):
            statuses[name] = "unavailable"
            continue
        lines, truncated = fit_lines(
            _cell_lines(root, shared, styles, date1904=date1904),
            _object_lines(archive, path, root),
            max(0, max_text_chars),
        )
        statuses[name] = "truncated" if truncated else "complete"
        if lines:
            result[name] = lines
    return result


def cell_runs(
    cell: ET.Element, shared: list[ET.Element], styles: StyleTable, *, date1904: bool
) -> list[tuple[str, Marks]]:
    """Text of a cell in runs with their marks.

    A run without properties of its own shows the cell's font; a run with properties
    shows only those, so a red run in a struck-through cell is not struck through.
    """
    style = cell.get("s", "0")
    base = styles.marks(int(style) if style.isdigit() else 0)
    kind = cell.get("t", "n")
    if kind == "s":
        raw = cell.findtext(S + "v", "")
        index = int(raw) if raw.isdigit() else -1
        node = shared[index] if 0 <= index < len(shared) else None
    elif kind == "inlineStr":
        node = cell.find(S + "is")
    else:
        return [(cell_display(cell, [], styles, date1904=date1904), base)]
    runs: list[tuple[str, Marks]] = []
    for child in node if node is not None else []:
        if child.tag == S + "t":
            runs.append((child.text or "", base))
        elif child.tag == S + "r":
            properties = child.find(S + "rPr")
            text = "".join(part.text or "" for part in child.findall(S + "t"))
            runs.append((text, base if properties is None else styles.font_marks(properties)))
    return runs


def _escape(text: str, options: TextOptions, record: bool = False) -> str:
    if not record:
        # Only Markdown reads these as a comment or as the line break this module writes.
        text = _safe(text)
        if options.line_breaks:
            text = text.replace("<br", "&lt;br")
    if options.marks:
        text = text.replace("~~", r"\~\~")
        text = text.replace("{color:", r"\{color:").replace("{/color}", r"\{/color}")
    return text


def marked_text(
    runs: list[tuple[str, Marks]], options: TextOptions, *, record: bool = False
) -> tuple[str, bool, bool]:
    """Join runs into one line with marks; also whether any text is struck or colored.

    White space collapses to one space, or to <br> where it holds a line break. Marks
    hug the text they cover, so Markdown shows them, and close at each line break.
    With `record`, the text is a value for a data file: a line break is a line feed, and
    only text that looks like a mark is escaped.
    """
    tokens: list[tuple[str, str, Marks]] = []  # kind (text, space, break), text, marks
    for text, marks in runs:
        start = 0
        while start < len(text):
            end = start
            blank = text[start].isspace()
            while end < len(text) and text[end].isspace() == blank:
                end += 1
            piece = text[start:end]
            start = end
            if not blank:
                shown = marks if options.marks else (False, None)
                if tokens and tokens[-1][0] == "text" and tokens[-1][2] == shown:
                    # One word across two runs is escaped as one, so no run boundary
                    # can put together text that reads as a tag or a mark.
                    piece = tokens.pop()[1] + piece
                tokens.append(("text", piece, shown))
                continue
            kind = "break" if options.line_breaks and ("\n" in piece or "\r" in piece) else "space"
            if tokens and tokens[-1][0] != "text":
                # White space across two runs is one gap; a line break in it wins.
                kind = "break" if "break" in (kind, tokens[-1][0]) else "space"
                tokens.pop()
            tokens.append((kind, "", (False, None)))
    while tokens and tokens[0][0] != "text":
        tokens.pop(0)
    while tokens and tokens[-1][0] != "text":
        tokens.pop()
    output: list[str] = []
    strike, color = False, None

    def close(*, both: bool) -> None:
        nonlocal strike, color
        if color:
            output.append("{/color}")
            color = None
        if both and strike:
            output.append("~~")
            strike = False

    for index, (kind, piece, marks) in enumerate(tokens):
        if kind == "text":
            if marks[0] != strike:
                close(both=True)
                if marks[0]:
                    output.append("~~")
                    strike = True
            if marks[1] != color:
                close(both=False)
                if marks[1]:
                    output.append("{color:" + marks[1] + "}")
                    color = marks[1]
            output.append(_escape(piece, options, record))
            continue
        following = tokens[index + 1][2]
        if kind == "break" or following[0] != strike:
            close(both=True)
        elif following[1] != color:
            close(both=False)
        output.append(("\n" if record else "<br>") if kind == "break" else " ")
    close(both=True)
    used = [marks for kind, _, marks in tokens if kind == "text"]
    return (
        "".join(output),
        any(mark[0] for mark in used),
        any(mark[1] is not None for mark in used),
    )


def _table_cell(text: str) -> str:
    return text.replace("|", r"\|")


def table_markdown(table: TableBlock) -> str:
    """A Markdown table with the worksheet row of each line and the letter of each column."""
    header = [
        "Row",
        *(
            _table_cell(f"{label} ({letter})")
            for (letter, _), label in zip(table.columns, table.headers, strict=True)
        ),
    ]
    lines = [
        f"**Table: {table.name} ({table.area})**",
        "",
        "| " + " | ".join(header) + " |",
        "| ---: |" + " --- |" * len(table.columns),
    ]
    for row in table.rows:
        cells = [str(row.number), *(_table_cell(cell) for cell in row.cells)]
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


def table_records(table: TableBlock, sheet: str) -> list[dict[str, Any]]:
    """The table as one record of its columns, then one record per row keyed by header.

    Empty cells are left out. Formulas are kept apart from values, under `_formulas`.
    A header that repeats, or that is one of the keys of a record, gets its column letter added.
    """
    keys: list[str] = []
    for letter, name in table.columns:
        key = name
        while key in keys or key in RECORD_KEYS:
            key = f"{key} [{letter}]"
        keys.append(key)
    records: list[dict[str, Any]] = [
        {
            "_table": table.name,
            "_sheet": sheet,
            "_range": table.area,
            "_columns": {key: letter for key, (letter, _) in zip(keys, table.columns, strict=True)},
        }
    ]
    for row in table.rows:
        record: dict[str, Any] = {"_row": row.number}
        record.update(
{key: value for key, value in zip(keys, row.values, strict=True) if value}
        )
        formulas = {
            key: formula for key, formula in zip(keys, row.formulas, strict=True) if formula
        }
        if formulas:
            record["_formulas"] = formulas
        records.append(record)
    return records


# Text with formula, value with marks, saved formula, plain text, value as data.
_TableCell = tuple[str, str, str | None, str, str]


def _row_number(row: ET.Element, previous: int) -> int:
    """Worksheet row of a row element; its number and its cells' references are optional."""
    saved = row.get("r", "")
    if saved.isdigit():
        return int(saved)
    for cell in row.findall(S + "c"):
        digits = cell.get("r", "").lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ$")
        if digits.isdigit():
            return int(digits)
    return previous + 1


def _sheet_blocks(
    archive: zipfile.ZipFile,
    path: str,
    root: ET.Element,
    shared: list[ET.Element],
    styles: StyleTable,
    options: TextOptions,
    *,
    date1904: bool,
) -> SheetText:
    result = SheetText()
    tables = table_parts(archive, path) if options.tables else []
    # Cells of each table by row and column.
    inside: list[dict[int, dict[int, _TableCell]]] = [{} for _ in tables]
    placed: list[tuple[int, int, str | TableBlock]] = []
    number = 0
    for row in root.iter(S + "row"):
        number = _row_number(row, number)
        column = 0
        entries = []
        for cell in row.findall(S + "c"):
            reference = cell.get("r", "")
            if reference:
                column = _column_number(reference)
            else:
                column += 1
                reference = f"{_column_name(column)}{number}"
            runs = cell_runs(cell, shared, styles, date1904=date1904)
            plain = normalize_space("".join(text for text, _ in runs))
            error = cell.get("t") == "e"
            if error:
                value, strike, color = (_code(plain) if plain else ""), False, False
            else:
                value, strike, color = marked_text(runs, options)
            # Spaces inside a formula can be text; only line breaks are folded for display.
            saved = cell.findtext(S + "f") or ""
            formula = saved.strip()
            text = value
            if formula:
                shown = _code("=" + _safe(re.sub(r"\s*[\r\n]+\s*", " ", formula)))
                text = f"{value} ({shown})" if value else f"({shown})"
            if not text:
                continue
            if strike:
                result.struck.append((reference, value))
            if color:
                result.colored.append((reference, value))
            for index, table in enumerate(tables):
                if (
                    table["top"] <= number <= table["bottom"]
                    and table["left"] <= column <= table["right"]
                ):
                    # Records take the value as data, without what only Markdown needs.
                    data = plain if error else marked_text(runs, options, record=True)[0]
                    inside[index].setdefault(number, {})[column] = (
                        text,
                        value,
                        "=" + saved if formula else None,
                        plain,
                        data,
                    )
                    break
            else:
                entries.append(f"{reference}: {text}")
        if entries:
            placed.append((number, 1, " | ".join(entries)))
    empty: _TableCell = ("", "", None, "", "")
    for table, cells in zip(tables, inside, strict=True):
        span = range(table["left"], table["right"] + 1)
        heading = cells.get(table["top"], {}) if table["headerRows"] else {}
        columns = []
        headers = []
        for index, column in enumerate(span):
            saved = table["columns"][index] if index < len(table["columns"]) else ""
            title = heading.get(column, empty)
            name = title[3] or normalize_space(saved) or f"Column{index + 1}"
            columns.append((_column_name(column), name))
            # The header keeps its marks in the table; record keys use the plain name.
            headers.append(title[1] or name)
        first = table["top"] + table["headerRows"]
        rows = []
        # Rows without any value are left out, so a wide empty range costs nothing.
        for row_number in sorted(key for key in cells if key >= first):
            line = [cells[row_number].get(column, empty) for column in span]
            rows.append(
                TableRow(
                    row_number,
                    [cell[0] for cell in line],
                    [cell[4] for cell in line],
                    [cell[2] for cell in line],
                )
            )
        area = (
            f"{_column_name(table['left'])}{table['top']}:"
            f"{_column_name(table['right'])}{table['bottom']}"
        )
        block = TableBlock(table["name"] or "Table", area, columns, headers, rows)
        placed.append((table["top"], 0, block))
    result.lines = [item for _, _, item in sorted(placed, key=lambda entry: entry[:2])]
    result.drawings = _drawing_lines(archive, path, root)
    result.discussions = _discussion_lines(archive, path)
    return result


def read_sheet_blocks(
    archive: zipfile.ZipFile, sheets: list[dict[str, str]], options: TextOptions
) -> dict[str, SheetText]:
    """Text of every sheet by name, without a length limit; see TextOptions.

    Each sheet names its part as `path` or `part`. A sheet that is not a worksheet, or
    whose part cannot be read, has the status `unavailable`.
    """
    try:
        strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
        shared = [item for item in strings if item.tag == S + "si"]
    except (KeyError, ET.ParseError):
        shared = []
    styles = StyleTable.read(archive)
    date1904 = uses_1904_dates(archive)
    result: dict[str, SheetText] = {}
    for sheet in sheets:
        path = sheet.get("path") or sheet.get("part", "")
        name = sheet.get("name", path)
        try:
            if not path.startswith("xl/worksheets/"):
                raise KeyError(path)
            root = ET.fromstring(archive.read(path))
        except (KeyError, ET.ParseError):
            result[name] = SheetText(status="unavailable")
            continue
        result[name] = _sheet_blocks(
            archive, path, root, shared, styles, options, date1904=date1904
        )
    return result
