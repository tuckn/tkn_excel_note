"""Cell-addressed sheet text for proxy notes and exports, read without Excel or AI."""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field, replace
from typing import Any
from xml.etree import ElementTree as ET

from .cell_styles import (
    StyleTable,
    is_red,
    is_yellow,
    number_text,
    serial_text,
    uses_1904_dates,
)
from .export_drawings import LABELS, Drawings, read_drawings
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

# Keys that records of a table use for themselves (see table_records).
RECORD_KEYS = {"_table", "_sheet", "_range", "_columns", "_row", "_formulas"}
# Struck through, and the RGB of an unusual text color (see StyleTable.font_marks).
# Which colors an export marks is decided where the text is written (see TextOptions).
Marks = tuple[bool, str | None]


@dataclass(frozen=True)
class TextOptions:
    """What an export adds to the cell text that proxy notes show."""

    # ~~struck through~~ and {color:RRGGBB}red{/color} text, also for part of a cell or
    # of a shape, and ==text on a yellow fill== of a cell or a shape.
    marks: bool = False
    # With marks: every text color other than the ordinary ones, not only red.
    all_colors: bool = False
    # Line breaks inside a cell as <br>, instead of a space.
    line_breaks: bool = False
    # Excel tables as TableBlock, with their cells left out of the cell lines.
    tables: bool = False
    overview_connectors: bool = False
    # Only the exported note gets positions, connections and preserved whitespace.
    structure: bool = False
    drawing_records: bool = False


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
    # Marked text with its place: a cell, or a drawing such as `Shape at B3`.
    struck: list[tuple[str, str]] = field(default_factory=list)
    colored: list[tuple[str, str]] = field(default_factory=list)
    highlighted: list[tuple[str, str]] = field(default_factory=list)  # on a yellow fill
    status: str = "complete"
    connectors: list[str] = field(default_factory=list)
    has_merged_cells: bool = False
    range_with_drawings: str | None = None
    drawing_records: list[dict[str, Any]] = field(default_factory=list)


def _code(text: str) -> str:
    """Inline code keeps formulas such as Table1[[#This Row],[x]] from becoming links or tags."""
    fence = "``" if "`" in text else "`"
    padding = " " if fence == "``" else ""
    return f"{fence}{padding}{text}{padding}{fence}"


def _safe(text: str) -> str:
    # A cell must never open an HTML comment that could swallow managed markers.
    return text.replace("<!--", "&lt;!--")


# How Obsidian reads `#word` as a tag (seen with the parser of Obsidian 1.15.1): the name
# ends at white space, at ASCII punctuation other than `-`, `_` and `/`, and at U+2000 to
# U+206F and U+2E00 to U+2E7F; a name of ASCII digits alone is no tag. A tag starts after
# white space, and also right after a mark, a line break or code. The editor passes over
# escaped punctuation when it looks for the name, as in `#12\~\~old`; a few are enough here.
_NAME_ENDS = (
    r"\s!-,.:-@\[-^`{-~" + f"{chr(0x2000)}-{chr(0x206F)}{chr(0x2E00)}-{chr(0x2E7F)}"
)
_TAG_NAME = re.compile(
    rf"[0-9]*(?:\\[!-/:-@\[-`{{-~][0-9]*){{0,32}}[^0-9{_NAME_ENDS}]"
)
# Where a `#` is not a tag and a backslash would be shown or would change a target: a
# wikilink, the destination of a link, a URL, an HTML tag and a character reference.
# A URL ends before `<`, where a tag can start again. The other `#` are looked at one by one.
_TAG_FREE_PARTS = (
    r"(?<!\\)\[\[[^\[\]\n]*\]\]"
    r"|\]\([^()\s]*\)"
    r"|(?<![A-Za-z0-9+.-])(?:[A-Za-z][A-Za-z0-9+.-]*://|www\.)(?:%s[^\s<])*"
    r"""|(?<!\\)</?[A-Za-z][A-Za-z0-9-]*(?:\s+[A-Za-z_:][\w.:-]*(?:\s*=\s*(?:"[^"\n]*"|'[^'\n]*'|[^\s"'=<>`]+))?)*\s*/?>"""
    r"|(?<!\\)&#[xX][0-9A-Fa-f]+;?"
    r"|#"
)
_TAG_FREE = re.compile(_TAG_FREE_PARTS % "")
# In text with marks, a URL also ends before a mark. `~~` and `==` are marks alone there:
# the same characters of the workbook are escaped (see _escape).
_TAG_FREE_MARKED = re.compile(_TAG_FREE_PARTS % r"(?!~~|==|\{/?color)")


def _slashes_before(text: str, position: int) -> int:
    """Backslashes right before a position; an odd number escapes the character there."""
    count = 0
    while count < position and text[position - count - 1] == "\\":
        count += 1
    return count


def _code_spans(text: str) -> list[tuple[int, int]]:
    """Start and end of each code span: backticks up to the next run of as many backticks."""
    runs = [match.span() for match in re.finditer("`+", text)]
    later: dict[int, list[int]] = {}  # runs by length, last first
    for index in range(len(runs) - 1, -1, -1):
        later.setdefault(runs[index][1] - runs[index][0], []).append(index)
    spans = []
    index = 0
    while index < len(runs):
        start, end = runs[index]
        same = later[end - start]
        while same and same[-1] <= index:
            same.pop()
        # A backslash makes the first backtick text; such a run is taken to open nothing.
        if same and not _slashes_before(text, start) % 2:
            spans.append((start, runs[same[-1]][1]))
            index = same[-1] + 1
        else:
            index += 1
    return spans


def _untagged(text: str, marked: bool = False) -> str:
    r"""Put a backslash before each `#` that Obsidian would read as a tag (`\#word`).

    The text is the whole of what one cell, shape or comment shows, marks included. A `#`
    after a letter or a digit starts no tag and stays as saved, and so does every `#`
    inside code, a link, a URL or an HTML tag.
    """
    if "#" not in text:
        return text

    def outside(part: str) -> str:
        def shown(match: re.Match[str]) -> str:
            start = match.start()
            if match[0] != "#":
                return match[0]
            # An escaped sign is settled before its name is read, which keeps this linear.
            slashes = _slashes_before(part, start)
            if slashes % 2 or (not slashes and part[start - 1 : start].isalnum()):
                return "#"
            return "\\#" if _TAG_NAME.match(part, start + 1) else "#"

        return (_TAG_FREE_MARKED if marked else _TAG_FREE).sub(shown, part)

    pieces = []
    position = 0
    for start, end in _code_spans(text):
        pieces += [outside(text[position:start]), text[start:end]]
        position = end
    return "".join([*pieces, outside(text[position:])])


def plain_markdown(text: str) -> str:
    """Text of the workbook as Markdown shows it as saved, outside code."""
    return _untagged(_safe(text))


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
            text = _code(text) if cell.get("t") == "e" and text else plain_markdown(text)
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
    return plain_markdown(f"{who}: {entry['text']}" if who else entry["text"])


def _drawing_lines(
    archive: zipfile.ZipFile,
    part: str,
    root: ET.Element,
    options: TextOptions | None = None,
    found: SheetText | None = None,
    source_values: list[str] | None = None,
    drawings: Drawings | None = None,
) -> list[str]:
    """One line per drawing. With marks in `options`, the text of shapes shows them, and
    `found` gets the shapes that have any."""
    lines = []
    # Line breaks inside a paragraph of a shape are spaces, as without marks.
    plain = (
        TextOptions(marks=options.marks, all_colors=options.all_colors, structure=options.structure)
        if options is not None and (options.marks or options.structure)
        else None
    )
    try:
        edges = found.connectors if found and options and options.overview_connectors else None
        items = drawings.items if drawings else drawing_items(archive, part, root, connectors=edges)
        for item in sorted(items, key=_position):
            if source_values is not None:
                source_values.append(item["text"])
            label = LABELS.get(item["kind"], "Drawing")
            position = item.get("area") or item["cell"]
            where = f" at {position}" if position else ""
            if not item["text"]:
                count = item.get("count", 1)
                lines.append(label + where + (f" ({count} images)" if count > 1 else ""))
                continue
            text = _literal(item["text"], options, plain)
            if plain is not None and item.get("parts"):
                lit = [plain.marks and is_yellow(fill) for _, fill in item["parts"]]
                pieces = [
                    marked_text(runs, plain, highlight=yellow)
                    for (runs, _), yellow in zip(item["parts"], lit, strict=True)
                ]
                text = " / ".join(piece[0] for piece in pieces)
                if options is not None and options.line_breaks:
                    # No line break is written into the text of a shape.
                    text = _untagged(text.replace("<br", "&lt;br"), marked=plain.marks)
                if found is not None:
                    for entries, marked in (
                        (found.struck, any(piece[1] for piece in pieces)),
                        (found.colored, any(piece[2] for piece in pieces)),
                        (found.highlighted, any(lit)),
                    ):
                        if marked:
                            entries.append((label + where, text))
            lines.append(f"{label}{where}: {text}")
    except (LookupError, ET.ParseError, ValueError, RecursionError):
        pass
    try:
        for item in legacy_shapes(archive, part, root, preserve_spaces=drawings is not None):
            if source_values is not None:
                source_values.append(item["text"])
            where = f" at {item['cell']}" if item["cell"] else ""
            lines.append(f"Legacy {item['kind']}{where}: {_literal(item['text'], options, plain)}")
    except (LookupError, ET.ParseError, ValueError, RecursionError):
        pass
    if drawings:
        lines.extend("Connector: " + _literal(edge, options, plain) for edge in drawings.connectors())
    return lines


def _discussion_lines(
    archive: zipfile.ZipFile, part: str, options: TextOptions | None = None,
    source_values: list[str] | None = None,
) -> list[str]:
    """Threaded comments with their replies on following lines, then cell notes.

    With marks in `options`, text that would read as a mark is escaped.
    """
    try:
        found, notes = discussions(archive, part)
    except (KeyError, ET.ParseError, ValueError):
        return []
    if source_values is not None:
        source_values.extend(item["text"] for item in notes)
        for thread in found:
            source_values.extend(entry["text"] for entry in (thread, *thread["replies"]))
    lines = []
    for thread in found:
        state = " [resolved]" if thread["resolved"] else ""
        replies = ["Reply: " + _said(reply) for reply in thread["replies"]]
        lines.append("\n".join([f"Thread at {thread['cell']}{state}: {_said(thread)}", *replies]))
    lines.extend(f"Comment at {item['cell']}: {plain_markdown(item['text'])}" for item in notes)
    # Nothing this function adds to the text holds what the escapes change.
    marks = TextOptions(marks=True) if options is not None and options.marks else None
    return [_literal(line, options, marks) for line in lines]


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
        if sheet.get("state", "visible") != "visible":
            statuses[name] = "omitted"
            continue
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


def _style_index(cell: ET.Element) -> int:
    style = cell.get("s", "0")
    return int(style) if style.isdigit() else 0


def cell_runs(
    cell: ET.Element, shared: list[ET.Element], styles: StyleTable, *, date1904: bool
) -> list[tuple[str, Marks]]:
    """Text of a cell in runs with their marks.

    A run without properties of its own shows the cell's font; a run with properties
    shows only those, so a red run in a struck-through cell is not struck through.
    """
    base = styles.marks(_style_index(cell))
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


# The character a mark is made of; the same character beside the mark would join it.
MARK_EDGES = {"~~": "~", "==": "="}


def _slashes(text: str) -> int:
    """Backslashes at the end of the text; an odd number escapes what follows."""
    return len(text) - len(text.rstrip("\\"))


def _equals(match: re.Match[str]) -> str:
    # A backslash before a character reference would make it text; an odd run gets one more.
    return match[1] + ("\\" if len(match[1]) % 2 else "") + "&#61;&#61;"


def _escape(text: str, options: TextOptions, record: bool = False) -> str:
    if not record:
        # Only Markdown reads these as a comment or as the line break this module writes.
        text = _safe(text)
        if options.line_breaks:
            text = text.replace("<br", "&lt;br")
    if options.marks:
        text = text.replace("~~", r"\~\~")
        text = text.replace("{color:", r"\{color:").replace("{/color}", r"\{/color}")
        # Markdown gets a character reference, which no reader takes for the mark; a
        # backslash before `=` next to the closing mark is read differently by some.
        text = text.replace("==", r"\=\=") if record else re.sub(r"(\\*)==", _equals, text)
    return text


def _literal(text: str, options: TextOptions | None, marks: TextOptions | None) -> str:
    """Text that is read without its formatting, with the escapes cell text gets."""
    text = _safe(text) if marks is None else _escape(text, marks)
    if options is not None and options.line_breaks:
        text = text.replace("<br", "&lt;br")
    return _untagged(text)


def marked_text(
    runs: list[tuple[str, Marks]],
    options: TextOptions,
    *,
    record: bool = False,
    highlight: bool = False,
    indent: int = 0,
) -> tuple[str, bool, bool]:
    """Join runs into one line with marks; also whether any text is struck or colored.

    Only red text counts as colored, unless the options ask for every color. With
    `highlight`, the text is on a yellow fill and the whole of it gets `==`.
    Only structured exports keep the saved gaps and indent after each break. Marks
    hug the text they cover, so Markdown shows them, and close at each line break.
    With `record`, the text is a value for a data file: a line break is a line feed, and
    only text that looks like a mark is escaped. Otherwise a `#` that would start a tag
    gets a backslash.
    """
    highlight = highlight and options.marks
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
                shown: Marks = (False, None)
                if options.marks:
                    kept = options.all_colors or is_red(marks[1])
                    shown = (marks[0], marks[1] if kept else None)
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
                previous = tokens.pop()[1]
                if options.structure:
                    piece = previous + piece
            tokens.append((kind, piece, (False, None)))
    if tokens and tokens[-1][0] != "text":
        tokens.pop()
    if not tokens:
        return "", False, False
    padding = "  " * indent
    output: list[str] = [padding] if padding else []
    if tokens[0][0] != "text":
        leading = tokens.pop(0)[1]
        if options.structure:
            output.append(re.split(r"[\r\n]", leading)[-1])
    strike, color, lit = False, None, False
    after_text = False  # whether the last piece of the output is text of the workbook

    def literal(edge: str, before: str = "") -> str:
        """The character of a mark as text, after text that ends as `before` does."""
        if edge == "=" and not record:
            return ("\\" if _slashes(before) % 2 else "") + "&#61;"
        # After an odd number of backslashes, the character is escaped already.
        return edge if _slashes(before) % 2 else "\\" + edge

    def mark(delimiter: str) -> None:
        nonlocal after_text
        if after_text:
            last = output[-1]
            edge = MARK_EDGES.get(delimiter)
            if edge and last.endswith(edge):
                output[-1] = last[:-1] + literal(edge, last[:-1])
            elif not record and _slashes(last) % 2:
                # A backslash that ends the text would escape the mark, so it is doubled.
                # A value for a data file keeps the backslashes it has.
                output[-1] = last + "\\"
        output.append(delimiter)
        after_text = False

    def close(*, both: bool, line: bool = False) -> None:
        nonlocal strike, color, lit
        if color:
            mark("{/color}")
            color = None
        if both and strike:
            mark("~~")
            strike = False
        if line and lit:
            mark("==")
            lit = False

    for index, (kind, piece, marks) in enumerate(tokens):
        if kind == "text":
            if highlight and not lit:
                # The outermost mark of each line; the others are closed at its start.
                mark("==")
                lit = True
            if marks[0] != strike:
                close(both=True)
                if marks[0]:
                    mark("~~")
                    strike = True
            if marks[1] != color:
                close(both=False)
                if marks[1]:
                    mark("{color:" + marks[1] + "}")
                    color = marks[1]
            written = _escape(piece, options, record)
            edge = MARK_EDGES.get(output[-1]) if output and not after_text else None
            if edge and written.startswith(edge):
                written = literal(edge) + written[1:]
            output.append(written)
            after_text = True
            continue
        following = tokens[index + 1][2]
        if kind == "break" or following[0] != strike:
            close(both=True, line=kind == "break")
        elif following[1] != color:
            close(both=False)
        if kind == "break":
            output.append(("\n" if record else "<br>") + padding)
            if options.structure:
                output.append(re.split(r"[\r\n]", piece)[-1])
        elif options.structure:
            # A line break in a shape paragraph is still shown as a space.
            if "\n" in piece or "\r" in piece:
                piece = " " + re.split(r"[\r\n]", piece)[-1]
            output.append(piece)
        else:
            output.append(" ")
        after_text = False
    close(both=True, line=True)
    used = [marks for kind, _, marks in tokens if kind == "text"]
    joined = "".join(output)
    return (
        # Tags are looked for in the whole text: a mark or a line break can start one.
        joined if record else _untagged(joined, options.marks),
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
    source_values: list[str] | None = None,
    drawings: Drawings | None = None,
) -> SheetText:
    result = SheetText()
    merged = {}
    if options.structure:
        for merge in root.findall(f"{S}mergeCells/{S}mergeCell"):
            area = merge.get("ref", "").replace("$", "")
            if re.fullmatch(r"[A-Z]{1,3}[1-9]\d{0,6}:[A-Z]{1,3}[1-9]\d{0,6}", area):
                merged[area.split(":")[0]] = area
    try:
        tables = table_parts(archive, path) if options.tables else []
    except ET.ParseError:
        tables = []  # The sheet relationship part also names drawings and comments.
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
            reference = merged.get(reference, reference)
            runs = cell_runs(cell, shared, styles, date1904=date1904)
            plain = normalize_space("".join(text for text, _ in runs))
            error = cell.get("t") == "e"
            lit = options.marks and is_yellow(styles.fill(_style_index(cell)))
            indent = 0
            if options.structure and cell.get("t") in {"s", "inlineStr", "str"}:
                indent = styles.indent(_style_index(cell))
            if error:
                value, strike, color = (_code(plain) if plain else ""), False, False
                value = f"=={value}==" if lit and value else value
            else:
                value, strike, color = marked_text(runs, options, highlight=lit, indent=indent)
            # Spaces inside a formula can be text; only line breaks are folded for display.
            saved = cell.findtext(S + "f") or ""
            formula = saved.strip()
            text = value
            if formula:
                shown = _code("=" + _safe(re.sub(r"\s*[\r\n]+\s*", " ", formula)))
                text = f"{value} ({shown})" if value else f"({shown})"
            if not text:
                continue
            if source_values is not None:
                source_values.append(plain)
                if formula:
                    source_values.append(formula)
            if strike:
                result.struck.append((reference, value))
            if color:
                result.colored.append((reference, value))
            if lit and value:
                result.highlighted.append((reference, value))
            for index, table in enumerate(tables):
                if (
                    table["top"] <= number <= table["bottom"]
                    and table["left"] <= column <= table["right"]
                ):
                    # Records take the value as data, without what only Markdown needs.
                    if options.structure and not error and table["headerRows"] and number == table["top"]:
                        value = marked_text(runs, replace(options, structure=False), highlight=lit)[0]
                    data = marked_text(runs, options, record=True, highlight=lit, indent=indent)[0]
                    if error:
                        data = f"=={plain}==" if lit and plain else plain
                    inside[index].setdefault(number, {})[column] = (
                        text,
                        value,
                        "=" + saved if formula else None,
                        plain,
                        data,
                    )
                    break
            else:
                if ":" in reference:
                    result.has_merged_cells = True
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
            headers.append(title[1] or plain_markdown(name))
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
        if source_values is not None:
            source_values.extend([table["name"], *table["columns"]])
        name = table["name"] or "Table"
        if options.structure:
            name = normalize_space(name) or "Table"
        block = TableBlock(name, area, columns, headers, rows)
        placed.append((table["top"], 0, block))
    result.lines = [item for _, _, item in sorted(placed, key=lambda entry: entry[:2])]
    result.drawings = _drawing_lines(archive, path, root, options, result, source_values, drawings)
    result.discussions = _discussion_lines(archive, path, options, source_values)
    return result


def read_sheet_blocks(
    archive: zipfile.ZipFile, sheets: list[dict[str, str]], options: TextOptions,
    *, source_values: list[str] | None = None,
    content_ranges: dict[str, str | None] | None = None,
) -> dict[str, SheetText]:
    """Text of every sheet by name, without a length limit; see TextOptions.

    Each sheet names its part as `path` or `part`. A sheet that is not a worksheet, or
    whose part cannot be read, has the status `unavailable`. When requested, source_values
    collects original strings before presentation marks, labels or truncation.
    """
    try:
        strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
        shared = [item for item in strings if item.tag == S + "si"]
    except (KeyError, ET.ParseError):
        shared = []
    styles = StyleTable.read(archive)
    date1904 = uses_1904_dates(archive)
    result: dict[str, SheetText] = {}
    hashes: dict[str, str] = {}
    for sheet in sheets:
        path = sheet.get("path") or sheet.get("part", "")
        name = sheet.get("name", path)
        worksheet = path.startswith("xl/worksheets/")
        result[name] = SheetText(status="unavailable")
        if not worksheet and not options.drawing_records:
            continue
        try:
            root = ET.fromstring(archive.read(path))
        except (KeyError, ET.ParseError):
            continue
        drawings = read_drawings(archive, path, root, styles) if options.structure else None
        if worksheet:
            result[name] = _sheet_blocks(
                archive, path, root, shared, styles, options, date1904=date1904,
                source_values=source_values, drawings=drawings,
            )
        if drawings:
            result[name].range_with_drawings = drawings.area((content_ranges or {}).get(name), archive, root)
            if options.drawing_records:
                result[name].drawing_records = [
                    item.record(archive, hashes) for item in drawings.objects
                ]
                if not worksheet:
                    for record in result[name].drawing_records:
                        record.pop("range", None)  # A chart sheet has no cells.
    return result
