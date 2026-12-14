"""Shorten the long data ranges of a sheet, summarizing their middle rows by column.

A data range is an Excel table, or a run of consecutive rows that fill the same columns and
hold numbers or dates; text written down a column, such as notes, is never shortened.
Its header and first rows stay as cells and in the images; in the other rows, columns with
many values are described per column instead, so the AI still sees the table's layout and
what its columns hold. Cells in sparse columns, such as notes beside a table, stay as cells.

Every range of LONG_ROWS data rows or more is shortened this way, whether or not the sheet
fits generation.limits, because drawing all its rows costs many images and tells the AI
little more. This first step is careful (`careful=True`): it also keeps the last rows, and
gives the rows that a summary would lose as text, such as struck-through or commented rows
and rows with sentences. A range whose cells are painted without values, such as a Gantt
chart, stays whole, because only the images show it.

Over a limit, shorter ranges are summarized too, and only the first rows are kept. When that
is not enough, one table repeated in short blocks, such as monthly statements with a title
and totals between them, is summarized as one range. Below its first rows, the rows between
blocks stay as cells but are not drawn, so the images stay few.
"""

from __future__ import annotations

import io
import re
import zipfile
from collections import Counter
from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from typing import Any
from xml.etree import ElementTree as ET

from .adapters.cell_styles import StyleTable, is_red, is_yellow, number_text
from .adapters.sheet_parts import cell_ref, table_parts
from .context_provider import evidence_payload
from .context_source import SheetSkipError, extract_sheet
from .models import ContextConfig

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
TEXT_TYPES = {"s", "str", "inlineStr"}
# Data rows of each range kept as cells and images, under its header.
HEAD_ROWS = 10
# Last data rows kept too while the sheet fits generation.limits.
TAIL_ROWS = 3
# A range of a sheet that fits generation.limits is shortened from this many data rows; about
# as many rows fill one image, so a shorter range would save little.
LONG_ROWS = 50
# A range is shortened only when at least this many rows would be summarized.
MIN_SUMMARIZED_ROWS = 20
# Rows allowed between two blocks of one repeated table, such as a title, totals and blanks.
MAX_GAP_ROWS = 10
TOP_VALUES = 5
MAX_VALUE_CHARS = 80
# Spans of marked rows listed for one column.
MAX_MARK_SPANS = 30
# A column filled in at most one of this many rows is sparse: its values stay with their rows.
SPARSE_SHARE = 10
# A text of this many non-ASCII characters, or of this many words, reads as a sentence.
SENTENCE_CHARS = 20
SENTENCE_WORDS = 6
REFERENCE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")

SUMMARY_POLICY = (
    "Long data ranges are shortened. For each range in dataSummaries, cells keep its header rows "
    "and the data rows of keptRows. In the rows of summarizedRows, the cells of the columns listed in columns are left out of cells; images "
    "show the kept rows and may also show some rows next to them. Each entry of columns covers "
    "all data rows of its column: values and blank counts, types, min and max of numbers, "
    "earliest and latest dates, distinct values, mostCommon values with counts, the last value, "
    "and formulas with a formulaExample. marks gives the number and rows of cells that are struck "
    "through (strike), have red text (red) or a yellow fill (yellow). "
    "Describe the range from this summary; do not invent rows."
)
YELLOW_BLANKS_POLICY = (
    "yellowBlanks lists cells without a value that have a yellow fill, which usually asks for "
    "a value or a check."
)
TEXT_ROWS_POLICY = (
    "The rows of textRows are given in full in cells, but only as text: they hold marks, comments, "
    "sentences or rare values that a summary would lose. Cells with inImages false are not shown "
    "by the images; that is not a gap in the workbook or an unreadable part. A range without "
    "columns has all its rows in cells."
)
REPEATED_POLICY = (
    "A range with repeatedBlocks repeats one table in that many blocks, separated by other rows "
    "such as titles, totals or blank rows. Its keptRows and summarizedRows are row spans, and "
    "its columns cover the data rows of all blocks. Header rows of later blocks and the rows "
    "between blocks stay in cells. Cells with inImages false are given only as text; the "
    "images do not show them."
)


@dataclass
class DataRange:
    top: int
    bottom: int
    left: int
    right: int
    header_rows: int
    totals_rows: int = 0
    table: str | None = None
    names: list[str] = field(default_factory=list)
    excel_table: bool = False
    # Columns whose cells in summarized rows are replaced by a column summary.
    columns: set[int] = field(default_factory=set)
    # (top, bottom, header rows) of each block, when one table repeats in blocks.
    blocks: list[tuple[int, int, int]] = field(default_factory=list)
    # Last data rows kept as cells and images.
    tail_rows: int = 0
    # Rows between the kept ones whose cells all stay, as text.
    text_rows: set[int] = field(default_factory=set)
    # Cells without a value that a yellow fill points out.
    yellow_blanks: list[str] = field(default_factory=list)

    def __post_init__(self) -> None:
        rows = [
            row for top, bottom, header in self.blocks for row in range(top + header, bottom + 1)
        ]
        self._block_rows = rows
        self._block_summarized = frozenset(rows[HEAD_ROWS:])
        self._in_blocks = frozenset(
            row for top, bottom, _ in self.blocks for row in range(top, bottom + 1)
        )

    def contains(self, row: int, column: int) -> bool:
        return self.top <= row <= self.bottom and self.left <= column <= self.right

    @property
    def first_data_row(self) -> int:
        return self.top + self.header_rows

    @property
    def last_data_row(self) -> int:
        return self.bottom - self.totals_rows

    @property
    def data_rows(self) -> Sequence[int]:
        if self.blocks:
            return self._block_rows
        return range(self.first_data_row, self.last_data_row + 1)

    @property
    def kept_rows(self) -> Sequence[int]:
        rows = self.data_rows
        if not self.tail_rows:
            return rows[:HEAD_ROWS]
        return [*rows[:HEAD_ROWS], *rows[HEAD_ROWS:][-self.tail_rows :]]

    @property
    def shortened_rows(self) -> Sequence[int]:
        """Data rows that are not kept whole: the summarized ones and those given as text."""
        rows = self.data_rows[HEAD_ROWS:]
        return rows[: -self.tail_rows] if self.tail_rows else rows

    @property
    def summarized_rows(self) -> Sequence[int]:
        if not self.text_rows:
            return self.shortened_rows
        return [row for row in self.shortened_rows if row not in self.text_rows]

    @property
    def text_only_rows(self) -> range:
        """Rows below the kept rows of repeated blocks, whose cells are not drawn."""
        if not self.blocks or len(self._block_rows) <= HEAD_ROWS:
            return range(0)
        return range(self._block_rows[HEAD_ROWS - 1] + 1, self.bottom + 1)

    def text_only(self, row: int, column: int) -> bool:
        """Below the kept rows: any cell between blocks, and cells in the blocks' columns.

        Cells beside a block, such as a small table, keep their images.
        """
        if row not in self.text_only_rows:
            return False
        return row not in self._in_blocks or self.left <= column <= self.right

    def summarized(self, row: int, column: int) -> bool:
        if column not in self.columns or row in self.text_rows:
            return False
        if self.blocks:
            return row in self._block_summarized
        return row in self.shortened_rows


def _position(reference: str | None) -> tuple[int, int] | None:
    """Return the one-based (row, column) of an A1 reference."""
    match = REFERENCE.fullmatch(reference or "")
    if match is None:
        return None
    column = 0
    for char in match.group(1):
        column = column * 26 + ord(char) - 64
    return int(match.group(2)), column


def _column_name(column: int) -> str:
    return cell_ref(column - 1, 0)[:-1]


def _area(top: int, left: int, bottom: int, right: int) -> str:
    return f"{cell_ref(left - 1, top - 1)}:{cell_ref(right - 1, bottom - 1)}"


def read_tables(data: bytes, sheet_part: str) -> list[DataRange]:
    """Excel tables (ListObjects) of one worksheet, with their header and totals rows."""
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        return [
            DataRange(
                top=table["top"],
                bottom=table["bottom"],
                left=table["left"],
                right=table["right"],
                header_rows=table["headerRows"],
                totals_rows=table["totalsRows"],
                table=table["name"],
                names=table["columns"],
                excel_table=True,
            )
            for table in table_parts(archive, sheet_part)
        ]


def _similar(columns: set[int], other: set[int]) -> bool:
    """Whether two column sets share at least half of the larger one."""
    return 2 * len(columns & other) >= max(len(columns), len(other))


def _row_runs(columns_by_row: dict[int, set[int]]) -> list[tuple[int, int]]:
    """Consecutive rows in which each row shares at least half its columns with the previous one."""
    runs: list[tuple[int, int]] = []
    start = previous_row = 0
    previous: set[int] = set()
    for row in sorted(columns_by_row):
        columns = columns_by_row[row]
        similar = _similar(columns, previous)
        if start and row == previous_row + 1 and similar:
            previous_row, previous = row, columns
            continue
        if start:
            runs.append((start, previous_row))
        start = previous_row = row
        previous = columns
    if start:
        runs.append((start, previous_row))
    return runs


Grid = dict[int, dict[int, dict[str, Any]]]


def _layout(top: int, bottom: int, free: Grid) -> tuple[set[int], int] | None:
    """Columns and header rows of a run of rows that holds data, or None for text."""
    rows = bottom - top + 1
    # Only rows holding numbers, dates or other values read as data; text written
    # down a column, such as notes, would lose its words in a summary.
    values = [cell for row in range(top, bottom + 1) for cell in free[row].values()]
    if 2 * sum(cell["type"] not in TEXT_TYPES for cell in values) < rows:
        return None
    # The range spans columns filled in at least half its rows, so a few notes
    # beside a table do not widen it and stay as cells.
    filled = Counter(column for row in range(top, bottom + 1) for column in free[row])
    used = {column for column, count in filled.items() if 2 * count >= rows}
    if not used:
        return None
    first = free[top].values()
    # A text-only first row above values that are not all text reads as a header.
    header = all(cell["type"] in TEXT_TYPES for cell in first) and any(
        cell["type"] not in TEXT_TYPES
        for row in range(top + 1, bottom + 1)
        for cell in free[row].values()
    )
    return used, int(header)


@dataclass
class _Block:
    top: int
    bottom: int
    header: int
    used: set[int]
    # Header text by column; empty without a header row.
    names: dict[int, str]


@dataclass
class _Group:
    blocks: list[_Block]
    # Header text of the first block that has one.
    names: dict[int, str]

    def takes(self, block: _Block) -> bool:
        """Whether `block` continues this table: similar columns and, when both have
        header rows, mostly the same header text."""
        if not _similar(block.used, self.blocks[-1].used):
            return False
        if not (block.names and self.names):
            return True
        same = sum(block.names.get(column) == name for column, name in self.names.items())
        return 2 * same >= max(len(block.names), len(self.names))


def _repeated_ranges(runs: list[tuple[int, int]], free: Grid) -> list[DataRange]:
    """Blocks of one table repeated with a few other rows between them, as one range each."""
    groups: list[_Group] = []
    open_groups: list[_Group] = []
    def all_text(row: int) -> bool:
        return all(cell["type"] in TEXT_TYPES for cell in free[row].values())

    for top, bottom in runs:
        # A title just above the header can share half the header's columns and join
        # its run; narrower text-only rows above another text-only row are left out.
        while (
            bottom - top >= 2
            and all_text(top)
            and all_text(top + 1)
            and len(free[top]) < len(free[top + 1])
        ):
            top += 1
        layout = _layout(top, bottom, free) if bottom > top else None
        if layout is None:
            continue
        used, header = layout
        names = (
            {column: _value(cell).strip() for column, cell in free[top].items()} if header else {}
        )
        block = _Block(top, bottom, header, used, names)
        open_groups = [
            group for group in open_groups if top - group.blocks[-1].bottom - 1 <= MAX_GAP_ROWS
        ]
        # Blocks of another layout, such as totals, may lie between two blocks of a group.
        group = next((group for group in reversed(open_groups) if group.takes(block)), None)
        if group is None:
            group = _Group([], names)
            groups.append(group)
            open_groups.append(group)
        group.blocks.append(block)
        group.names = group.names or names
    candidates = []
    for group in groups:
        blocks = group.blocks
        data_rows = sum(block.bottom - block.top + 1 - block.header for block in blocks)
        if len(blocks) < 2 or data_rows < HEAD_ROWS + MIN_SUMMARIZED_ROWS:
            continue
        candidates.append((data_rows, group))
    # Rows between the blocks of a large group, such as totals, may repeat too; they
    # stay as cells, so a group overlapping a larger one is left out.
    ranges: list[DataRange] = []
    for _, group in sorted(candidates, key=lambda item: -item[0]):
        blocks = group.blocks
        top, bottom = blocks[0].top, blocks[-1].bottom
        if any(top <= other.bottom and other.top <= bottom for other in ranges):
            continue
        ranges.append(
            DataRange(
                top,
                bottom,
                min(min(block.used) for block in blocks),
                max(max(block.used) for block in blocks),
                header_rows=blocks[0].header,
                blocks=[(block.top, block.bottom, block.header) for block in blocks],
            )
        )
    return sorted(ranges, key=lambda item: item.top)


def _data_ranges(
    cells: list[dict[str, Any]], tables: list[DataRange], *, repeated: bool = False
) -> tuple[list[DataRange], Grid, Grid]:
    """Excel tables and detected ranges, with all cells and the cells outside Excel tables.

    With `repeated`, blocks of one table repeated with other rows between them form a
    range together; long runs outside such blocks are still ranges of their own.
    """
    grid: Grid = {}
    free: Grid = {}
    for cell in cells:
        position = _position(cell.get("cell"))
        if position is None:
            continue
        row, column = position
        grid.setdefault(row, {})[column] = cell
        # Ranges are detected beside Excel tables, never across their cells.
        if not any(table.contains(row, column) for table in tables):
            free.setdefault(row, {})[column] = cell
    ranges = list(tables)
    runs = _row_runs({row: set(values) for row, values in free.items()})
    # Last rows of the runs that became blocks; a block may leave out a title at its top.
    grouped: set[int] = set()
    if repeated:
        for item in _repeated_ranges(runs, free):
            ranges.append(item)
            grouped.update(bottom for _, bottom, _ in item.blocks)
    for top, bottom in runs:
        if bottom in grouped or bottom - top + 1 < HEAD_ROWS + MIN_SUMMARIZED_ROWS:
            continue
        layout = _layout(top, bottom, free)
        if layout is None:
            continue
        used, header = layout
        ranges.append(DataRange(top, bottom, min(used), max(used), header_rows=header))
    return ranges, grid, free


def _value(cell: dict[str, Any]) -> str:
    value = str(cell.get("display") or cell.get("text") or "")
    return number_text(value) if cell["type"] == "n" and "display" not in cell else value


def _clip(value: str) -> str:
    return value if len(value) <= MAX_VALUE_CHARS else value[: MAX_VALUE_CHARS - 1] + "…"


def _shown(cell: dict[str, Any]) -> str:
    return _clip(_value(cell))


def _cell_marks(evidence: dict[str, Any]) -> Callable[[dict[str, Any]], set[str]]:
    """Find the marks editors leave on a cell or a part of it: strike, red and yellow."""

    def rgb(value: object) -> str | None:
        return value[1:] if isinstance(value, str) and value.startswith("#") else None

    def marks(look: dict[str, Any]) -> set[str]:
        return {
            name
            for name, found in (
                ("strike", bool(look.get("strike"))),
                ("red", is_red(rgb(look.get("fontColor")))),
                ("yellow", is_yellow(rgb(look.get("fill")))),
            )
            if found
        }

    by_style = {index: marks(look) for index, look in (evidence.get("styles") or {}).items()}
    # The runs of a cell give the look of its whole text, which can undo that of its style.
    by_part: dict[str, set[str]] = {
        item["cell"]: set().union(*(marks(run) for run in item["runs"]))
        for item in evidence.get("richText") or []
    }

    def found(cell: dict[str, Any]) -> set[str]:
        whole = by_style.get(str(cell.get("style")), set())
        part = by_part.get(cell["cell"])
        return whole if part is None else part | (whole & {"yellow"})

    return found


def _sentence(cell: dict[str, Any]) -> bool:
    """Whether a text is more than a name, code or address, so a summary would lose its words."""
    if cell["type"] not in TEXT_TYPES:
        return False
    value = _value(cell).strip()
    return (
        sum(not char.isascii() for char in value) >= SENTENCE_CHARS
        or len(value.split()) >= SENTENCE_WORDS
    )


def _kind(cell: dict[str, Any]) -> str:
    if cell["type"] in TEXT_TYPES:
        return "text"
    if cell["type"] == "n":
        return "date" if "display" in cell else "number"
    return {"b": "boolean", "e": "error", "d": "date"}.get(cell["type"], "other")


def _column_summary(
    column: int,
    items: list[dict[str, Any]],
    header: str | None,
    data_rows: int,
    marks: Callable[[dict[str, Any]], set[str]],
) -> dict[str, Any]:
    result: dict[str, Any] = {"column": _column_name(column)}
    if header:
        result["header"] = header
    result["values"] = len(items)
    if data_rows > len(items):
        result["blank"] = data_rows - len(items)
    result["types"] = dict(Counter(_kind(cell) for cell in items))
    numbers = []
    for cell in items:
        if _kind(cell) == "number":
            try:
                numbers.append((float(cell["text"]), cell))
            except (TypeError, ValueError):
                continue
    if numbers:
        result["min"] = _shown(min(numbers, key=lambda item: item[0])[1])
        result["max"] = _shown(max(numbers, key=lambda item: item[0])[1])
    # Date serials carry display; ISO dates (t="d") keep their text.
    dates = sorted(
        str(cell.get("display") or cell.get("text"))
        for cell in items
        if _kind(cell) == "date" and (cell.get("display") or cell.get("text"))
    )
    if dates:
        result["earliest"], result["latest"] = dates[0], dates[-1]
    # Count whole values; only the values shown are shortened.
    counts = Counter(_value(cell) for cell in items)
    result["distinct"] = len(counts)
    common = [
        [_clip(value), count] for value, count in counts.most_common(TOP_VALUES) if count > 1
    ]
    if common:
        result["mostCommon"] = common
    if items:
        result["last"] = _shown(items[-1])
    formulas = [cell for cell in items if cell.get("formula") is not None]
    if formulas:
        result["formulas"] = len(formulas)
        example = next((cell for cell in formulas if cell["formula"]), None)
        if example is not None:
            result["formulaExample"] = {"cell": example["cell"], "formula": example["formula"]}
    marked: dict[str, list[int]] = {}
    for cell in items:
        position = _position(cell["cell"])
        for name in sorted(marks(cell)):
            if position is not None:
                marked.setdefault(name, []).append(position[0])
    if marked:
        result["marks"] = {
            name: {"cells": len(rows), "rows": _spans(rows, MAX_MARK_SPANS)}
            for name, rows in marked.items()
        }
    return result


def _spans(rows: Sequence[int], limit: int | None = None) -> str:
    """Row numbers as spans, such as "2-11" or "12-20, 25-30"; "…" stands for those over `limit`."""
    spans: list[list[int]] = []
    for row in rows:
        if spans and row == spans[-1][1] + 1:
            spans[-1][1] = row
        else:
            spans.append([row, row])
    shown = [f"{first}-{last}" if last > first else str(first) for first, last in spans]
    return ", ".join(shown if limit is None or len(shown) <= limit else [*shown[:limit], "…"])


def _summary(
    data: DataRange, grid: Grid, marks: Callable[[dict[str, Any]], set[str]]
) -> dict[str, Any]:
    rows = data.data_rows
    header_row = grid.get(data.first_data_row - 1, {}) if data.header_rows else {}
    columns = []
    for column in sorted(data.columns):
        items = [grid[row][column] for row in rows if column in grid.get(row, {})]
        offset = column - data.left
        header = data.names[offset] if offset < len(data.names) and data.names[offset] else None
        if header is None and column in header_row:
            header = _shown(header_row[column]) or None
        columns.append(_column_summary(column, items, header, len(rows), marks))
    result: dict[str, Any] = {"range": _area(data.top, data.left, data.bottom, data.right)}
    if data.table:
        result["table"] = data.table
    if data.blocks:
        result["repeatedBlocks"] = len(data.blocks)
    if data.header_rows:
        result["headerRows"] = _area(data.top, data.left, data.first_data_row - 1, data.right)
    if data.totals_rows:
        result["totalsRows"] = _area(data.last_data_row + 1, data.left, data.bottom, data.right)
    result["dataRows"] = len(rows)
    result["keptRows"] = _spans(data.kept_rows)
    if data.columns:
        result["summarizedRows"] = _spans(data.summarized_rows)
    if data.text_rows:
        result["textRows"] = _spans(sorted(data.text_rows))
    if data.yellow_blanks:
        result["yellowBlanks"] = data.yellow_blanks
    result["columns"] = columns
    return result


Painted = dict[int, dict[int, str]]


@dataclass
class Looks:
    """What only the saved sheet tells: the evidence holds cells with values alone."""

    # Fills of the cells without a value, by row and column.
    painted: Painted = field(default_factory=dict)
    hidden_rows: set[int] = field(default_factory=set)


def read_looks(data: bytes, sheet_part: str) -> Looks:
    looks = Looks()
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        styles = StyleTable.read(archive)
        root = ET.fromstring(archive.read(sheet_part))
    for row in root.iter(S + "row"):
        if row.get("hidden") in {"1", "true"} and (row.get("r") or "").isdigit():
            looks.hidden_rows.add(int(row.get("r", "")))
    for cell in root.iter(S + "c"):
        style, position = cell.get("s", "0"), _position(cell.get("r"))
        if position is None or not style.isdigit():
            continue
        if any(cell.find(S + tag) is not None for tag in ("v", "is", "f")):
            continue
        fill = styles.describe(int(style)).get("fill")
        if fill:
            looks.painted.setdefault(position[0], {})[position[1]] = str(fill)
    return looks


def _hidden(data: DataRange, hidden_rows: set[int]) -> bool:
    """Whether the images would show no row of the range, although some of its rows are visible."""
    drawn = {*range(data.top, data.first_data_row), *data.kept_rows}
    drawn.update(range(data.last_data_row + 1, data.bottom + 1))
    return drawn <= hidden_rows


def _drawn_by_fills(
    data: DataRange,
    grid: Grid,
    painted: Painted,
    styles: dict[str, dict[str, Any]],
    tables: list[DataRange],
) -> bool:
    """Whether cells without values are painted row by row, such as the bars of a Gantt chart.

    The bars can lie in columns next to the range and hold a few values, such as milestones.
    A fill that all rows share, such as a colored column, and one that most values of
    the same row have too, such as a banded row, say nothing more about single rows.
    """
    rows = data.data_rows
    # Columns of Excel tables beside the range show those tables, not this range.
    others = {
        column
        for table in tables
        if table is not data and table.top <= data.bottom and data.top <= table.bottom
        for column in range(table.left, table.right + 1)
    }
    fills: dict[int, Counter[str]] = {}
    telling: set[int] = set()
    filled: Counter[int] = Counter()
    for row in rows:
        cells = grid.get(row, {})
        filled.update(cells.keys())
        blanks = painted.get(row)
        if not blanks:
            continue
        own = Counter(
            styles.get(str(cell.get("style")), {}).get("fill")
            for column, cell in cells.items()
            if data.left <= column <= data.right
        )
        for column, fill in blanks.items():
            fills.setdefault(column, Counter())[fill] += 1
            if 2 * own[fill] <= own.total():
                telling.add(column)
    # Columns that belong together, with at most one empty column between them.
    used = {*filled, *fills, *grid.get(data.top, {})} - others
    left, right = data.left, data.right
    while near := {column for column in (left - 1, left - 2) if column in used}:
        left = min(near)
    while near := {column for column in (right + 1, right + 2) if column in used}:
        right = max(near)
    return any(
        left <= column <= right
        and column not in others
        and 2 * filled[column] < len(rows)
        and max(fills[column].values()) < len(rows)
        for column in telling
    )


def _widen_to_header(data: DataRange, grid: Grid, tables: list[DataRange]) -> None:
    """Take in the columns next to the range that its header names, such as rarely filled remarks."""
    if data.excel_table or not data.header_rows:
        return
    header = grid.get(data.top, {})

    def free(column: int) -> bool:
        """Named by the header, and not part of an Excel table further down."""
        return column in header and not any(
            table.left <= column <= table.right
            and table.top <= data.bottom
            and data.top <= table.bottom
            for table in tables
        )

    while free(data.left - 1):
        data.left -= 1
    while free(data.right + 1):
        data.right += 1


def _keep_telling_rows(
    data: DataRange,
    grid: Grid,
    marks: Callable[[dict[str, Any]], set[str]],
    commented: set[tuple[int, int]],
    painted: Painted,
) -> None:
    """Choose the rows between the kept ones that stay whole as text, and the columns to summarize.

    Those are rows with a comment, a sentence, a value in a column that has few, struck-through
    text, or a color that is not simply how most of its column looks. When they are most rows, all stay.
    """
    rows = data.shortened_rows
    all_rows = data.data_rows
    cells: dict[int, dict[int, dict[str, Any]]] = {}
    noticed: dict[int, list[int]] = {}
    for row in all_rows:
        for column, fill in painted.get(row, {}).items():
            if data.left <= column <= data.right and is_yellow(fill.removeprefix("#")):
                noticed.setdefault(column, []).append(row)
        for column, cell in grid.get(row, {}).items():
            if data.left <= column <= data.right:
                cells.setdefault(column, {})[row] = cell
    telling = {
        row for row, column in commented if row in rows and data.left <= column <= data.right
    }
    for column, blanks in noticed.items():
        # A yellow blank asks for a value; a column of them is only its look.
        if 2 * len(blanks) <= len(all_rows):
            data.yellow_blanks += [cell_ref(column - 1, row - 1) for row in blanks]
    for found in cells.values():
        between = sum(row in rows for row in found)
        if between < MIN_SUMMARIZED_ROWS or SPARSE_SHARE * len(found) <= len(all_rows):
            telling.update(found)
            continue
        counts = Counter(_value(cell) for cell in found.values())
        looks = {row: marks(cell) for row, cell in found.items()}
        usual = {
            name
            for name, count in Counter(name for look in looks.values() for name in look).items()
            # Struck-through text is deleted, however much of it there is.
            if name != "strike" and 2 * count > len(found)
        }
        for row, cell in found.items():
            if looks[row] - usual or (_sentence(cell) and counts[_value(cell)] == 1):
                telling.add(row)
    telling.intersection_update(rows)
    if 2 * len(telling) >= len(rows) or len(rows) - len(telling) < MIN_SUMMARIZED_ROWS:
        data.text_rows = set(rows)
        return
    data.text_rows = telling
    data.columns = {column for column, found in cells.items() if not telling.issuperset(row for row in found if row in rows)}


def summarize_tables(
    evidence: dict[str, Any],
    tables: list[DataRange],
    *,
    repeated: bool = False,
    careful: bool = False,
    looks: Callable[[], Looks] = Looks,
) -> dict[str, Any] | None:
    """Evidence with long data ranges shortened, or None when no range is long enough.

    With `careful`, only ranges of LONG_ROWS data rows are shortened; their last rows stay
    too, and rows that a summary would lose stay as text. `looks` gives what the evidence
    does not hold, and is read only when there is a long range. With `repeated`, a table repeated in blocks is summarized as one range; None when
    the sheet has no such blocks, since the result would not differ.
    """
    ranges, grid, free = _data_ranges(evidence["cells"], tables, repeated=repeated)
    marks = _cell_marks(evidence)
    commented = {
        position
        for key in ("comments", "threads")
        for item in evidence.get(key) or []
        if (position := _position(item.get("cell"))) is not None
    }
    seen: Looks | None = None
    long = []
    for item in ranges:
        source = grid if item.excel_table else free
        if careful:
            if len(item.data_rows) < LONG_ROWS:
                continue
            if not item.excel_table and any(
                table.left <= item.right
                and item.left <= table.right
                and table.top <= item.bottom
                and item.top <= table.bottom
                for table in tables
            ):
                # The cells of the Excel table would be counted as blanks of this range.
                continue
            seen = looks() if seen is None else seen
            item.tail_rows = TAIL_ROWS
            if _hidden(item, seen.hidden_rows) or _drawn_by_fills(
                item, grid, seen.painted, evidence.get("styles") or {}, tables
            ):
                continue
            _widen_to_header(item, source, tables)
            _keep_telling_rows(item, source, marks, commented, seen.painted)
            long.append(item)
            continue
        if len(item.summarized_rows) < MIN_SUMMARIZED_ROWS:
            continue
        # Columns with few values in the summarized rows keep their cells.
        item.columns = {
            column
            for column in range(item.left, item.right + 1)
            if sum(column in source.get(row, {}) for row in item.summarized_rows)
            >= MIN_SUMMARIZED_ROWS
        }
        if item.columns:
            long.append(item)
    if not long or (repeated and not any(item.blocks for item in long)):
        return None

    def kept(cell: dict[str, Any]) -> bool:
        position = _position(cell.get("cell"))
        if position is None:
            return True
        row, column = position
        in_table = any(table.contains(row, column) for table in tables)
        return not any(
            item.summarized(row, column) and (item.excel_table or not in_table) for item in long
        )

    repeated_ranges = [item for item in long if item.blocks]
    other_ranges = [item for item in ranges if not item.blocks]

    def text_only(cell: dict[str, Any]) -> bool:
        position = _position(cell.get("cell"))
        if position is None:
            return False
        row, column = position
        if careful:
            in_table = any(table.contains(row, column) for table in tables)
            return any(
                item.left <= column <= item.right
                and row in item.shortened_rows
                and (item.excel_table or not in_table)
                for item in long
            )
        # A table beside the blocks, such as an Excel table, keeps its images.
        return any(item.text_only(row, column) for item in repeated_ranges) and not any(
            item.contains(row, column) for item in other_ranges
        )

    # Below the first rows of repeated blocks, cells are given as text only, so the
    # rows between blocks do not spread the images over the whole sheet.
    cells = [
        {**cell, "inImages": False} if text_only(cell) else cell
        for cell in evidence["cells"]
        if kept(cell)
    ]
    result = {**evidence, "cells": cells}
    rich = evidence.get("richText")
    if isinstance(rich, list):
        # Partial formats of cells that were summarized away would keep their full text.
        present = {cell.get("cell") for cell in cells}
        remaining = [item for item in rich if item.get("cell") in present]
        if remaining:
            result["richText"] = remaining
        else:
            result.pop("richText", None)
    styles = evidence.get("styles")
    if isinstance(styles, dict):
        used = {str(cell["style"]) for cell in cells}
        described = {index: value for index, value in styles.items() if index in used}
        if described:
            result["styles"] = described
        else:
            result.pop("styles", None)
    result["dataSummaries"] = [
        _summary(item, grid if item.excel_table else free, marks)
        for item in sorted(long, key=lambda item: (item.top, item.left))
    ]
    result["dataSummaryPolicy"] = SUMMARY_POLICY
    if any(item.blocks for item in long):
        result["dataSummaryPolicy"] += " " + REPEATED_POLICY
    if any(item.yellow_blanks for item in long):
        result["dataSummaryPolicy"] += " " + YELLOW_BLANKS_POLICY
    if any(item.text_rows for item in long):
        result["dataSummaryPolicy"] += " " + TEXT_ROWS_POLICY
    return result


def _misfit(evidence: dict[str, Any], config: ContextConfig) -> SheetSkipError | None:
    if len(evidence["cells"]) > config.max_cells:
        return SheetSkipError(
            f"Sheet exceeds generation.limits.max_cells ({config.max_cells}); no content was truncated"
        )
    try:
        evidence_payload(evidence, config.max_input_chars)
    except SheetSkipError as exc:
        return exc
    return None


# How a sheet is shortened, from the most careful way to the shortest: long ranges with the
# rows that a summary would lose, then all ranges without them, then also without the rows of
# marks, whose number stays, then repeated tables too.
CAREFUL, SHORT, SHORTER, REPEATED = range(4)


def _shortened(
    evidence: dict[str, Any], data: bytes, sheet: dict[str, str], step: int
) -> dict[str, Any] | None:
    result = summarize_tables(
        evidence,
        read_tables(data, sheet["part"]),
        repeated=step == REPEATED,
        careful=step == CAREFUL,
        looks=lambda: read_looks(data, sheet["part"]),
    )
    if result is None or step in {CAREFUL, SHORT}:
        return result
    shorter = _without_mark_rows(result)
    # Without marks it would be the evidence of the step before again.
    return None if step == SHORTER and shorter == result else shorter


def _without_mark_rows(evidence: dict[str, Any]) -> dict[str, Any]:
    """The summaries with the number of marked cells, but not their rows."""

    def short(column: dict[str, Any]) -> dict[str, Any]:
        if "marks" not in column:
            return column
        counts = {name: {"cells": item["cells"]} for name, item in column["marks"].items()}
        return {**column, "marks": counts}

    summaries = [
        {**item, "columns": [short(column) for column in item["columns"]]}
        for item in evidence["dataSummaries"]
    ]
    return {**evidence, "dataSummaries": summaries}


def _step(summaries: list[dict[str, Any]]) -> int:
    """The step that made these summaries."""
    if any("repeatedBlocks" in item for item in summaries):
        return REPEATED
    # Only the careful step keeps the last rows, which makes two spans of kept rows.
    if any("," in item["keptRows"] for item in summaries):
        return CAREFUL
    marks = [
        mark
        for item in summaries
        for column in item["columns"]
        for mark in column.get("marks", {}).values()
    ]
    return SHORTER if marks and all("rows" not in mark for mark in marks) else SHORT


def _summaries(
    evidence: dict[str, Any],
    data: bytes,
    sheet: dict[str, str],
    config: ContextConfig,
    steps: Sequence[int],
) -> tuple[dict[str, Any] | None, SheetSkipError | None]:
    """The first summarized evidence that fits, or the last one tried and why it does not."""
    tried: dict[str, Any] | None = None
    problem: SheetSkipError | None = None
    for step in steps:
        summarized = _shortened(evidence, data, sheet, step)
        if summarized is None:
            continue
        tried, problem = summarized, _misfit(summarized, config)
        if problem is None:
            return summarized, None
    return tried, problem


def shortened_evidence(
    evidence: dict[str, Any],
    data: bytes,
    sheet: dict[str, str],
    config: ContextConfig,
    *,
    fewer_images: bool = False,
) -> dict[str, Any] | None:
    """Evidence shortened one step further, or None when there is no step left that fits.

    Evidence whose long ranges were already summarized can still be too long or need too
    many images once drawn; the sheet is then read again and shortened more. With
    `fewer_images`, the step that leaves the images as they are is skipped.
    """
    steps = [CAREFUL, SHORT, SHORTER, REPEATED]
    if fewer_images:
        steps.remove(SHORTER)
    if evidence.get("dataSummaries"):
        steps = [step for step in steps if step > _step(evidence["dataSummaries"])]
        if not steps:
            return None
        evidence = extract_sheet(data, sheet, max_cells=None, max_objects=config.max_objects)
        evidence.pop("previousFingerprint", None)
        evidence.pop("legacyFingerprint", None)
    summarized, problem = _summaries(evidence, data, sheet, config, steps)
    return None if problem is not None else summarized


def whole_evidence(
    data: bytes, sheet: dict[str, str], config: ContextConfig
) -> dict[str, Any] | None:
    """The evidence with no range shortened, or None when it does not fit the limits."""
    evidence = extract_sheet(data, sheet, max_cells=None, max_objects=config.max_objects)
    evidence.pop("previousFingerprint", None)
    evidence.pop("legacyFingerprint", None)
    return evidence if _misfit(evidence, config) is None else None


def fit_evidence(
    evidence: dict[str, Any], data: bytes, sheet: dict[str, str], config: ContextConfig
) -> dict[str, Any]:
    """Shorten long data ranges, and shorten more while the cell and character limits need it."""
    careful, problem = _summaries(evidence, data, sheet, config, [CAREFUL])
    if careful is not None and problem is None:
        return careful
    # A summary of few, scattered values can be longer than the values themselves.
    problem = _misfit(evidence, config)
    if problem is None:
        return evidence
    summarized, remaining = _summaries(evidence, data, sheet, config, [SHORT, SHORTER, REPEATED])
    if summarized is None:
        raise problem
    if remaining is not None:
        raise SheetSkipError(
            f"{remaining} Long data ranges were summarized, but the sheet still does not fit."
        )
    return summarized
