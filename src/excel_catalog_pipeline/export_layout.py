"""Body of an export: extracted text per sheet, and one note split into linked files."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field

from .adapters.sheet_text import (
    SheetText,
    TableBlock,
    plain_markdown,
    table_markdown,
    table_records,
)
from .sheet_layout import BLOCK

EXTRACTION_LEGEND = (
    "Saved values without recalculation, one worksheet row per line as `cell: value`; "
    "formulas follow in code spans, dates use ISO form and `<br>` is a line break inside a cell. "
    "Excel tables are tables here, with the worksheet row of each line and the letter of each "
    "column. Drawings and comments follow the cells."
)
MARKS_LEGEND = (
    "`~~text~~` is struck through in the workbook, `{color:RRGGBB}text{/color}` is red text "
    "and `==text==` is on a yellow fill of its cell or shape; other colors are not marked."
)
ALL_COLORS_LEGEND = (
    "`~~text~~` is struck through in the workbook, `{color:RRGGBB}text{/color}` has that "
    "text color and `==text==` is on a yellow fill of its cell or shape."
)
UNAVAILABLE = "Extraction unavailable for this sheet type or saved sheet data."
# A table above either limit goes to its own file when the note is split.
LARGE_TABLE_ROWS = 30
LARGE_TABLE_CHARS = 8000
INVALID_NAME = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
RESERVED_NAME = re.compile(r"(?i)CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9]")
MANIFEST = "manifest.json"
DRAWINGS = "drawings.jsonl"


def safe_name(name: str, fallback: str) -> str:
    """A file name without characters Windows refuses, at most 80 characters."""
    text = re.sub(r"\s+", " ", INVALID_NAME.sub(" ", name)).strip(" .")
    text = text[:80].rstrip(" .") or fallback
    # Windows reserves these names whatever follows their first period.
    stem, period, rest = text.partition(".")
    return f"{stem}_{period}{rest}" if RESERVED_NAME.fullmatch(stem.strip()) else text


def link_path(path: str) -> str:
    """Escape what a link would read as an escape, a fragment, a reference or a query."""
    for character in "%#&?":
        path = path.replace(character, f"%{ord(character):02X}")
    return path


def link(label: str, path: str) -> str:
    """A Markdown link; angle brackets keep spaces and parentheses in the path readable."""
    label = label.replace("[", "\\[").replace("]", "\\]")
    path = link_path(path)
    return f"[{label}](<{path}>)" if re.search(r"[\s()<>]", path) else f"[{label}]({path})"


def is_large(table: TableBlock) -> bool:
    size = sum(len(cell) for row in table.rows for cell in row.cells)
    return len(table.rows) > LARGE_TABLE_ROWS or size > LARGE_TABLE_CHARS


def table_pointer(table: TableBlock, path: str) -> str:
    columns = ", ".join(f"{plain_markdown(name)} ({letter})" for letter, name in table.columns)
    return (
        f"**Table: {table.name} ({table.area})**\n\n"
        f"{len(table.rows)} rows; columns: {columns}. "
        f"All rows, one JSON object per line: {link(path.rsplit('/', 1)[-1], path)}"
    )


def extraction_body(
    sheet: SheetText,
    *,
    marks: bool,
    files: dict[str, str] | None = None,
    all_colors: bool = False,
) -> str:
    """Text under a sheet's `Extracted Text` heading.

    `files` maps the name of each table kept in a file of its own to the link to it.
    """
    if sheet.status == "unavailable":
        return UNAVAILABLE
    parts: list[str] = []
    items: list[str] = []

    def flush() -> None:
        if items:
            parts.append("\n".join(items))
            items.clear()

    for line in sheet.lines:
        if isinstance(line, str):
            items.append("- " + line)
            continue
        flush()
        path = (files or {}).get(line.name)
        parts.append(table_pointer(line, path) if path else table_markdown(line))
    items.extend("- " + line.replace("\n", "\n  ") for line in sheet.drawings + sheet.discussions)
    flush()
    if not parts:
        return "No text extracted."
    legend = EXTRACTION_LEGEND
    if sheet.has_merged_cells:
        legend += " A range like B2:B5 marks merged cells."
    if any(line.startswith("Image at ") for line in sheet.drawings):
        legend += " `Image at` gives the occupied cells (the group for grouped images)."
    if any(line.startswith("Chart at ") for line in sheet.drawings):
        legend += " `Chart at` gives the occupied cells."
    if any(line.startswith("Connector: ") for line in sheet.drawings):
        legend += " `Connector`: → points to the target, ↔ points both ways, — has no arrowhead."
    if marks:
        legend += " " + (ALL_COLORS_LEGEND if all_colors else MARKS_LEGEND)
    return "\n\n".join([legend, *parts])


@dataclass
class SplitPlan:
    """Files of a split export, relative to its folder; `tables` by table name."""

    sheets: dict[str, str] = field(default_factory=dict)  # sheet id to file path
    tables: dict[str, str] = field(default_factory=dict)  # table name to file path
    files: dict[str, str] = field(default_factory=dict)  # file path to content

    def table_links(self, prefix: str) -> dict[str, str]:
        return {name: prefix + path for name, path in self.tables.items()}


def plan_split(sheets: list[dict[str, str]], texts: dict[str, SheetText]) -> SplitPlan:
    """Name one file per worksheet and per large table, and write the tables' rows."""
    plan = SplitPlan()
    width = max(2, len(str(len(sheets))))
    used: set[str] = set()
    for position, sheet in enumerate(sheets, 1):
        text = texts.get(sheet["name"])
        if text is None or text.status == "unavailable":
            continue
        plan.sheets[sheet["id"]] = (
            f"sheets/{position:0{width}d}_{safe_name(sheet['name'], 'sheet')}.md"
        )
        for table in text.lines:
            if isinstance(table, str) or not is_large(table) or table.name in plan.tables:
                continue
            name = safe_name(table.name, "table")
            while name.casefold() in used:
                name += "_"
            used.add(name.casefold())
            path = f"tables/{name}.jsonl"
            plan.tables[table.name] = path
            plan.files[path] = "".join(
                json.dumps(record, ensure_ascii=False) + "\n"
                for record in table_records(table, sheet["name"])
            )
    drawings = [
        json.dumps({"sheet": sheet["name"], **record}, ensure_ascii=False, separators=(",", ":"))
        for sheet in sheets if sheet["name"] in texts
        for record in texts[sheet["name"]].drawing_records
    ]
    if drawings:
        plan.files[DRAWINGS] = '{"_file":"drawings","_schemaVersion":"1.0"}\n' + "\n".join(drawings) + "\n"
    return plan


def _block(name: str, blocks: dict[str, str]) -> str:
    return re.sub(
        r"(?m)^<!-- excel-catalog:(?:begin|end) [^\n]+ -->\n?", "", blocks.get(name, "")
    ).strip()


def _counts(text: SheetText) -> tuple[int, int, int, int]:
    return len(text.struck), len(text.colored), len(text.highlighted), len(text.discussions)


def _changes(
    book: str,
    index_path: str,
    sheets: list[dict[str, str]],
    texts: dict[str, SheetText],
    all_colors: bool,
) -> str:
    lines = [f"# Revision marks: {book}", "", "Index: " + link(book + ".md", index_path), ""]
    found = False
    for sheet in sheets:
        text = texts.get(sheet["name"])
        if text is None or not any(_counts(text)):
            continue
        found = True
        lines.extend(["## " + sheet["name"].replace("\n", " "), ""])
        for title, entries in (
            ("Struck through", [f"- {cell}: {value}" for cell, value in text.struck]),
            (
                "Colored text" if all_colors else "Red text",
                [f"- {cell}: {value}" for cell, value in text.colored],
            ),
            ("Yellow fill", [f"- {cell}: {value}" for cell, value in text.highlighted]),
            (
                "Threads and comments",
                ["- " + line.replace("\n", "\n  ") for line in text.discussions],
            ),
        ):
            if entries:
                lines.extend(["### " + title, "", *entries, ""])
    if not found:
        lines.extend(
            [
                "No struck-through text, "
                + ("colored" if all_colors else "red")
                + " text, yellow fills or comments were found.",
                "",
            ]
        )
    return "\n".join(lines).rstrip() + "\n"


def split_note(
    text: str,
    *,
    book: str,
    index_name: str,
    folder: str,
    sheets: list[dict[str, str]],
    texts: dict[str, SheetText],
    plan: SplitPlan,
    summaries: dict[str, str],
    images: dict[str, int],
    all_colors: bool = False,
) -> tuple[str, dict[str, str]]:
    """Turn the single note into an index and the files of its folder.

    `text` is the note with its managed markers. `summaries` and `images` give the AI
    summary and the number of source images of each described sheet, by sheet id.
    Returns the index and each file's content by path relative to the folder.
    """
    matches = list(BLOCK.finditer(text))
    blocks = {match["name"]: match.group() for match in matches}
    head = (text[: matches[0].start()] if matches else text).rstrip()
    files = dict(plan.files)
    rows = []
    for position, sheet in enumerate(sheets, 1):
        key = sheet["id"]
        name = sheet["name"].replace("\n", " ").replace("|", "\\|")
        path = plan.sheets.get(key)
        if path is None:
            rows.append([str(position), name, *[""] * 8])
            continue
        content = texts[sheet["name"]]
        heading = _block("context-" + key, blocks) or _block("sheet-heading-" + key, blocks)
        body = "\n\n".join(
            part
            for part in (
                f"# {book} / " + sheet["name"].replace("\n", " "),
                "Index: " + link(index_name, "../../" + index_name),
                heading.replace("](img/", "](../img/"),
                _block("sheet-text-" + key, blocks),
            )
            if part
        )
        files[path] = body + "\n"
        tables = [table for table in content.lines if not isinstance(table, str)]
        listed = "<br>".join(
            (
                link(table.name, f"{folder}/{plan.tables[table.name]}")
                if table.name in plan.tables
                else table.name
            )
            + f" ({len(table.rows)} rows)"
            for table in tables
        )
        struck, colored, highlighted, discussions = _counts(content)
        rows.append(
            [
                str(position),
                link(sheet["name"].replace("\n", " "), f"{folder}/{path}").replace(
                    "|", "\\|"
                ),
                f"{len(body):,}",
                listed.replace("|", "\\|"),
                str(images[key]) if key in images else "",
                str(struck or ""),
                str(colored or ""),
                str(highlighted or ""),
                str(discussions or ""),
                summaries.get(key, "").replace("\n", " ").replace("|", "\\|"),
            ]
        )
    header = [
        "#",
        "Sheet",
        "Characters",
        "Tables",
        "Images",
        "Struck",
        "Colored" if all_colors else "Red",
        "Highlighted",
        "Comments",
        "Summary",
    ]
    # Images and summaries exist only for sheets described by AI.
    keep = [
        index
        for index, title in enumerate(header)
        if title not in {"Images", "Summary"} or any(row[index] for row in rows)
    ]
    table = [
        "| " + " | ".join(header[index] for index in keep) + " |",
        "| " + " | ".join("---:" if header[index] == "#" else "---" for index in keep) + " |",
        *("| " + " | ".join(row[index] for index in keep) + " |" for row in rows),
    ]
    files["changes.md"] = _changes(book, "../" + index_name, sheets, texts, all_colors)
    overview = _block("context-workbook", blocks)
    home = link_path(folder)
    overview = re.sub(r"\]\(img/([^)\s]*)\)", lambda m: f"](<{home}/img/{m[1]}>)", overview)
    parts = [
        head,
        _block("workbook-map", blocks),
        overview,
        _block("sheet-contexts", blocks),
        "\n".join(table),
        "Characters: length of the sheet's file. Struck, "
        + ("Colored" if all_colors else "Red")
        + " and Highlighted: cells and shapes with struck-through text, "
        + ("colored" if all_colors else "red")
        + " text or a yellow fill; a group of shapes counts once. Comments: threads and notes. "
        + "Lists of them: "
        + link("changes.md", f"{folder}/changes.md"),
    ]
    if DRAWINGS in files:
        parts.append(link(DRAWINGS, f"{folder}/{DRAWINGS}") +
                     " lists each drawing, its position and any connections, one JSON object per line.")
    return "\n\n".join(part for part in parts if part) + "\n", files
