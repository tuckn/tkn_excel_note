"""Deterministic workbook evidence and the unabridged text used to verify citations."""

from __future__ import annotations

import json
import unicodedata
from dataclasses import dataclass
from typing import Any

from .adapters.sheet_text import SheetText, TableBlock
from .context_source import InputLimitError
from .models import SheetInventory, WorkbookInfo

SHEET_CHARS = 4_000
MIN_SHEET_CHARS = 500
TOTAL_CHARS = 120_000
FIRST_ROWS = 5
LAST_ROWS = 3


def normalized(text: str) -> str:
    return " ".join(unicodedata.normalize("NFKC", text).casefold().split())


def _size(value: Any) -> int:
    return len(json.dumps(value, ensure_ascii=False, separators=(",", ":")))


def _share(parts: list[str], budget: int) -> list[str]:
    """Use a common cap, redistributing unused space from short parts."""
    low, high = 0, budget
    while low < high:
        mid = (low + high + 1) // 2
        if sum(min(mid, len(part)) for part in parts) <= budget:
            low = mid
        else:
            high = mid - 1
    return [part[:low] for part in parts]


def _table(table: TableBlock) -> list[str]:
    count = len(table.rows)
    header = f"Table {table.name} ({table.area}), {count} rows: " + " | ".join(
        f"{letter}: {label}" for letter, label in table.columns
    )
    rows = table.rows[:FIRST_ROWS]
    tail = table.rows[max(FIRST_ROWS, count - LAST_ROWS) :]
    omitted = count - len(rows) - len(tail)
    lines = [header]
    for index, row in enumerate([*rows, *tail]):
        if omitted and index == FIRST_ROWS:
            lines.append(f"[{omitted} rows omitted]")
        lines.append(f"Row {row.number}: " + " | ".join(row.cells))
    return lines


@dataclass
class _Summary:
    parts: list[str]

    def fit(self, cap: int) -> tuple[str, bool]:
        # Keep a share for drawings, discussions and each sampled table row. Thus
        # lowering the workbook budget does not cut the last revision off the end.
        available = max(0, cap - max(0, len(self.parts) - 1))
        parts = _share(self.parts, available)
        text = "\n".join(parts)
        return text[:cap], parts != self.parts or len(text) > cap


def _summary(text: SheetText) -> _Summary:
    cells = []
    groups = []
    for line in text.lines:
        if isinstance(line, str):
            cells.append(line)
        else:
            groups.extend(_table(line))
    groups.extend(
        "\n".join(lines)
        for lines in (cells, text.drawings, text.connectors, text.discussions)
        if lines
    )
    return _Summary(groups)


def image_candidates(
    info: WorkbookInfo, sheets: list[dict[str, str]], limit: int
) -> list[tuple[str, str | None]]:
    candidates = []
    for sheet in sheets:
        inv = info.sheet_inventory.get(sheet["id"], SheetInventory())
        drawings = (inv.shapes, inv.images, inv.charts)
        if (
            sheet["state"] == "visible"
            and sheet["part"].startswith("xl/worksheets/")
            and any((count or 0) > 0 for count in drawings)
        ):
            candidates.append((sum(n or 0 for n in drawings), sheet["name"], inv.content_range))
    priority = sorted(candidates, key=lambda item: -item[0])[:limit]
    selected = {name for _, name, _ in priority}
    return [(name, area) for _, name, area in candidates if name in selected]


@dataclass
class OverviewInput:
    evidence: dict[str, Any]
    truncated: list[str]
    chars: int


def build_input(
    info: WorkbookInfo,
    sheets: list[dict[str, str]],
    texts: dict[str, SheetText],
    images: list[str],
    max_chars: int | None,
    partial_ranges: dict[str, str] | None = None,
) -> OverviewInput:
    limit = min(TOTAL_CHARS, max_chars if max_chars is not None else TOTAL_CHARS)
    rows = []
    summaries = []
    for sheet in sheets:
        inv = info.sheet_inventory.get(sheet["id"], SheetInventory())
        rows.append(
            dict(
                name=sheet["name"],
                state=sheet["state"],
                worksheet=sheet["part"].startswith("xl/worksheets/"),
                cells=inv.populated_cells,
                tables=inv.tables,
                shapes=inv.shapes,
                images=inv.images,
                charts=inv.charts,
            )
        )
        summaries.append(_summary(texts[sheet["name"]]))
    evidence: dict[str, Any] = {
        "fileName": info.path.name,
        "title": info.core.get("title", ""),
        "subject": info.core.get("subject", ""),
        "keywords": info.core.get("keywords", ""),
        "comments": info.core.get("description", ""),
        "sheetCount": len(sheets),
        "imageSheets": images,
        "sheets": rows,
    }

    if partial_ranges:
        evidence["partialImageRanges"] = partial_ranges

    def fit(cap: int) -> int:
        for row, summary in zip(rows, summaries, strict=True):
            text, cut = summary.fit(cap)
            row.update(text=text, truncated=cut)
        return _size(evidence)

    def settle() -> bool:
        """Give every sheet the largest common cap that fits; False when none does."""
        if fit(SHEET_CHARS) <= limit:
            return True
        low, high = MIN_SHEET_CHARS, SHEET_CHARS
        while low < high:
            mid = (low + high + 1) // 2
            if fit(mid) <= limit:
                low = mid
            else:
                high = mid - 1
        return fit(low) <= limit

    if not settle():
        # The file name and the sheet list identify the workbook, and the sheet text
        # tells what it is for. Document properties only add to them: they are
        # shortened, then left out, before any sheet text is.
        for keep in (MIN_SHEET_CHARS, 0):
            for field in ("comments", "keywords", "subject", "title"):
                if _size(evidence) > limit:
                    evidence[field] = evidence[field][:keep]
        if not settle():
            # Below the minimum allocation, omit whole summaries starting at the end,
            # and mark every omission.
            size = _size(evidence)
            for row in reversed(rows):
                if size <= limit:
                    break
                if not row["text"]:
                    continue
                before = _size(row)
                row.update(text="", truncated=True)
                size -= before - _size(row)
    truncated = [str(row["name"]) for row in rows if row["truncated"]]
    chars = _size(evidence)
    if chars > limit:
        # Without the file name and the sheet list, two workbooks would give the same
        # input, and the overview saved for one would be reused for the other.
        raise InputLimitError(
            "generation.limits.max_input_chars is too small for a workbook overview: "
            f"the file name and the sheet list need {chars} characters"
        )
    return OverviewInput(evidence, truncated, chars)
