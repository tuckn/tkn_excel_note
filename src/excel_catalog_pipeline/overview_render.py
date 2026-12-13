"""Render the selected diagram sheets together in one disposable Excel session."""

from __future__ import annotations

import importlib
from contextlib import closing
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .context_source import ContextError, rendering_snapshot
from .excel_render import (
    ExcelRefusedError,
    covering_range,
    drawn_bounds,
    fitted_page,
    keeps_refusing,
    workbook_snapshot,
)
from .models import ContextConfig
from .render_process import run_with_time_limit

MAX_EDGE = 1200
CROP_WIDTH_POINTS = 2400
CROP_HEIGHT_POINTS = 1700


@dataclass
class RenderedOverviews:
    images: dict[str, Path] = field(default_factory=dict)
    partial_ranges: dict[str, str] = field(default_factory=dict)
    warnings: dict[str, str] = field(default_factory=dict)


def render_overviews(
    data: bytes,
    extension: str,
    sheets: list[tuple[str, str | None]],
    directory: Path,
    config: ContextConfig,
) -> RenderedOverviews:
    return run_with_time_limit(
        _render_workbook,
        (data, extension, sheets, directory, config.image_dpi),
        config.max_render_seconds,
    )


def _print_area(ws: Any, address: str | None) -> Any:
    # A saved content range excludes formatting-only cells. Shapes can lie outside it.
    extent = ws.Range(address) if address else None
    used = ws.UsedRange
    if extent is not None:
        # UsedRange also covers the full width of a merged title and the blank
        # formatted cells of a form, so the area ends where it ends. It starts at the
        # content: cells above or left of it that only hold formatting could fill a
        # cropped page with nothing to read.
        last = ws.Cells.Item(
            max(extent.Row + extent.Rows.Count, used.Row + used.Rows.Count) - 1,
            max(extent.Column + extent.Columns.Count, used.Column + used.Columns.Count) - 1,
        )
        extent = ws.Range(ws.Cells.Item(extent.Row, extent.Column), last)
    elif ws.Application.WorksheetFunction.CountA(used):
        extent = used
    shapes = [ws.Shapes.Item(index) for index in range(1, ws.Shapes.Count + 1)]
    drawn = [drawn_bounds(shape) for shape in shapes if shape.Visible]
    if not drawn:
        return extent
    # Not TopLeftCell and BottomRightCell: for a shape turned by other than a right angle
    # they leave out its ends.
    lefts, tops, rights, bottoms = zip(*drawn, strict=True)
    corners = covering_range(ws, min(lefts), min(tops), max(rights), max(bottoms))
    if extent is None:
        return corners
    first = ws.Cells.Item(min(extent.Row, corners.Row), min(extent.Column, corners.Column))
    last = ws.Cells.Item(
        max(extent.Row + extent.Rows.Count, corners.Row + corners.Rows.Count) - 1,
        max(extent.Column + extent.Columns.Count, corners.Column + corners.Columns.Count) - 1,
    )
    return ws.Range(first, last)


def _fitting_count(items: Any, origin: float, limit: float, *, rows: bool) -> int:
    """Find the last complete row or column within the point limit, keeping at least one."""
    low, high = 1, int(items.Count)
    while low < high:
        middle = (low + high + 1) // 2
        item = items.Item(middle)
        edge = item.Top + item.Height if rows else item.Left + item.Width
        if edge - origin <= limit:
            low = middle
        else:
            high = middle - 1
    return low


def _top_left(ws: Any, area: Any, width: float, height: float) -> Any:
    rows = _fitting_count(area.Rows, area.Top, height, rows=True)
    columns = _fitting_count(area.Columns, area.Left, width, rows=False)
    first = ws.Cells.Item(area.Row, area.Column)
    last = ws.Cells.Item(area.Row + rows - 1, area.Column + columns - 1)
    return ws.Range(first, last)


def _render_sheet(ws: Any, address: str | None, pdf: Path, pdfium: Any, dpi: int) -> str | None:
    """Write a nonblank PNG. Return its cropped address, an empty string for a full page,
    or None if nothing was drawn.
    """
    area = _print_area(ws, address)
    if area is None or min(area.Width, area.Height) <= 0:
        return None
    ws.Select(Replace=True)
    setup = fitted_page(ws, landscape=area.Width >= area.Height)
    setup.DifferentFirstPageHeaderFooter = setup.OddAndEvenPagesHeaderFooter = False
    setup.PrintComments = -4142
    # Draft printing leaves out shapes and pictures, which are why the sheet is drawn.
    setup.Draft = False
    partial = ""
    while True:
        setup.PrintArea = area.Address
        # Two pages suffice to distinguish a fitted page from an overflowing sheet.
        ws.ExportAsFixedFormat(
            Type=0,
            Filename=str(pdf),
            From=1,
            To=2,
            IncludeDocProperties=False,
            IgnorePrintAreas=False,
            OpenAfterPublish=False,
        )
        with closing(pdfium.PdfDocument(str(pdf))) as document:
            if not len(document):
                raise ContextError("Excel produced an empty PDF")
            if len(document) == 1:
                with closing(document[0]) as page:
                    scale = min(dpi / 72, MAX_EDGE / max(page.get_width(), page.get_height()))
                    with (
                        closing(page.render(scale=scale)) as bitmap,
                        bitmap.to_pil().convert("RGB") as picture,
                    ):
                        if all(low == 255 for low, _ in picture.getextrema()):
                            return None
                        picture.save(pdf.with_suffix(".png"))
                        return partial
        # Printer settings can split even a smaller area. Keep shrinking from the
        # same top-left cell until the recorded range is exactly the single page sent.
        width, height = CROP_WIDTH_POINTS, CROP_HEIGHT_POINTS
        if area.Width <= width and area.Height <= height:
            width, height = area.Width / 2, area.Height / 2
        cropped = _top_left(ws, area, width, height)
        if cropped.Address == area.Address:
            raise ContextError("Excel could not fit the top-left range on one page")
        area = cropped
        partial = str(area.Address)
        setup.Orientation = 2 if area.Width >= area.Height else 1


def _render_workbook(
    data: bytes,
    extension: str,
    sheets: list[tuple[str, str | None]],
    directory: Path,
    dpi: int,
) -> RenderedOverviews:
    pdfium = importlib.import_module("pypdfium2")
    snapshot = directory / ("snapshot" + extension)
    snapshot.write_bytes(rendering_snapshot(data, unprotect_sheets=True))
    result = RenderedOverviews()
    with workbook_snapshot(snapshot) as workbook:
        app = getattr(workbook, "Application", None)
        for index, (name, address) in enumerate(sheets, 1):
            pdf = directory / f"{index:03d}.pdf"
            try:
                partial = _render_sheet(workbook.Worksheets(name), address, pdf, pdfium, dpi)
            except Exception as exc:
                if keeps_refusing(app):
                    # Excel shows a question; every further sheet would fail the same way.
                    raise ExcelRefusedError(str(exc)) from exc
                result.warnings[name] = str(exc)
                continue
            if partial is None:
                result.warnings[name] = "No visible content in the printed range"
                continue
            result.images[name] = pdf.with_suffix(".png")
            if partial:
                result.partial_ranges[name] = partial
    return result
