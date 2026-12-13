"""Shared isolated Excel session for rendering disposable workbook snapshots."""

from __future__ import annotations

import ctypes
import functools
import importlib
import logging
import math
import os
import sys
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

from .context_source import ContextError
from .render_process import excel_started

# Excel shows a "Publishing..." progress window during each PDF export even when it is
# hidden. Started from a thread on this desktop, Excel and that window stay off screen.
HIDDEN_DESKTOP = "tkn-excel-note"
# Read, enumerate, create windows, menus and hooks, write; not DESKTOP_SWITCHDESKTOP.
HIDDEN_DESKTOP_ACCESS = 0x00CF


@functools.cache
def _desktop_api() -> tuple[Any, Any]:
    """Private user32 and kernel32 instances, so these signatures do not affect other callers."""
    from ctypes import wintypes

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.CreateDesktopW.argtypes = [
        wintypes.LPCWSTR,
        wintypes.LPCWSTR,
        ctypes.c_void_p,
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.c_void_p,
    ]
    user32.CreateDesktopW.restype = wintypes.HANDLE
    user32.GetThreadDesktop.argtypes = [wintypes.DWORD]
    user32.GetThreadDesktop.restype = wintypes.HANDLE
    user32.SetThreadDesktop.argtypes = [wintypes.HANDLE]
    user32.SetThreadDesktop.restype = wintypes.BOOL
    user32.CloseDesktop.argtypes = [wintypes.HANDLE]
    user32.CloseDesktop.restype = wintypes.BOOL
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.GetCurrentThreadId.argtypes = []
    kernel32.GetCurrentThreadId.restype = wintypes.DWORD
    return user32, kernel32


@contextmanager
def _hidden_desktop() -> Iterator[None]:
    """Move this thread to the hidden desktop while it starts and drives Excel.

    COM starts Excel on the desktop of the thread that creates it. A thread that
    already owns windows cannot move; Excel then starts as before and its progress
    window may appear.
    """
    if sys.platform != "win32":
        yield
        return
    try:
        user32, kernel32 = _desktop_api()
    except (AttributeError, OSError):
        yield
        return
    original = user32.GetThreadDesktop(kernel32.GetCurrentThreadId())
    desktop = user32.CreateDesktopW(HIDDEN_DESKTOP, None, None, 0, HIDDEN_DESKTOP_ACCESS, None)
    if not desktop:
        _not_hidden("create the hidden desktop", ctypes.get_last_error())
        yield
        return
    if not original or not user32.SetThreadDesktop(desktop):
        error = ctypes.get_last_error()
        user32.CloseDesktop(desktop)
        _not_hidden("move to the hidden desktop", error)
        yield
        return
    try:
        yield
    finally:
        # COM can keep its own window on this thread after Excel quits. The thread then
        # cannot move back and stays on the hidden desktop, so its handle stays open.
        if user32.SetThreadDesktop(original):
            user32.CloseDesktop(desktop)


def _not_hidden(step: str, error: int) -> None:
    logging.getLogger(__name__).info(
        "Could not %s (Windows error %d); Excel's progress window may appear.", step, error
    )


@contextmanager
def workbook_snapshot(snapshot: Path) -> Iterator[Any]:
    if os.name != "nt":
        raise ContextError("Sheet rendering requires Windows and installed desktop Microsoft Excel")
    # Importing pythoncom gives this thread a COM window, after which it cannot move.
    with _hidden_desktop(), _excel_session(snapshot) as workbook:
        yield workbook


@contextmanager
def worksheet_snapshot(snapshot: Path, sheet: str) -> Iterator[Any]:
    with workbook_snapshot(snapshot) as workbook:
        ws = workbook.Worksheets(sheet)
        ws.Visible = -1
        yield ws


@contextmanager
def _excel_session(snapshot: Path) -> Iterator[Any]:
    try:
        pythoncom = importlib.import_module("pythoncom")
        client = importlib.import_module("win32com.client")
    except ImportError as exc:
        raise ContextError(
            "Rendering dependencies are missing; reinstall with uv tool install . --reinstall"
        ) from exc
    app = workbook = None
    pythoncom.CoInitialize()
    try:
        app = client.DispatchEx("Excel.Application")
        # Lets a rendering time limit stop this instance, and only this one.
        excel_started(app)
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False
        app.AutomationSecurity = 3
        workbook = app.Workbooks.Open(
            str(snapshot),
            UpdateLinks=0,
            ReadOnly=True,
            IgnoreReadOnlyRecommended=True,
            AddToMru=False,
            Password="",
            WriteResPassword="",
            Notify=False,
        )
        app.Calculation = -4135
        yield workbook
    finally:
        try:
            if workbook is not None:
                workbook.Close(SaveChanges=False)
        finally:
            try:
                if app is not None:
                    app.Quit()
            finally:
                pythoncom.CoUninitialize()


def _rotation(shape: Any) -> float:
    """Clockwise degrees a shape is turned by; 0 for objects without a rotation."""
    try:
        return float(shape.Rotation)
    except Exception as exc:
        # 0x8001xxxx: Excel did not answer, which says nothing about the shape.
        if (getattr(exc, "hresult", 0) & 0xFFFF0000) == 0x80010000:
            raise
        return 0.0


def drawn_bounds(shape: Any) -> tuple[float, float, float, float]:
    """Left, top, right and bottom of a shape in points, as it is drawn on the sheet.

    Excel gives the frame of a turned shape as it was before turning about its center,
    so a wide picture turned by 90 degrees reaches above and below that frame.
    """
    left, top = float(shape.Left), float(shape.Top)
    width, height = float(shape.Width), float(shape.Height)
    degrees = _rotation(shape) % 180
    if degrees:
        sine, cosine = math.sin(math.radians(degrees)), abs(math.cos(math.radians(degrees)))
        center_x, center_y = left + width / 2, top + height / 2
        width, height = width * cosine + height * sine, width * sine + height * cosine
        left, top = center_x - width / 2, center_y - height / 2
    return left, top, left + width, top + height


def covering_range(ws: Any, left: float, top: float, right: float, bottom: float) -> Any:
    """The cells that cover a rectangle given in points from the top-left of the sheet."""

    def index_at(position: float, *, rows: bool) -> int:
        low, high = 1, 1048576 if rows else 16384
        while low < high:
            mid = (low + high + 1) // 2
            cell = ws.Cells.Item(mid, 1) if rows else ws.Cells.Item(1, mid)
            value = float(cell.Top if rows else cell.Left)
            if value <= position:
                low = mid
            else:
                high = mid - 1
        return low

    first = ws.Cells.Item(index_at(top, rows=True), index_at(left, rows=False))
    last = ws.Cells.Item(index_at(bottom, rows=True), index_at(right, rows=False))
    return ws.Range(first, last)


def fitted_page(ws: Any, *, landscape: bool) -> Any:
    """Set the disposable worksheet to print one fitted page per range."""
    ws.ResetAllPageBreaks()
    setup = ws.PageSetup
    setup.Orientation = 2 if landscape else 1
    setup.PaperSize = 8  # A3, fitted in both directions.
    setup.Zoom = False
    setup.FitToPagesWide = 1
    setup.FitToPagesTall = 1
    for side in ("Left", "Right", "Top", "Bottom"):
        setattr(setup, side + "Margin", 8)
    for side in ("Left", "Center", "Right"):
        setattr(setup, side + "Header", "")
        setattr(setup, side + "Footer", "")
    setup.PrintTitleRows = ""
    setup.PrintTitleColumns = ""
    setup.PrintGridlines = False
    setup.PrintHeadings = False
    return setup
