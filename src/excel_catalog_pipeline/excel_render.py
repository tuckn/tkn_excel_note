"""Shared isolated Excel session for rendering disposable workbook snapshots."""

from __future__ import annotations

import ctypes
import functools
import importlib
import logging
import math
import os
import sys
import time
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

from .context_source import ContextError
from .excel_windows import new_hidden_desktop_name, open_titles, quoted
from .render_process import (
    ExcelProcess,
    end_excel,
    excel_outcome,
    excel_started,
    leave_excel,
    process_ids,
)

# Excel refuses calls from other programs while it shows a question: RPC_E_CALL_REJECTED,
# RPC_E_SERVERCALL_RETRYLATER and RPC_E_SERVERCALL_REJECTED.
REFUSALS = {0x80010001, 0x8001010A, 0x8001010B}
# An Excel that is only busy answers again within this time.
REFUSAL_WAIT_SECONDS = 5.0
REFUSAL_POLL_SECONDS = 0.25

# Read, enumerate, create windows, menus and hooks, write; not DESKTOP_SWITCHDESKTOP.
HIDDEN_DESKTOP_ACCESS = 0x00CF


class ExcelRefusedError(Exception):
    """Raised inside a session once keeps_refusing() has found that Excel refuses calls."""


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
def _hidden_desktop() -> Iterator[str]:
    """Move this thread to the hidden desktop while it starts and drives Excel.

    Excel shows a "Publishing..." progress window during each PDF export even when it
    is hidden itself; on this desktop both stay off screen.

    COM starts Excel on the desktop of the thread that creates it. A thread that
    already owns windows cannot move; in that case rendering must not start.
    """
    if sys.platform != "win32":
        raise ContextError("A private Windows desktop is required for Excel rendering.")
    try:
        user32, kernel32 = _desktop_api()
    except (AttributeError, OSError) as exc:
        raise ContextError("Could not access the private desktop for Excel rendering.") from exc
    original = user32.GetThreadDesktop(kernel32.GetCurrentThreadId())
    name = new_hidden_desktop_name()
    desktop = user32.CreateDesktopW(name, None, None, 0, HIDDEN_DESKTOP_ACCESS, None)
    if not desktop:
        raise ContextError(
            f"Could not create the private desktop (Windows error {ctypes.get_last_error()}); "
            "Excel rendering was not started."
        )
    if not original or not user32.SetThreadDesktop(desktop):
        error = ctypes.get_last_error()
        user32.CloseDesktop(desktop)
        raise ContextError(
            f"Could not enter the private desktop (Windows error {error}); "
            "Excel rendering was not started."
        )
    try:
        yield name
    finally:
        # COM can keep its own window on this thread after Excel quits. The thread then
        # cannot move back and stays on the hidden desktop, so its handle stays open.
        if user32.SetThreadDesktop(original):
            user32.CloseDesktop(desktop)


@contextmanager
def workbook_snapshot(snapshot: Path) -> Iterator[Any]:
    if os.name != "nt":
        raise ContextError("Sheet rendering requires Windows and installed desktop Microsoft Excel")
    # Importing pythoncom gives this thread a COM window, after which it cannot move.
    with _hidden_desktop() as desktop, _excel_session(snapshot, desktop) as workbook:
        yield workbook


@contextmanager
def worksheet_snapshot(snapshot: Path, sheet: str) -> Iterator[Any]:
    with workbook_snapshot(snapshot) as workbook:
        ws = workbook.Worksheets(sheet)
        ws.Visible = -1
        yield ws


@contextmanager
def _excel_session(snapshot: Path, desktop: str) -> Iterator[Any]:
    try:
        pythoncom = importlib.import_module("pythoncom")
        client = importlib.import_module("win32com.client")
    except ImportError as exc:
        raise ContextError(
            "Rendering dependencies are missing; reinstall with uv tool install . --reinstall"
        ) from exc
    app = workbook = excel = None
    failed = True
    pythoncom.CoInitialize()
    try:
        earlier = process_ids()
        try:
            candidate = client.DispatchEx("Excel.Application")
        except Exception as exc:
            raise ContextError(
                "Could not start and verify Excel. An unverified Excel instance may still be running."
            ) from exc
        try:
            excel = excel_started(candidate, earlier, desktop)
        except OSError as exc:
            raise ContextError(
                "Could not verify the Excel instance on the private desktop. "
                "Rendering stopped without closing it; it may still be running."
            ) from exc
        if excel is None:
            logging.getLogger(__name__).warning("Excel instance verification failed; not closing it.")
            raise ContextError(
                "Could not verify a newly started Excel on the private desktop. "
                "Rendering stopped without closing the unverified Excel; it may still be running."
            )
        app = candidate
        logging.getLogger(__name__).info("Verified a new Excel instance on the private desktop.")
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
        failed = False
    except ContextError:
        raise
    except Exception as exc:
        # The error does not tell: setting a property that Excel refuses raises
        # AttributeError, and a short refusal only means that Excel was busy. Nor does a
        # window alone, as Excel also shows its progress in one.
        refused = isinstance(exc, ExcelRefusedError) or (app is not None and keeps_refusing(app))
        titles: list[str] = []
        if refused and excel is not None:
            try:
                titles = open_titles(excel.pid, desktop)
            except OSError as window_error:
                logging.getLogger(__name__).warning("Could not inspect Excel windows: %s", window_error)
        if not refused:
            raise
        outcome = "unknown" if excel is None else end_excel(excel)
        app = workbook = excel = None
        raise _waiting_error(titles, outcome) from exc
    finally:
        try:
            _quit(app, workbook, excel, failed=failed)
        finally:
            pythoncom.CoUninitialize()


def refuses_calls(app: Any) -> bool:
    """Whether Excel turns calls away, as it does while it shows a question."""
    try:
        # Any call will do. Asked directly, as pywin32 can turn the refusal of a property
        # it has not read before into an AttributeError.
        if hasattr(app, "_oleobj_"):
            app._oleobj_.GetIDsOfNames(0, "Hwnd")
        else:
            app.Hwnd  # noqa: B018
    except Exception as exc:
        return (getattr(exc, "hresult", None) or 0) & 0xFFFFFFFF in REFUSALS
    return False


def keeps_refusing(app: Any) -> bool:
    """Whether Excel still refuses calls after the time one that is only busy needs."""
    deadline = time.monotonic() + REFUSAL_WAIT_SECONDS
    while refuses_calls(app):
        if time.monotonic() >= deadline:
            return True
        time.sleep(REFUSAL_POLL_SECONDS)
    return False


def _waiting_error(titles: list[str], outcome: str) -> ContextError:
    if titles:
        return ContextError(
            f"Excel is waiting for an answer to {quoted(titles)} in a window that may be off screen. "
            f"Start Excel yourself, answer it, and run this again. {excel_outcome(outcome)}"
        )
    return ContextError(
        "Excel does not accept calls from this tool, and shows no window that tells why. "
        "Start Excel yourself, check whether it asks something, and run this again. "
        f"{excel_outcome(outcome)}"
    )


def _quit(app: Any, workbook: Any, excel: ExcelProcess | None, *, failed: bool) -> None:
    """Close the disposable workbook and its Excel; stop an Excel that does not quit.

    After a failed render its error matters more than one from closing, which is logged.
    """
    error: Exception | None = None
    try:
        if workbook is not None:
            workbook.Close(SaveChanges=False)
    except Exception as exc:
        error = exc
    accepted = False
    try:
        if app is not None:
            app.Quit()
            accepted = True
    except Exception as exc:
        error = exc
    if excel is not None:
        if accepted:
            logging.getLogger(__name__).info("Requested the verified Excel instance to quit.")
            leave_excel(excel)
        else:
            outcome = end_excel(excel)
            logging.getLogger(__name__).info("Verified Excel cleanup: %s.", outcome)
            if outcome != "running":
                error = None
    if error is None:
        return
    if not failed:
        raise error
    logging.getLogger(__name__).warning("Could not close Excel after the error: %s", error)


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
