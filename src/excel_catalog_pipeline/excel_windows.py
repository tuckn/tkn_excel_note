"""Find the windows of an Excel that runs on a desktop nobody sees.

Excel can ask something after it starts, such as its privacy notice. It then refuses
every call, Quit included, until someone answers. Rendering starts Excel on a desktop
of its own, so nobody sees the question; its title is what can be reported after the
instance has been verified.
"""

from __future__ import annotations

import ctypes
import functools
import os
import sys
import uuid
from dataclasses import dataclass
from typing import Any

HIDDEN_DESKTOP = "tkn-excel-note"
# Read and enumerate only.
_READ_ACCESS = 0x0041
# The workbook window; its title names the workbook, not a question.
_MAIN_WINDOW = "XLMAIN"
_MAX_TITLES = 3
_MAX_TITLE_CHARS = 200


@dataclass(frozen=True)
class Window:
    process: int
    kind: str
    title: str
    visible: bool


def hidden_desktop_name(process: int | None = None) -> str:
    """The prefix for desktops created by a rendering process."""
    return f"{HIDDEN_DESKTOP}-{os.getpid() if process is None else process}"


def new_hidden_desktop_name() -> str:
    return f"{hidden_desktop_name()}-{uuid.uuid4().hex}"


def windows_on(desktop: str | None) -> list[Window]:
    """Top-level windows on a desktop, or on that of this thread."""
    if sys.platform != "win32":
        return []
    from ctypes import wintypes

    user32 = _user32()
    handle = None
    if desktop is not None:
        handle = user32.OpenDesktopW(desktop, 0, False, _READ_ACCESS)
        if not handle:
            raise ctypes.WinError(ctypes.get_last_error())
    found: list[Window] = []

    def add(hwnd: int, _: int) -> bool:
        process = wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(process))
        kind, title = ctypes.create_unicode_buffer(256), ctypes.create_unicode_buffer(1024)
        user32.GetClassNameW(hwnd, kind, len(kind))
        # For another process this reads the stored title, so a hung window cannot block it.
        user32.GetWindowTextW(hwnd, title, len(title))
        visible = bool(user32.IsWindowVisible(hwnd))
        found.append(Window(int(process.value), kind.value, title.value, visible))
        return True

    try:
        if not user32.EnumDesktopWindows(handle, _enum_callback()(add), 0):
            raise ctypes.WinError(ctypes.get_last_error())
    finally:
        if handle:
            user32.CloseDesktop(handle)
    return found


def open_titles(process: int, desktop: str) -> list[str]:
    """Titles of the windows a process shows besides its workbook, on the named desktop
    and on that of this thread, where Excel starts when it cannot be hidden."""
    titles = []
    for window in [*windows_on(desktop), *windows_on(None)]:
        title = " ".join(window.title.split())[:_MAX_TITLE_CHARS]
        shown = window.process == process and window.visible and window.kind != _MAIN_WINDOW
        if shown and title and title not in titles:
            titles.append(title)
    return titles[:_MAX_TITLES]


def quoted(titles: list[str]) -> str:
    return ", ".join(f'"{title}"' for title in titles)


@functools.cache
def _enum_callback() -> Any:
    from ctypes import wintypes

    return ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)


@functools.cache
def _user32() -> Any:
    """A private user32 instance, so these signatures do not affect other callers."""
    from ctypes import wintypes

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.OpenDesktopW.argtypes = [
        wintypes.LPCWSTR,
        wintypes.DWORD,
        wintypes.BOOL,
        wintypes.DWORD,
    ]
    user32.OpenDesktopW.restype = wintypes.HANDLE
    user32.CloseDesktop.argtypes = [wintypes.HANDLE]
    user32.CloseDesktop.restype = wintypes.BOOL
    user32.EnumDesktopWindows.argtypes = [wintypes.HANDLE, _enum_callback(), wintypes.LPARAM]
    user32.EnumDesktopWindows.restype = wintypes.BOOL
    user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
    user32.GetWindowThreadProcessId.restype = wintypes.DWORD
    user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.GetClassNameW.restype = ctypes.c_int
    user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    user32.GetWindowTextW.restype = ctypes.c_int
    user32.IsWindowVisible.argtypes = [wintypes.HWND]
    user32.IsWindowVisible.restype = wintypes.BOOL
    return user32
