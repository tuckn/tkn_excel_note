"""Excel starts on a hidden desktop, so its progress windows never reach the screen."""

from __future__ import annotations

import contextlib
import ctypes
import multiprocessing
import os
import threading
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest

from excel_catalog_pipeline import excel_render, overview_render
from excel_catalog_pipeline.cover_render import render_cover
from excel_catalog_pipeline.excel_windows import hidden_desktop_name
from tests.helpers import create_workbook

ORIGINAL = 0x100
HIDDEN = 0x200


class FakeDesktopApi:
    """Stands in for both user32 and kernel32."""

    def __init__(self, *, created: int = HIDDEN, moves: tuple[bool, ...] = (True, True)) -> None:
        self.calls: list[tuple[Any, ...]] = []
        self.created = created
        self.moves = list(moves)

    def GetCurrentThreadId(self) -> int:  # noqa: N802 - Windows API name
        return 7

    def GetThreadDesktop(self, thread: int) -> int:  # noqa: N802
        self.calls.append(("get", thread))
        return ORIGINAL

    def CreateDesktopW(self, name, device, mode, flags, access, security) -> int:  # noqa: N802
        self.calls.append(("create", name, access))
        return self.created

    def SetThreadDesktop(self, handle: int) -> bool:  # noqa: N802
        self.calls.append(("set", handle))
        return self.moves.pop(0)

    def CloseDesktop(self, handle: int) -> bool:  # noqa: N802
        self.calls.append(("close", handle))
        return True


@pytest.fixture
def desktop(monkeypatch):
    def install(api: FakeDesktopApi, platform: str = "win32") -> FakeDesktopApi:
        monkeypatch.setattr(excel_render, "_desktop_api", lambda: (api, api))
        monkeypatch.setattr(excel_render, "sys", SimpleNamespace(platform=platform))
        # Windows-only in ctypes; these tests also run elsewhere.
        monkeypatch.setattr(excel_render.ctypes, "get_last_error", lambda: 5, raising=False)
        return api

    return install


def test_thread_moves_to_the_hidden_desktop_and_back(desktop) -> None:
    api = desktop(FakeDesktopApi())
    with excel_render._hidden_desktop() as name:
        assert api.calls == [
            ("get", 7),
            ("create", name, excel_render.HIDDEN_DESKTOP_ACCESS),
            ("set", HIDDEN),
        ]
        assert name.startswith(hidden_desktop_name() + "-")
    assert api.calls[3:] == [("set", ORIGINAL), ("close", HIDDEN)]
    # Never the right to switch the desktop the user sees.
    assert not excel_render.HIDDEN_DESKTOP_ACCESS & 0x0100


def test_thread_moves_back_after_an_error(desktop) -> None:
    api = desktop(FakeDesktopApi())
    with pytest.raises(RuntimeError), excel_render._hidden_desktop():
        raise RuntimeError("Synthetic rendering error")
    assert api.calls[-2:] == [("set", ORIGINAL), ("close", HIDDEN)]


def test_handle_stays_open_while_the_thread_cannot_move_back(desktop) -> None:
    api = desktop(FakeDesktopApi(moves=(True, False)))
    with excel_render._hidden_desktop():
        pass
    assert api.calls[-1] == ("set", ORIGINAL)


def test_rendering_stops_when_the_thread_cannot_move(desktop) -> None:
    api = desktop(FakeDesktopApi(moves=(False,)))
    with pytest.raises(excel_render.ContextError, match="Could not enter"), excel_render._hidden_desktop():
        pytest.fail("rendering must not start")
    assert api.calls[-2:] == [("set", HIDDEN), ("close", HIDDEN)]


def test_rendering_stops_without_a_hidden_desktop(desktop) -> None:
    api = desktop(FakeDesktopApi(created=0))
    with pytest.raises(excel_render.ContextError, match="Could not create"), excel_render._hidden_desktop():
        pytest.fail("rendering must not start")
    assert not [call for call in api.calls if call[0] in {"set", "close"}]


def test_other_platforms_do_not_touch_desktops(monkeypatch) -> None:
    def unavailable() -> None:
        raise AssertionError("Windows API used outside Windows")

    monkeypatch.setattr(excel_render, "_desktop_api", unavailable)
    monkeypatch.setattr(excel_render, "sys", SimpleNamespace(platform="linux"))
    with pytest.raises(excel_render.ContextError, match="private Windows desktop"), excel_render._hidden_desktop():
        pytest.fail("rendering must not start")


def test_excel_starts_after_the_thread_moved(monkeypatch) -> None:
    events: list[str] = []

    @contextlib.contextmanager
    def hidden():
        events.append("hidden")
        yield "private"
        events.append("back")

    sheet = SimpleNamespace()
    workbook = SimpleNamespace(
        Worksheets=lambda name: sheet, Close=lambda **kwargs: events.append("close")
    )
    app = SimpleNamespace(
        Workbooks=SimpleNamespace(Open=lambda path, **kwargs: workbook),
        Quit=lambda: events.append("quit"),
    )
    pythoncom = SimpleNamespace(
        CoInitialize=lambda: events.append("init"),
        CoUninitialize=lambda: events.append("uninit"),
    )
    client = SimpleNamespace(DispatchEx=lambda name: events.append("excel") or app)

    def import_module(name):
        events.append("import " + name)
        return pythoncom if name == "pythoncom" else client

    monkeypatch.setattr(excel_render, "_hidden_desktop", hidden)
    monkeypatch.setattr(excel_render, "process_ids", frozenset)
    monkeypatch.setattr(excel_render, "excel_started", lambda *args: SimpleNamespace())
    monkeypatch.setattr(excel_render, "leave_excel", lambda excel: None)
    monkeypatch.setattr(excel_render.importlib, "import_module", import_module)
    monkeypatch.setattr(excel_render.os, "name", "nt")
    with excel_render.worksheet_snapshot(Path("snapshot.xlsx"), "Data") as ws:
        assert ws is sheet
    assert events == [
        "hidden",
        "import pythoncom",
        "import win32com.client",
        "init",
        "excel",
        "close",
        "quit",
        "uninit",
        "back",
    ]


def shape(left, top, width, height, rotation=0.0, visible=True):
    return SimpleNamespace(
        Left=left, Top=top, Width=width, Height=height, Rotation=rotation, Visible=visible
    )


@pytest.mark.parametrize(
    ("rotation", "expected"),
    [
        (0, (100, 220, 500, 300)),
        (180, (100, 220, 500, 300)),
        # A wide frame turned by a right angle is tall, around the same center.
        (90, (260, 60, 340, 460)),
        (270, (260, 60, 340, 460)),
        (45, (130.3, 90.3, 469.7, 429.7)),
        (315, (130.3, 90.3, 469.7, 429.7)),
    ],
)
def test_bounds_of_a_turned_shape_are_those_drawn(rotation, expected) -> None:
    bounds = excel_render.drawn_bounds(shape(100, 220, 400, 80, rotation))
    assert bounds == pytest.approx(expected, abs=0.05)


class FailingShape(SimpleNamespace):
    @property
    def Rotation(self) -> float:  # noqa: N802 - Excel API name
        raise self.error


def test_objects_without_a_rotation_keep_their_frame() -> None:
    frame = {"Left": 10, "Top": 20, "Width": 30, "Height": 40}
    unsupported = OSError("Synthetic: no such property")
    unsupported.hresult = -2147352567
    assert excel_render.drawn_bounds(FailingShape(**frame, error=unsupported)) == (10, 20, 40, 60)
    # Excel being busy is no answer, so it must not pass for "not turned".
    busy = OSError("Synthetic: call was rejected by callee")
    busy.hresult = -2147418111
    with pytest.raises(OSError, match="rejected"):
        excel_render.drawn_bounds(FailingShape(**frame, error=busy))


class GridSheet:
    """Columns of 50 points and rows of 20 points; text only in A11:B12."""

    def __init__(self, *shapes) -> None:
        self.Shapes = SimpleNamespace(Count=len(shapes), Item=lambda index: shapes[index - 1])
        self.Cells = SimpleNamespace(Item=self.cell)
        self.UsedRange = self.Range((11, 1), (12, 2))

    @staticmethod
    def cell(row, column):
        return SimpleNamespace(
            Row=row, Column=column, Top=(row - 1) * 20.0, Left=(column - 1) * 50.0
        )

    def Range(self, first, last=None):  # noqa: N802 - Excel API name
        if last is None:
            return self.UsedRange
        (top, left), (bottom, right) = (
            (item.Row, item.Column) if isinstance(item, SimpleNamespace) else item
            for item in (first, last)
        )
        return SimpleNamespace(
            Row=top,
            Column=left,
            Rows=SimpleNamespace(Count=bottom - top + 1),
            Columns=SimpleNamespace(Count=right - left + 1),
        )


@pytest.mark.parametrize(
    ("drawn", "expected"),
    [
        ([], (11, 1, 12, 2)),
        # A picture right of and below the last cell with text.
        ([shape(310, 410, 900, 180)], (11, 1, 30, 25)),
        # Turned around its center: rows 4 to 24, not only rows 12 to 16.
        ([shape(110, 230, 400, 80, 90)], (4, 1, 24, 8)),
        ([shape(110, 230, 400, 80, 45)], (6, 1, 22, 10)),
        ([shape(310, 410, 900, 180, visible=False)], (11, 1, 12, 2)),
    ],
)
def test_overview_covers_drawings_outside_the_cells(drawn, expected) -> None:
    area = overview_render._print_area(GridSheet(*drawn), "A11:B12")
    assert (
        area.Row,
        area.Column,
        area.Row + area.Rows.Count - 1,
        area.Column + area.Columns.Count - 1,
    ) == expected


native = pytest.mark.skipif(
    os.name != "nt" or os.environ.get("TKN_EXCEL_NOTE_NATIVE_TESTS") != "1",
    reason="Set TKN_EXCEL_NOTE_NATIVE_TESTS=1 on Windows with desktop Excel",
)


def in_new_thread(function):
    """Run on a thread without windows, which starts on the desktop the user sees."""
    outcome: dict[str, Any] = {}

    def run() -> None:
        try:
            outcome["value"] = function()
        except BaseException as exc:
            outcome["error"] = exc

    thread = threading.Thread(target=run)
    thread.start()
    thread.join()
    if "error" in outcome:
        raise outcome["error"]
    return outcome["value"]


def windows_on_screen() -> set[int]:
    from ctypes import wintypes

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    callback_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def collect() -> set[int]:
        found: set[int] = set()

        def add(hwnd, _):
            found.add(int(hwnd))
            return True

        user32.EnumWindows(callback_type(add), 0)
        return found

    return in_new_thread(collect)


def in_new_process(function, *args):
    """Run in a new interpreter. A thread that rendered a cover may stay on the hidden
    desktop, and Excel started later from any thread of that process starts there too."""
    context = multiprocessing.get_context("spawn")
    with ProcessPoolExecutor(max_workers=1, mp_context=context) as pool:
        return pool.submit(function, *args).result()


def excel_on_screen(workbook: Path) -> bool:
    with excel_render.worksheet_snapshot(workbook, "Data") as ws:
        # EnumWindows also lists hidden windows, but only on the caller's desktop.
        return int(ws.Application.Hwnd) in windows_on_screen()


def cover(data: bytes) -> bytes:
    return render_cover(data, ".xlsx", "Data", "A1:Q50", 600)


@native
def test_native_excel_is_off_screen_and_draws_a_cover(tmp_path) -> None:
    workbook = create_workbook(tmp_path / "synthetic.xlsx")
    data = workbook.read_bytes()
    assert in_new_process(excel_on_screen, workbook) is False
    assert in_new_process(cover, data)
    assert workbook.read_bytes() == data
