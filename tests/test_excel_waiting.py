"""An Excel that waits for an answer off screen is named in the error and always ended."""

from __future__ import annotations

import contextlib
import os
import subprocess
import sys
import threading
import time
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest

from excel_catalog_pipeline import (
    excel_render,
    excel_windows,
    overview_render,
    render_process,
)
from excel_catalog_pipeline.context_source import ContextError, SheetSkipError
from excel_catalog_pipeline.models import ContextConfig
from tests.helpers import create_workbook
from tests.test_render_process import _has_exited, native, windows_only

QUESTION = "Synthetic question"
TITLE = "Microsoft respects your privacy"


class Refused(Exception):
    def __init__(self, code: int = 0x80010001) -> None:
        super().__init__("Call was rejected by callee.")
        self.hresult = code - (1 << 32)


class FakeExcel:
    """Refuses its first `refusals` calls, as Excel does until its question is answered."""

    def __init__(self, refusals: float = float("inf"), quits: bool = True) -> None:
        self.__dict__.update(refusals=refusals, quits=quits, calls=[])
        self.__dict__["Workbooks"] = SimpleNamespace(Open=self._open)

    def _answer(self) -> None:
        if self.refusals > 0:
            self.__dict__["refusals"] -= 1
            raise Refused()

    @property
    def Hwnd(self) -> int:  # noqa: N802 - Excel API name
        self._answer()
        return 4000

    def __setattr__(self, name: str, value: Any) -> None:
        # pywin32 hides the refusal of a property behind this error.
        try:
            self._answer()
        except Refused:
            raise AttributeError(f"Property 'Excel.Application.{name}' can not be set.") from None

    def _open(self, path: str, **kwargs: Any) -> Any:
        self._answer()
        close = lambda **_: self.calls.append("close")  # noqa: E731
        return SimpleNamespace(Close=close, Worksheets=lambda name: SimpleNamespace())

    def Quit(self) -> None:  # noqa: N802
        self.calls.append("quit")
        if not self.quits:
            raise Refused(0x8001010A)
        self._answer()


@pytest.fixture
def session(monkeypatch):
    """Run one session with a fake Excel whose process and windows are given."""
    ended: list[str] = []
    process = SimpleNamespace(pid=4001)

    def run(app: FakeExcel, body=lambda: None, *, titles=(), identified=True) -> list[str]:
        found = process if identified else None
        monkeypatch.setattr(excel_render, "_hidden_desktop", contextlib.nullcontext)
        monkeypatch.setattr(excel_render, "processes_on", lambda desktop: frozenset())
        monkeypatch.setattr(excel_render, "excel_started", lambda app, earlier: found)
        monkeypatch.setattr(excel_render, "find_excel", lambda desktop, earlier: found)
        monkeypatch.setattr(excel_render, "open_titles", lambda pid, desktop: list(titles))
        monkeypatch.setattr(excel_render, "end_excel", lambda _: ended.append("stop") or "stopped")
        monkeypatch.setattr(excel_render, "leave_excel", lambda _: ended.append("leave"))
        monkeypatch.setattr(excel_render, "REFUSAL_WAIT_SECONDS", 0.05)
        monkeypatch.setattr(excel_render, "REFUSAL_POLL_SECONDS", 0.01)
        com = SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: ended.append("com"))
        client = SimpleNamespace(DispatchEx=lambda name: app)
        modules = {"pythoncom": com, "win32com.client": client}
        monkeypatch.setattr(excel_render.importlib, "import_module", modules.__getitem__)
        monkeypatch.setattr(excel_render.os, "name", "nt")
        with excel_render.workbook_snapshot(Path("snapshot.xlsx")):
            body()
        return ended

    run.ended = ended
    return run


def test_a_question_at_the_start_is_named_and_its_excel_stopped(session) -> None:
    app = FakeExcel()
    with pytest.raises(ContextError) as caught:
        session(app, titles=[TITLE])
    assert f'"{TITLE}"' in str(caught.value)
    assert "Start Excel yourself, answer it" in str(caught.value)
    assert "Stopped the Excel instance" in str(caught.value)
    # Every sheet would meet the same question, so this is not one sheet to skip.
    assert not isinstance(caught.value, SheetSkipError)
    # Excel refuses Quit as well, so it is not asked.
    assert app.calls == [] and session.ended == ["stop", "com"]


def test_a_refusal_found_while_rendering_is_not_asked_again(session, monkeypatch) -> None:
    def body() -> None:
        monkeypatch.setattr(excel_render, "keeps_refusing", lambda app: pytest.fail("asked again"))
        raise excel_render.ExcelRefusedError("Synthetic sheet error")

    with pytest.raises(ContextError, match=TITLE):
        session(FakeExcel(refusals=0), body, titles=[TITLE])
    assert session.ended == ["stop", "com"]


def test_an_excel_found_later_is_reported_to_the_parent(monkeypatch) -> None:
    reported = []
    excel = SimpleNamespace(pid=4001, handle=7)
    assert render_process.report_found(excel) is excel
    monkeypatch.setattr(render_process, "_announce", lambda *item: reported.append(item))
    monkeypatch.setattr(render_process, "_handle_creation_time", lambda handle: 99)
    assert render_process.report_found(excel) is excel
    assert render_process.report_found(None) is None
    assert reported == [(4001, 99)]


def test_a_refusal_is_seen_where_pywin32_hides_it() -> None:
    def refuse(*args: Any) -> None:
        raise Refused()

    # Reading app.Hwnd would raise AttributeError here.
    app = SimpleNamespace(_oleobj_=SimpleNamespace(GetIDsOfNames=refuse))
    assert excel_render.refuses_calls(app)
    app._oleobj_.GetIDsOfNames = lambda *args: 1
    assert not excel_render.refuses_calls(app)


def test_a_refusal_without_a_window_still_explains_what_to_do(session) -> None:
    with pytest.raises(ContextError, match="check whether it asks something") as caught:
        session(FakeExcel(), identified=False)
    assert "could not be identified and may still be running" in str(caught.value)
    assert session.ended == ["com"]


def test_an_error_is_kept_when_excel_was_only_busy(session) -> None:
    app = FakeExcel(refusals=2)
    with pytest.raises(AttributeError, match="can not be set"):
        # Its progress window is no question.
        session(app, titles=["Publishing..."])
    assert app.calls == ["quit"] and session.ended == ["leave", "com"]


def test_other_errors_do_not_blame_an_open_window(session) -> None:
    def body() -> None:
        raise RuntimeError("Synthetic rendering error")

    app = FakeExcel(refusals=0)
    with pytest.raises(RuntimeError, match="Synthetic"):
        session(app, body, titles=["Publishing..."])
    assert app.calls == ["close", "quit"] and session.ended == ["leave", "com"]


def test_an_excel_that_refuses_to_quit_is_stopped_and_the_result_kept(session) -> None:
    app = FakeExcel(refusals=0, quits=False)
    assert session(app) == ["stop", "com"]
    assert app.calls == ["close", "quit"]


def test_an_unidentified_excel_that_refuses_to_quit_is_reported(session, caplog) -> None:
    with pytest.raises(Refused):
        session(FakeExcel(refusals=0, quits=False), identified=False)

    def body() -> None:
        raise RuntimeError("Synthetic rendering error")

    # The first error says more than the one from closing.
    with pytest.raises(RuntimeError, match="Synthetic"):
        session(FakeExcel(refusals=0, quits=False), body, identified=False)
    assert "Could not close Excel after the error" in caplog.text


def test_an_excel_that_does_not_stop_is_not_reported_as_stopped() -> None:
    def excel(*waits: bool) -> Any:
        answers = iter(waits)
        return SimpleNamespace(
            wait=lambda seconds: next(answers), terminate=lambda: None, close=lambda: None
        )

    assert render_process.end_excel(excel(True)) == "exited"
    assert render_process.end_excel(excel(False, True)) == "stopped"
    assert render_process.end_excel(excel(False, False)) == "running"
    assert "may still be running" in render_process.excel_outcome("running")


@pytest.mark.parametrize("refusals", [float("inf"), 2, 0])
def test_overview_stops_at_a_question_but_not_at_one_bad_sheet(
    monkeypatch, tmp_path, refusals
) -> None:
    refusing = refusals == float("inf")
    monkeypatch.setattr(excel_render, "REFUSAL_WAIT_SECONDS", 0.05)
    monkeypatch.setattr(excel_render, "REFUSAL_POLL_SECONDS", 0.01)
    workbook = SimpleNamespace(
        Application=FakeExcel(refusals=refusals),
        Worksheets=lambda name: name,
    )

    def fail(*args: Any) -> None:
        raise RuntimeError("Synthetic sheet error")

    monkeypatch.setattr(
        overview_render, "workbook_snapshot", lambda path: contextlib.nullcontext(workbook)
    )
    monkeypatch.setattr(overview_render, "rendering_snapshot", lambda data, **kwargs: data)
    monkeypatch.setattr(overview_render, "_render_sheet", fail)
    arguments = (b"", ".xlsx", [("A", None), ("B", None)], tmp_path, ContextConfig().image_dpi)
    if refusing:
        # The session then need not find out again.
        with pytest.raises(excel_render.ExcelRefusedError, match="Synthetic sheet error"):
            overview_render._render_workbook(*arguments)
    else:
        assert set(overview_render._render_workbook(*arguments).warnings) == {"A", "B"}


def test_titles_leave_out_the_workbook_and_windows_not_shown(monkeypatch) -> None:
    def window(title: str, *, process=1, kind="NUIDialog", visible=True) -> excel_windows.Window:
        return excel_windows.Window(process, kind, title, visible)

    windows = [
        window("Book1 - Excel", kind="XLMAIN"),
        window("Default IME", visible=False),
        window("Another program", process=2),
        window(""),
        window("Two\r\n lines"),
        window("x" * 500),
    ]
    monkeypatch.setattr(excel_windows, "windows_on", lambda desktop: windows)
    titles = excel_windows.open_titles(1, "desktop")
    assert titles == ["Two lines", "x" * 200]
    assert excel_windows.quoted(["A", "B"]) == '"A", "B"'


ASK = f"""
import ctypes, os, sys, threading
from ctypes import wintypes
# Never stays behind, also when the code under test does not stop it.
threading.Timer(60, lambda: os._exit(0)).start()
user32 = ctypes.WinDLL("user32")
user32.CreateDesktopW.restype = wintypes.HANDLE
user32.SetThreadDesktop.argtypes = [wintypes.HANDLE]
desktop = user32.CreateDesktopW(sys.argv[1], None, None, 0, 0x00CF, None)
assert desktop and user32.SetThreadDesktop(desktop)
user32.MessageBoxW(None, "Synthetic text", "{QUESTION}", 0)
"""


def _ask(desktop: str) -> subprocess.Popen[bytes]:
    """A process of this test that shows a question where rendering starts Excel."""
    return subprocess.Popen([sys.executable, "-c", ASK, desktop])


def _ask_then_hang() -> None:
    _ask(excel_windows.hidden_desktop_name())
    time.sleep(120)


def _wait_for(condition, seconds: float = 20) -> Any:
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline:
        if value := condition():
            return value
        time.sleep(0.1)
    raise AssertionError("The condition was not met in time")


@pytest.fixture
def python_as_excel(monkeypatch):
    # A process of this test stands in for Excel; the real check expects excel.exe.
    monkeypatch.setattr(render_process, "EXCEL_IMAGE", "python.exe")
    monkeypatch.setattr(render_process, "_timeouts_in_a_row", 0)


@windows_only
def test_an_excel_that_does_not_answer_is_found_on_its_own_desktop(python_as_excel) -> None:
    desktop = excel_windows.hidden_desktop_name()
    assert render_process.find_excel(desktop) is None
    first = _ask(desktop)
    second = None
    try:
        excel = _wait_for(lambda: render_process.find_excel(desktop))
        _wait_for(lambda: excel_windows.open_titles(excel.pid, desktop) == [QUESTION])
        # One that was there before is not the one just started.
        assert render_process.find_excel(desktop, frozenset({excel.pid})) is None
        created = render_process._creation_time(excel.pid)
        same = render_process.find_excel(desktop, since=created)
        assert same is not None and same.pid == excel.pid
        same.close()
        assert render_process.find_excel(desktop, since=created + 1) is None
        second = _ask(desktop)
        _wait_for(lambda: len(render_process.processes_on(desktop)) == 2)
        # Nor is one of two picked by chance.
        assert render_process.find_excel(desktop) is None
        assert render_process.end_excel(excel) == "stopped"
        assert first.wait(timeout=10) is not None
        remaining = _wait_for(lambda: render_process.find_excel(desktop))
        assert render_process.end_excel(remaining) == "stopped"
        assert second.wait(timeout=10) is not None
    finally:
        for process in (first, second):
            if process is not None and process.poll() is None:
                process.kill()


@windows_only
def test_a_timeout_names_the_question_and_stops_an_unreported_excel(python_as_excel) -> None:
    with pytest.raises(render_process.RenderTimeoutError) as caught:
        render_process.run_with_time_limit(_ask_then_hang, (), 8)
    assert f'Excel was showing "{QUESTION}"' in str(caught.value)
    assert "Stopped the Excel instance" in str(caught.value)


def _show_question(app: Any) -> None:
    """Keep the Open dialog of `app` on screen, shown from another thread."""
    import pythoncom
    import win32com.client

    stream = pythoncom.CoMarshalInterThreadInterfaceInStream(
        pythoncom.IID_IDispatch, app._oleobj_
    )

    def show() -> None:
        pythoncom.CoInitialize()
        with contextlib.suppress(Exception):
            remote = pythoncom.CoGetInterfaceAndReleaseStream(stream, pythoncom.IID_IDispatch)
            win32com.client.Dispatch(remote).Dialogs.Item(1).Show()

    threading.Thread(target=show, daemon=True).start()
    _wait_for(lambda: excel_render.refuses_calls(app))


def _render_with_question(snapshot: Path, when: str) -> None:
    load = excel_render.importlib.import_module

    def load_asking(name: str) -> Any:
        module = load(name)
        if name != "win32com.client":
            return module

        def start(program: str) -> Any:
            app = module.DispatchEx(program)
            _show_question(app)
            return app

        return SimpleNamespace(DispatchEx=start)

    if when == "start":
        # Not by importing pywin32 here: this thread could then not move off screen.
        excel_render.importlib = SimpleNamespace(import_module=load_asking)
    with excel_render.worksheet_snapshot(snapshot, "Data") as ws:
        _show_question(ws.Application)
        if when == "hang":
            time.sleep(600)
        assert ws.Name


@native
@pytest.mark.parametrize("when", ["start", "render", "hang"])
def test_native_question_is_named_and_excel_does_not_stay(monkeypatch, tmp_path, when) -> None:
    monkeypatch.setattr(render_process, "_timeouts_in_a_row", 0)
    snapshot = create_workbook(tmp_path / "synthetic.xlsx")
    opened = []
    real_open = render_process._open_excel

    def open_excel(pid: int, created: int) -> Any:
        opened.append((pid, created))
        return real_open(pid, created)

    monkeypatch.setattr(render_process, "_open_excel", open_excel)
    seconds = 30 if when == "hang" else 120
    with pytest.raises(ContextError) as caught:
        render_process.run_with_time_limit(_render_with_question, (snapshot, when), seconds)
    assert isinstance(caught.value, render_process.RenderTimeoutError) is (when == "hang")
    expected = "Excel was showing " if when == "hang" else "waiting for an answer to "
    assert f'{expected}"' in str(caught.value)
    assert "Stopped the Excel instance" in str(caught.value)
    [(pid, created)] = opened
    assert _has_exited(pid, created)
    assert os.path.exists(snapshot)
    snapshot.unlink()
