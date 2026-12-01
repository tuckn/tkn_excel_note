"""Exports where the real path is longer than Windows takes without long path support."""

from __future__ import annotations

import json
import os
from pathlib import Path

import pytest

import excel_catalog_pipeline.cli as cli
import excel_catalog_pipeline.export as export_module
import excel_catalog_pipeline.paths as paths
from excel_catalog_pipeline.models import AppConfig, SourceConfig, SyncConfig
from tests.helpers import create_review_workbook

PREFIX = "\\\\?\\"


@pytest.fixture
def book(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(paths, "app_root", lambda: tmp_path / "application")
    path = create_review_workbook(tmp_path / "books" / "book.xlsx")
    source = SourceConfig("library", path.parent, ("*.xlsx", "*.xlsm"), tmp_path / "managed")
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: AppConfig("2.0.0", (source,), SyncConfig()))
    return path


def long_from(monkeypatch, length: int) -> None:
    """Make resolve() answer as Windows does for a path longer than `length` characters."""
    resolve = Path.resolve

    def answer(self, strict=False):
        text = str(resolve(self, strict))
        return Path(PREFIX + text) if len(text) > length and not text.startswith(PREFIX) else Path(text)

    monkeypatch.setattr(Path, "resolve", answer)


def folder_of(length: int) -> Path:
    """A folder path of exactly `length` characters; nothing is created."""
    root = "C:\\" if os.name == "nt" else "/"
    return Path(root + "d" * (length - len(root)))


def run(capsys, *arguments) -> tuple[int, dict]:
    capsys.readouterr()
    code = cli.main(["--json", "export", *map(str, arguments)])
    return code, json.loads(capsys.readouterr().out)["results"][0]


@pytest.mark.skipif(os.name != "nt", reason="Windows spells long paths differently")
def test_real_path_has_one_spelling(monkeypatch):
    for answered, expected in (
        (PREFIX + "C:\\folder\\file.md", "C:\\folder\\file.md"),
        (PREFIX + "UNC\\server\\share\\file.md", "\\\\server\\share\\file.md"),
        ("C:\\folder\\file.md", "C:\\folder\\file.md"),
        # Not a drive or a share: left as it is.
        (PREFIX + "Volume{0}\\file.md", PREFIX + "Volume{0}\\file.md"),
    ):
        monkeypatch.setattr(Path, "resolve", lambda self, strict=False, text=answered: Path(text))
        assert str(paths.real_path(Path("anything"))) == str(Path(expected))
    monkeypatch.setattr(
        Path,
        "resolve",
        lambda self, strict=False: Path(
            PREFIX + "C:\\folder\\sheets\\file.md" if self.name == "file.md" else "C:\\folder"
        ),
    )
    assert paths.is_inside(Path("file.md"), Path("folder"))
    assert not paths.is_inside(Path("folder"), Path("file.md"))


@pytest.mark.skipif(os.name != "nt", reason="Windows spells long paths differently")
def test_split_export_where_only_the_files_are_long(book, capsys, monkeypatch):
    folder = book.with_name(book.name + ".d")
    # The folder is still short enough; every file inside it is not.
    long_from(monkeypatch, len(str(folder.resolve())) + 1)
    assert str((folder / "sheets" / "01_Data.md").resolve()).startswith(PREFIX)
    assert not str(folder.resolve()).startswith(PREFIX)
    code, result = run(capsys, book, "--layout", "split")
    assert code == 0 and result["status"] == "exported", result
    assert (folder / "sheets" / "01_Data.md").is_file() and (folder / "manifest.json").is_file()
    code, result = run(capsys, book, "--layout", "split", "--force")
    assert code == 0, result


@pytest.mark.skipif(os.name != "nt", reason="Windows spells long paths differently")
def test_output_dir_boundary_where_only_deeper_folders_are_long(book, capsys, monkeypatch, tmp_path):
    out = tmp_path / "out"
    long_from(monkeypatch, len(str(out.resolve())) + 1)
    code, result = run(capsys, book.parent, "--output-dir", out, "--layout", "split")
    assert code == 0 and result["status"] == "exported", result
    assert (out / "book.xlsx.md").is_file()


def test_working_names_are_short_and_do_not_repeat_the_note_name(tmp_path):
    target = tmp_path / ("a long name of a workbook " * 3 + ".xlsx.md")
    working = export_module._working_file(tmp_path)
    lock = export_module._lock_file(target)
    assert working.parent == lock.parent == tmp_path
    assert len(working.name) == 13 and len(lock.name) == 14
    assert working.name != export_module._working_file(tmp_path).name
    # One note has one lock, however its name is cased; another note has another.
    assert lock == export_module._lock_file(target.with_name(target.name.upper()))
    # An accented letter written as one character or as two is one file on most Macs.
    assert export_module._lock_file(tmp_path / "caf\u00e9.xlsx.md") == export_module._lock_file(
        tmp_path / "cafe\u0301.xlsx.md"
    )
    # A name that is not valid text can still be locked.
    assert len(export_module._lock_file(tmp_path / "caf\udce9.xlsx.md").name) == 14
    assert lock != export_module._lock_file(tmp_path / "other.xlsx.md")
    # Two names that met at one lock when its name held 32 bits of the hash.
    assert export_module._lock_file(tmp_path / "book-3074.xlsx.md") != export_module._lock_file(
        tmp_path / "book-51027.xlsx.md"
    )


def test_export_refuses_paths_too_long_before_writing(book, capsys, monkeypatch, tmp_path):
    monkeypatch.setattr(export_module, "long_paths_refused", lambda: True)
    deep = tmp_path / "out"
    while len(str(deep)) < 250:
        deep = deep / ("d" * 20)
    for arguments in (["--dry-run"], []):
        code, result = run(capsys, book, "--output-dir", deep, *arguments)
        assert code == 1 and result["status"] == "export-error"
        assert "Export would write a path of" in result["message"]
        assert "LongPathsEnabled" in result["message"]
    assert not (tmp_path / "out").exists()
    # The same folder is fine on a system that takes long paths.
    monkeypatch.setattr(export_module, "long_paths_refused", lambda: False)
    code, result = run(capsys, book, "--output-dir", deep, "--dry-run")
    assert code == 0 and result["status"] == "would-export"


def test_length_check_counts_every_file_the_export_writes(tmp_path, monkeypatch):
    monkeypatch.setattr(export_module, "long_paths_refused", lambda: True)
    check = export_module._check_lengths
    folder = folder_of(200)
    note = folder / "book.xlsx.md"  # 213 characters
    check(note, None, [], None)
    # The folder of a split note, and the images of descriptions, lie deeper.
    split = folder / "book.xlsx.d"
    check(note, split, ["sheets/01_Data.md", "changes.md"], None)
    with pytest.raises(export_module.ContextError, match="Windows takes at most 259"):
        check(note, split, ["sheets/01_" + "s" * 40 + ".md"], None)
    with pytest.raises(export_module.ContextError, match="Export would write a path of"):
        check(note, None, [], ["1", "12"])
    # A note whose own path fits, but not the lock and the working file beside it.
    deep = folder / ("e" * 47)
    assert len(str(deep / "a.md")) < 259
    with pytest.raises(export_module.ContextError, match="Windows takes at most 259"):
        check(deep / "a.md", None, [], None)
    # Nothing is refused where the system takes long paths.
    monkeypatch.setattr(export_module, "long_paths_refused", lambda: False)
    check(note, split, ["sheets/01_" + "s" * 100 + ".md"], ["1"])


def test_lock_left_behind_is_named_with_its_note(book, capsys):
    target = book.with_name(book.name + ".md")
    lock = export_module._lock_file(target)
    lock.write_text("book.xlsx.md\n", encoding="utf-8")
    code, result = run(capsys, book)
    assert code == 1 and "Another export may be writing book.xlsx.md" in result["message"]
    assert str(lock) in result["message"] and lock.is_file() and not target.exists()
    # A file that is not known as this note's lock is reported, not offered for removal.
    for content in ("another-note.xlsx.md\n", ""):
        lock.write_text(content, encoding="utf-8")
        code, result = run(capsys, book)
        assert code == 1 and "is in the way" in result["message"]
        assert "remove" not in result["message"] and lock.read_text("utf-8") == content
    lock.unlink()
    code, result = run(capsys, book)
    assert code == 0 and not lock.exists()
    assert not list(book.parent.glob(".*.tmp")) and not list(book.parent.glob(".*.lock"))


@pytest.mark.skipif(os.name != "nt", reason="The limit is one of Windows")
def test_refused_long_path_is_explained():
    long_name = "C:\\" + "d" * 260 + "\\note.md"
    hint = export_module._length_hint(FileNotFoundError(2, "No such file or directory", long_name))
    assert "265 characters" in hint or str(len(long_name)) in hint
    assert "LongPathsEnabled" in hint
    assert export_module._length_hint(FileNotFoundError(2, "No such file", "C:\\short.md")) == ""
    assert export_module._length_hint(ValueError("other")) == ""


def test_working_file_never_takes_a_name_that_is_there(tmp_path, monkeypatch):
    theirs = tmp_path / ".00000000.tmp"
    theirs.write_bytes(b"someone else's work")
    names = iter([theirs, theirs, tmp_path / ".11111111.tmp"])
    monkeypatch.setattr(export_module, "_working_file", lambda folder: next(names))
    written = export_module._write_working(tmp_path, b"ours")
    assert written.name == ".11111111.tmp" and written.read_bytes() == b"ours"
    assert theirs.read_bytes() == b"someone else's work"


def test_length_is_counted_as_windows_counts_it(tmp_path, monkeypatch):
    monkeypatch.setattr(export_module, "long_paths_refused", lambda: True)
    folder = folder_of(150)
    # 40 characters outside the basic plane take 80 units: 150 + 1 + 80 + 8 = 239 units
    # for the note, and the lock beside it is shorter.
    plain = folder / ("\U0001F4C4" * 40 + ".xlsx.md")
    assert len(str(plain)) == 199 and paths.windows_length(plain) == 239
    export_module._check_lengths(plain, None, [], None)
    longer = folder / ("\U0001F4C4" * 51 + ".xlsx.md")
    assert len(str(longer)) == 210 and paths.windows_length(longer) == 261
    with pytest.raises(export_module.ContextError, match="path of 261 characters"):
        export_module._check_lengths(longer, None, [], None)


def test_path_spelled_for_any_length_is_not_refused(tmp_path, monkeypatch):
    monkeypatch.setattr(export_module, "long_paths_refused", lambda: True)
    target = Path(PREFIX + "C:\\" + "d" * 300 + "\\book.xlsx.md")
    export_module._check_lengths(target, None, [], ["1"])
    with pytest.raises(export_module.ContextError):
        export_module._check_lengths(Path("C:\\" + "d" * 300 + "\\book.xlsx.md"), None, [], ["1"])


def test_only_sheets_that_get_images_count(book, capsys, monkeypatch, tmp_path):
    lengths = []
    monkeypatch.setattr(
        export_module,
        "_check_lengths",
        lambda target, folder, planned, sheet_ids: lengths.append(sheet_ids),
    )
    monkeypatch.setattr(export_module, "_generate", lambda *a, **k: {"status": "success", "results": []})
    run(capsys, book, "--dry-run")
    run(capsys, book, "--context", "--dry-run", "--sheet", "Data")
    assert lengths == [None, ["1"]]


@pytest.mark.skipif(os.name != "nt", reason="Windows spells long paths differently")
def test_saved_descriptions_folder_given_in_the_long_spelling(tmp_path):
    import logging

    from excel_catalog_pipeline.description_cache import DescriptionCache

    cache = DescriptionCache(Path(PREFIX + str(tmp_path / "cache")), logging.getLogger("t"))
    assert str(cache.root).startswith(PREFIX)
    assert cache.save_overview("a" * 64, {"summary": "kept"}, "2026-12-02T00:00:00+00:00")
    assert cache.overview("a" * 64) == ({"summary": "kept"}, "2026-12-02T00:00:00+00:00")
    assert (tmp_path / "cache" / "overviews" / ("a" * 64) / "entry.json").is_file()
