"""Exports reuse saved descriptions and continue after a failure."""

from __future__ import annotations

import hashlib
import json
import logging
import os
import time
import zipfile

import pytest
from tkn_genai_bridge import Profile

import excel_catalog_pipeline.cli as cli
import excel_catalog_pipeline.context as context
import excel_catalog_pipeline.export as export_module
import excel_catalog_pipeline.paths as paths
from excel_catalog_pipeline.context_profiles import load_context_profile, render_context
from excel_catalog_pipeline.description_cache import ENTRY, DescriptionCache, default_root
from excel_catalog_pipeline.models import AppConfig, SourceConfig, SyncConfig
from tests.helpers import create_workbook
from tests.test_context import rewrite_package

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"


def second_sheet(text: str) -> bytes:
    return (
        f'<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" t="inlineStr">'
        f"<is><t>{text}</t></is></c></row></sheetData></worksheet>"
    ).encode()


def two_sheets(path, note: str = "First note"):
    """A workbook with the sheets Data and Notes."""
    create_workbook(path)
    workbook = (
        f'<workbook xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheets>'
        '<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Notes" sheetId="2" r:id="rId3"/>'
        "</sheets></workbook>"
    )
    relations = (
        f'<Relationships xmlns="{PACKAGE}">'
        f'<Relationship Id="rId1" Type="{RELATIONSHIPS}/worksheet" Target="worksheets/sheet1.xml"/>'
        f'<Relationship Id="rId2" Type="{RELATIONSHIPS}/sharedStrings" Target="sharedStrings.xml"/>'
        f'<Relationship Id="rId3" Type="{RELATIONSHIPS}/worksheet" Target="worksheets/sheet2.xml"/>'
        "</Relationships>"
    )
    path.write_bytes(
        rewrite_package(
            path.read_bytes(),
            {
                "xl/workbook.xml": workbook.encode(),
                "xl/_rels/workbook.xml.rels": relations.encode(),
                "xl/worksheets/sheet2.xml": second_sheet(note),
            },
        )
    )
    return path


@pytest.fixture
def exporting(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(paths, "app_root", lambda: tmp_path / "application")
    book = two_sheets(tmp_path / "books" / "book.xlsx")
    source = SourceConfig("library", book.parent, ("*.xlsx", "*.xlsm"), tmp_path / "managed")
    config = AppConfig("2.0.0", (source,), SyncConfig())
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: config)
    monkeypatch.setattr(context, "resolve_profile", lambda config: Profile())
    real_plan = context.generation_plan
    monkeypatch.setattr(context, "generation_plan", lambda profile, **kwargs: real_plan(profile))
    calls: list[str] = []
    failing: set[str] = set()

    def render(snapshot, evidence, output, config):
        output.mkdir(parents=True)
        (output / "001.png").write_bytes(b"image of " + evidence["sheet"].encode())
        return [{"image": "001.png", "range": "$A$1:$B$1", "overview": False}]

    def generate(
        config, evidence, images, usage, logger, *, on_usage, on_output, stage="sheet", **kwargs
    ):
        name = evidence["sheet"] if stage == "sheet" else "workbook"
        if name in failing:
            raise context.ContextError(f"Bridge generation failed (local_io): {name}")
        calls.append(name)
        on_usage({"inputTokens": 12, "outputTokens": 4, "durationSeconds": 0.1, "attempt": 2})
        values = {"summary": f"Meaning of {name} #{len(calls)}.", "uncertainties": []}
        if stage == "sheet":
            values.update(conclusion=None, key_points=[], sections=[])
        on_output(values)
        return render_context(load_context_profile(config, stage=stage), values)

    monkeypatch.setattr(context, "render_sheet", render)
    monkeypatch.setattr(context, "generate_markdown", generate)
    return book, calls, failing


def export(capsys, *arguments) -> tuple[int, dict]:
    capsys.readouterr()
    code = cli.main(["--json", "export", *map(str, arguments), "--context"])
    return code, json.loads(capsys.readouterr().out)


def statuses(result: dict) -> list[str]:
    return [item["status"] for item in result["results"][0]["context"]["results"]]


def test_second_export_reuses_every_description(exporting, capsys):
    book, calls, _ = exporting
    code, first = export(capsys, book)
    assert code == 0 and calls == ["Data", "Notes", "workbook"]
    assert statuses(first) == ["written", "written", "written"]
    assert first["results"][0]["context"]["results"][0]["attempts"] == 2
    output = book.with_name(book.name + ".md")
    text = output.read_text(encoding="utf-8")
    images = sorted(book.parent.glob("img/*/*/*/001.png"))
    assert len(images) == 2

    code, second = export(capsys, book, "--force")
    assert code == 0 and calls == ["Data", "Notes", "workbook"]
    assert statuses(second) == ["cached", "cached", "cached"]
    assert second["usage"]["calls"] == 0
    again = output.read_text(encoding="utf-8")
    for line in ("Meaning of Data #1.", "Meaning of Notes #2.", "Meaning of workbook #3."):
        assert line in text and line in again
    # The same images are linked; nothing was added beside them.
    assert sorted(book.parent.glob("img/*/*/*/001.png")) == images
    for image in images:
        assert image.relative_to(book.parent).as_posix() in again


def test_another_file_with_the_same_sheets_makes_no_call(exporting, capsys, tmp_path):
    book, calls, _ = exporting
    assert export(capsys, book)[0] == 0
    other = tmp_path / "later" / "book-v2.xlsx"
    other.parent.mkdir()
    changed = rewrite_package(
        book.read_bytes(),
        {
            "docProps/core.xml": book.read_bytes()[:0]
            + b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/'
            b'metadata/core-properties"><cp:lastModifiedBy>Someone</cp:lastModifiedBy>'
            b"</cp:coreProperties>",
        },
    )
    other.write_bytes(changed)
    assert changed != book.read_bytes()
    code, result = export(capsys, other, "--output-dir", tmp_path / "out")
    assert code == 0 and calls == ["Data", "Notes", "workbook"]
    assert statuses(result) == ["cached", "cached", "cached"]
    note = (tmp_path / "out" / "book-v2.xlsx.md").read_text(encoding="utf-8")
    assert "Meaning of Notes #2." in note
    images = sorted((tmp_path / "out").glob("img/*/*/*/001.png"))
    assert len(images) == 2
    assert all(image.relative_to(tmp_path / "out").as_posix() in note for image in images)


def test_only_a_changed_sheet_and_the_summary_are_generated_again(exporting, capsys):
    book, calls, _ = exporting
    assert export(capsys, book)[0] == 0
    book.write_bytes(
        rewrite_package(book.read_bytes(), {"xl/worksheets/sheet2.xml": second_sheet("Changed")})
    )
    code, result = export(capsys, book, "--force")
    assert code == 0 and calls == ["Data", "Notes", "workbook", "Notes", "workbook"]
    assert statuses(result) == ["cached", "written", "written"]
    note = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert "Meaning of Data #1." in note and "Meaning of Notes #4." in note


def test_export_continues_after_a_failure(exporting, capsys):
    book, calls, failing = exporting
    failing.add("Notes")
    code, result = export(capsys, book)
    assert code == 1 and calls == ["Data"]
    message = result["results"][0]["message"]
    assert "local_io" in message
    assert "1 sheet description(s) are saved; run the same command to continue" in message
    assert not book.with_name(book.name + ".md").exists()
    assert not (book.parent / "img").exists()

    failing.clear()
    code, result = export(capsys, book)
    assert code == 0 and calls == ["Data", "Notes", "workbook"]
    assert statuses(result) == ["cached", "written", "written"]

    # A failed summary keeps the sheets too.
    failing.add("workbook")
    book.write_bytes(
        rewrite_package(book.read_bytes(), {"xl/worksheets/sheet2.xml": second_sheet("Changed")})
    )
    code, result = export(capsys, book, "--force")
    assert code == 1 and calls == ["Data", "Notes", "workbook", "Notes"]
    assert "2 sheet description(s) are saved" in result["results"][0]["message"]
    failing.clear()
    code, result = export(capsys, book, "--force")
    assert code == 0 and calls[-1] == "workbook" and len(calls) == 5
    assert statuses(result) == ["cached", "cached", "written"]


def test_damaged_saved_description_is_generated_again(exporting, capsys):
    book, calls, _ = exporting
    assert export(capsys, book)[0] == 0
    entries = sorted((default_root() / "sheets").iterdir())
    assert len(entries) == 2
    damaged = next(
        entry for entry in entries if b"Notes" in (entry / "001.png").read_bytes()
    )
    (damaged / "001.png").write_bytes(b"something else")
    code, result = export(capsys, book, "--output-dir", book.parent / "second")
    assert code == 0 and calls == ["Data", "Notes", "workbook", "Notes", "workbook"]
    assert statuses(result) == ["cached", "written", "written"]
    # The damaged description was replaced by the new one.
    assert (damaged / "001.png").read_bytes() == b"image of Notes"
    code, result = export(capsys, book, "--output-dir", book.parent / "third")
    assert code == 0 and len(calls) == 5 and statuses(result) == ["cached"] * 3


def test_regenerate_replaces_and_no_cache_leaves_nothing(exporting, capsys, tmp_path):
    book, calls, failing = exporting
    code, result = export(capsys, book, "--no-cache")
    assert code == 0 and len(calls) == 3
    assert not default_root().exists()
    code, result = export(capsys, book, "--force", "--no-cache")
    assert code == 0 and len(calls) == 6 and statuses(result) == ["written"] * 3

    store = tmp_path / "project-cache"
    code, result = export(capsys, book, "--force", "--cache-dir", store)
    assert code == 0 and len(calls) == 9
    assert len(list((store / "sheets").iterdir())) == 2
    assert len(list((store / "overviews").iterdir())) == 1
    assert not default_root().exists()
    code, result = export(capsys, book, "--force", "--cache-dir", store)
    assert code == 0 and len(calls) == 9 and statuses(result) == ["cached"] * 3

    failing.add("workbook")
    code, result = export(capsys, book, "--force", "--cache-dir", store, "--regenerate")
    assert code == 1 and len(calls) == 11
    assert "run the command without --regenerate to continue" in result["results"][0]["message"]
    failing.clear()
    code, result = export(capsys, book, "--force", "--cache-dir", store)
    assert code == 0 and len(calls) == 12 and statuses(result) == ["cached", "cached", "written"]
    note = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert "Meaning of Data #10." in note
    # What was saved is now the regenerated description.
    code, result = export(capsys, book, "--force", "--cache-dir", store)
    assert code == 0 and len(calls) == 12 and statuses(result) == ["cached"] * 3
    assert "Meaning of Data #10." in book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert len(list((store / "sheets").iterdir())) == 2


def test_dry_run_reports_reuse_without_writing(exporting, capsys):
    book, calls, _ = exporting
    code, result = export(capsys, book, "--dry-run")
    assert code == 0 and statuses(result) == ["planned", "planned", "planned"]
    assert not default_root().exists()
    assert export(capsys, book)[0] == 0
    before = sorted(path for path in default_root().rglob("*"))
    code, result = export(capsys, book, "--force", "--dry-run")
    assert code == 0 and len(calls) == 3
    assert statuses(result) == ["cached", "cached", "planned"]
    assert sorted(path for path in default_root().rglob("*")) == before


def test_split_export_reuses_descriptions(exporting, capsys):
    book, calls, _ = exporting
    assert export(capsys, book, "--layout", "split")[0] == 0
    folder = book.with_name(book.name + ".d")
    images = sorted(folder.glob("img/*/*/*/001.png"))
    assert len(images) == 2 and len(calls) == 3
    code, result = export(capsys, book, "--layout", "split", "--force")
    assert code == 0 and len(calls) == 3 and statuses(result) == ["cached"] * 3
    assert sorted(folder.glob("img/*/*/*/001.png")) == images
    sheets = sorted(path.read_text(encoding="utf-8") for path in (folder / "sheets").iterdir())
    assert any("Meaning of Notes #2." in text for text in sheets)


def test_published_assets_are_completed_but_never_replaced(exporting, capsys):
    book, calls, _ = exporting
    assert export(capsys, book)[0] == 0
    output = book.with_name(book.name + ".md")
    images = sorted(book.parent.glob("img/*/*/*/001.png"))
    # A file missing from an earlier, interrupted export is filled in.
    images[0].unlink()
    assert export(capsys, book, "--force")[0] == 0
    assert images[0].exists()
    # A file someone changed is not replaced, and the note stays as it was.
    images[1].write_bytes(b"edited")
    before = output.read_bytes()
    code, result = export(capsys, book, "--force")
    assert code == 1 and "--regenerate" in result["results"][0]["message"]
    assert images[1].read_bytes() == b"edited" and output.read_bytes() == before
    code, result = export(capsys, book, "--force", "--regenerate")
    assert code == 0 and len(calls) == 6
    assert images[1].read_bytes() == b"edited"
    assert len(sorted(book.parent.glob("img/*/*/*/001.png"))) == 4


def test_descriptions_unused_for_thirty_days_are_removed(exporting, capsys, tmp_path):
    book, calls, _ = exporting
    assert export(capsys, book)[0] == 0
    entries = sorted((default_root() / "sheets").iterdir())
    old = time.time() - 31 * 86400
    os.utime(entries[0] / ENTRY, (old, old))
    recent = time.time() - 29 * 86400
    os.utime(entries[1] / ENTRY, (recent, recent))
    stranger = default_root() / "sheets" / "kept-by-someone"
    stranger.mkdir()
    os.utime(stranger, (old, old))
    abandoned = default_root() / "sheets" / (".tmp-" + "0" * 32)
    abandoned.mkdir()
    os.utime(abandoned, (old, old))
    # A dry run removes nothing.
    assert export(capsys, book, "--force", "--dry-run")[0] == 0
    assert entries[0].exists() and abandoned.exists()
    code, result = export(capsys, book, "--force")
    assert code == 0 and len(calls) == 5
    assert stranger.exists() and not abandoned.exists()
    assert statuses(result).count("cached") == 1
    # Using a description counts: the one reused is now recent.
    assert (entries[1] / ENTRY).stat().st_mtime > time.time() - 60


def test_cache_options_need_context_and_do_not_contradict(exporting, capsys):
    book, _, _ = exporting
    for arguments in (
        ["--no-cache"],
        ["--regenerate"],
        ["--cache-dir", "somewhere"],
        ["--context", "--no-cache", "--cache-dir", "somewhere"],
    ):
        assert cli.main(["--json", "export", str(book), *arguments]) != 0
    with pytest.raises(SystemExit):
        cli.main(["--json", "export", str(book), "--context", "--no-cache", "--regenerate"])
    assert not book.with_name(book.name + ".md").exists()


def test_same_description_saved_twice_keeps_one_whole_copy(tmp_path):
    logger = logging.getLogger("cache-tests")
    key = "a" * 64
    relative = paths.Path("img") / ("b" * 20) / "sheet-7" / ("c" * 12 + "-" + "d" * 8)

    def generation(name: str, summary: str):
        folder = tmp_path / name
        folder.mkdir()
        (folder / "001.png").write_bytes(name.encode())
        image = {
            "image": "001.png",
            "range": "$A$1",
            "overview": False,
            "relativePath": (relative / "001.png").as_posix(),
        }
        (folder / "evidence.json").write_text(json.dumps({"images": [image]}), encoding="utf-8")
        record = {
            "snapshotSha256": "e" * 64,
            "generatedAt": "2026-11-30T00:00:00+00:00",
            "provider": "codex",
            "model": None,
            "data": {"summary": summary},
        }
        (folder / "output.json").write_text(json.dumps(record), encoding="utf-8")
        return folder

    cache = DescriptionCache(tmp_path / "cache", logger)
    assert not cache.find_sheet(key, "7")
    assert cache.save_sheet(key, "7", generation("first", "one"), relative, text_only=False)
    assert cache.save_sheet(key, "7", generation("second", "two"), relative, text_only=False)
    saved = cache.restore_sheet(key, "7", tmp_path / "note")
    assert saved is not None and saved.record["data"] == {"summary": "one"}
    assert (tmp_path / "note" / relative / "001.png").read_bytes() == b"first"
    # The files are not put where a folder already is.
    assert cache.restore_sheet(key, "7", tmp_path / "note") is None
    # Another sheet number, or another key, is another description.
    assert not cache.find_sheet(key, "8")
    assert not cache.find_sheet("f" * 64, "7")
    # Asked to replace, the newer one wins; nothing is left half written.
    DescriptionCache(tmp_path / "cache", logger, read=False).save_sheet(
        key, "7", generation("third", "three"), relative, text_only=False
    )
    saved = cache.restore_sheet(key, "7", tmp_path / "other")
    assert saved is not None and saved.record["data"] == {"summary": "three"}
    assert [path.name for path in (tmp_path / "cache" / "sheets").iterdir()] == [key + "-s7"]


@pytest.mark.parametrize(
    "change",
    [
        lambda entry: entry.update(relativeDir="img/../../outside"),
        lambda entry: entry.update(relativeDir="img/" + "b" * 20 + "/sheet-8/" + "c" * 12 + "-" + "d" * 8),
        lambda entry: entry.update(schema=2),
        lambda entry: entry.update(generator="another tool"),
        lambda entry: entry["files"].update({"../escape.png": "0" * 64}),
        lambda entry: entry["files"].update({"nul.png": "0" * 64}),
        lambda entry: entry.update(key="f" * 64),
        lambda entry: entry.update(sheetId="8"),
        lambda entry: entry.update(textOnly=True),
        lambda entry: entry["files"].pop("001.png"),
    ],
)
def test_saved_description_with_an_unexpected_record_is_not_used(tmp_path, change):
    logger = logging.getLogger("cache-tests")
    key = "a" * 64
    relative = paths.Path("img") / ("b" * 20) / "sheet-7" / ("c" * 12 + "-" + "d" * 8)
    folder = tmp_path / "generation"
    folder.mkdir()
    (folder / "001.png").write_bytes(b"image")
    image = {
        "image": "001.png",
        "range": "$A$1",
        "overview": False,
        "relativePath": (relative / "001.png").as_posix(),
    }
    (folder / "evidence.json").write_text(json.dumps({"images": [image]}), encoding="utf-8")
    record = {
        "snapshotSha256": "e" * 64,
        "generatedAt": "2026-11-30T00:00:00+00:00",
        "provider": "codex",
        "model": None,
        "data": {"summary": "one"},
    }
    (folder / "output.json").write_text(json.dumps(record), encoding="utf-8")
    cache = DescriptionCache(tmp_path / "cache", logger)
    cache.save_sheet(key, "7", folder, relative, text_only=False)
    assert cache.find_sheet(key, "7")
    path = tmp_path / "cache" / "sheets" / (key + "-s7") / ENTRY
    entry = json.loads(path.read_text(encoding="utf-8"))
    change(entry)
    path.write_text(json.dumps(entry), encoding="utf-8")
    assert not cache.find_sheet(key, "7")
    assert cache.restore_sheet(key, "7", tmp_path / "note") is None
    assert not (tmp_path / "note").exists() and not (tmp_path / "outside").exists()


def _saved(tmp_path, cache, key="a" * 64, sheet_id="7", *, text_only=False, name="generation"):
    """Save one description and return its entry folder and relative folder."""
    relative = paths.Path("img") / ("b" * 20) / f"sheet-{sheet_id}" / ("c" * 12 + "-" + "d" * 8)
    folder = tmp_path / name
    folder.mkdir()
    images = []
    if not text_only:
        (folder / "001.png").write_bytes(name.encode())
        images.append(
            {
                "image": "001.png",
                "range": "$A$1",
                "overview": False,
                "relativePath": (relative / "001.png").as_posix(),
            }
        )
    (folder / "evidence.json").write_text(json.dumps({"images": images}), encoding="utf-8")
    record = {
        "snapshotSha256": "e" * 64,
        "generatedAt": "2026-11-30T00:00:00+00:00",
        "provider": "codex",
        "model": None,
        "data": {"summary": name},
    }
    (folder / "output.json").write_text(json.dumps(record), encoding="utf-8")
    assert cache.save_sheet(key, sheet_id, folder, relative, text_only=text_only)
    return cache.root / "sheets" / f"{key}-s{sheet_id}", relative


def test_record_of_a_description_without_images_must_agree_with_its_files(tmp_path):
    cache = DescriptionCache(tmp_path / "cache", logging.getLogger("cache-tests"))
    entry, _ = _saved(tmp_path, cache, text_only=True, name="read")
    read = cache.restore_sheet("a" * 64, "7", tmp_path / "one")
    assert read is not None and read.text_only and not read.assets
    record = json.loads((entry / ENTRY).read_text(encoding="utf-8"))
    del record["textOnly"]
    (entry / ENTRY).write_text(json.dumps(record), encoding="utf-8")
    assert cache.find_sheet("a" * 64, "7") is None


def test_nothing_is_removed_or_written_through_a_link(tmp_path):
    _winapi = pytest.importorskip("_winapi")
    logger = logging.getLogger("cache-tests")
    elsewhere = DescriptionCache(tmp_path / "elsewhere", logger)
    entry, relative = _saved(tmp_path, elsewhere)
    old = time.time() - 40 * 86400
    os.utime(entry / ENTRY, (old, old))
    root = tmp_path / "cache"
    root.mkdir()
    _winapi.CreateJunction(str(tmp_path / "elsewhere" / "sheets"), str(root / "sheets"))
    cache = DescriptionCache(root, logger)
    assert cache.prune() == 0 and entry.is_dir()
    assert not cache.find_sheet("a" * 64, "7")
    source = tmp_path / "again"
    source.mkdir()
    for path in (tmp_path / "generation").iterdir():
        (source / path.name).write_bytes(path.read_bytes())
    assert not cache.save_sheet("f" * 64, "7", source, relative, text_only=False)
    assert [path.name for path in (tmp_path / "elsewhere" / "sheets").iterdir()] == [entry.name]
    # The cache folder itself may be reached through a link.
    os.utime(entry / ENTRY)
    _winapi.CreateJunction(str(tmp_path / "elsewhere"), str(tmp_path / "linked"))
    assert DescriptionCache(tmp_path / "linked", logger).find_sheet("a" * 64, "7")


def test_folders_not_saved_by_this_tool_are_left_alone(tmp_path):
    cache = DescriptionCache(tmp_path / "cache", logging.getLogger("cache-tests"))
    entry, relative = _saved(tmp_path, cache)
    old = time.time() - 40 * 86400
    sheets = cache.root / "sheets"
    # Folders with names like entries, but without this tool's record.
    without = sheets / ("1" * 64 + "-s1")
    without.mkdir()
    (without / "keep.txt").write_text("a file of someone else", encoding="utf-8")
    other = sheets / ("2" * 64 + "-s1")
    other.mkdir()
    (other / ENTRY).write_text(json.dumps({"schema": 1, "generator": "another tool"}), "utf-8")
    (other / "keep.txt").write_text("a file of someone else", encoding="utf-8")
    for folder in (without, other):
        for path in (folder, *folder.iterdir()):
            os.utime(path, (old, old))
    os.utime(entry / ENTRY, (old, old))
    assert cache.prune() == 1
    assert not entry.exists()
    assert (without / "keep.txt").is_file() and (other / "keep.txt").is_file()
    # Saving under a name such a folder holds does not replace it either.
    source = tmp_path / "generation"
    assert not cache.save_sheet("2" * 64, "1", source, relative, text_only=False)
    assert (other / "keep.txt").is_file()
    assert [path.name for path in sheets.iterdir() if path.name.startswith(".")] == []


def test_unusable_saved_description_is_replaced_by_the_next_one(tmp_path):
    cache = DescriptionCache(tmp_path / "cache", logging.getLogger("cache-tests"))
    entry, relative = _saved(tmp_path, cache, name="first")
    record = json.loads((entry / ENTRY).read_text(encoding="utf-8"))
    # Its files are whole, but its record no longer says where they belong.
    record["relativeDir"] = "img/elsewhere"
    (entry / ENTRY).write_text(json.dumps(record), encoding="utf-8")
    assert not cache.find_sheet("a" * 64, "7")
    _saved(tmp_path, cache, name="second")
    saved = cache.restore_sheet("a" * 64, "7", tmp_path / "note")
    assert saved is not None and saved.record["data"] == {"summary": "second"}


def test_earlier_description_stays_when_its_replacement_cannot_be_placed(tmp_path, monkeypatch):
    logger = logging.getLogger("cache-tests")
    cache = DescriptionCache(tmp_path / "cache", logger)
    entry, relative = _saved(tmp_path, cache, name="first")
    source = tmp_path / "second"
    source.mkdir()
    for path in (tmp_path / "first").iterdir():
        (source / path.name).write_bytes(path.read_bytes())
    rename = paths.Path.rename

    def fail_new(self, target):
        if self.name.startswith(".tmp-"):
            raise PermissionError("in use")
        return rename(self, target)

    monkeypatch.setattr(paths.Path, "rename", fail_new)
    replacing = DescriptionCache(tmp_path / "cache", logger, read=False)
    # The earlier description is still there, so one is saved.
    assert replacing.save_sheet("a" * 64, "7", source, relative, text_only=False)
    monkeypatch.undo()
    assert cache.find_sheet("a" * 64, "7")
    assert [path.name for path in (cache.root / "sheets").iterdir()] == [entry.name]


def test_description_used_meanwhile_is_not_removed(tmp_path, monkeypatch):
    cache = DescriptionCache(tmp_path / "cache", logging.getLogger("cache-tests"))
    entry, _ = _saved(tmp_path, cache)
    old = time.time() - 40 * 86400
    os.utime(entry / ENTRY, (old, old))
    aside = cache._aside

    def used_in_between(folder):
        os.utime(folder / ENTRY)
        return aside(folder)

    monkeypatch.setattr(cache, "_aside", used_in_between)
    assert cache.prune() == 0
    assert cache.find_sheet("a" * 64, "7")
    assert [path.name for path in (cache.root / "sheets").iterdir()] == [entry.name]


def test_saved_output_the_rules_refuse_is_generated_again(exporting, capsys):
    book, calls, _ = exporting
    assert export(capsys, book)[0] == 0
    notes = next(
        entry
        for entry in (default_root() / "sheets").iterdir()
        if b"Notes" in (entry / "001.png").read_bytes()
    )
    # Whole files with a matching record, but text the note's rules do not accept.
    output = json.loads((notes / "output.json").read_text(encoding="utf-8"))
    output["data"]["summary"] = "## A heading where prose belongs"
    (notes / "output.json").write_text(json.dumps(output), encoding="utf-8")
    record = json.loads((notes / ENTRY).read_text(encoding="utf-8"))
    record["files"]["output.json"] = hashlib.sha256(
        (notes / "output.json").read_bytes()
    ).hexdigest()
    (notes / ENTRY).write_text(json.dumps(record), encoding="utf-8")
    code, result = export(capsys, book, "--force")
    assert code == 0 and calls == ["Data", "Notes", "workbook", "Notes", "workbook"]
    assert statuses(result) == ["cached", "written", "written"]
    code, result = export(capsys, book, "--force")
    assert code == 0 and len(calls) == 5 and statuses(result) == ["cached"] * 3


def test_failure_names_only_descriptions_that_were_saved(exporting, capsys, tmp_path):
    book, calls, failing = exporting
    blocked = tmp_path / "blocked"
    blocked.write_text("a file where the cache folder would be", encoding="utf-8")
    failing.add("Notes")
    code, result = export(capsys, book, "--cache-dir", blocked)
    assert code == 1 and calls == ["Data"]
    assert "saved" not in result["results"][0]["message"]


def test_asset_published_by_another_export_meanwhile_is_compared(tmp_path, monkeypatch):
    source = tmp_path / "source"
    source.mkdir()
    (source / "001.png").write_bytes(b"image")
    destination = tmp_path / "out" / "generation"
    create = export_module._create

    def other_first(content):
        def run(temporary, target, data):
            target.write_bytes(content)
            return create(temporary, target, data)

        return run

    monkeypatch.setattr(export_module, "_create", other_first(b"image"))
    export_module._copy_assets(source, destination)
    assert (destination / "001.png").read_bytes() == b"image"
    (destination / "001.png").unlink()
    monkeypatch.setattr(export_module, "_create", other_first(b"another"))
    with pytest.raises(export_module.ContextError, match="--regenerate"):
        export_module._copy_assets(source, destination)
    # The other export's file is not replaced, and no working file is left.
    assert [path.name for path in destination.iterdir()] == ["001.png"]
    assert (destination / "001.png").read_bytes() == b"another"


def test_working_folders_are_cleared_only_when_known_as_ours(tmp_path):
    cache = DescriptionCache(tmp_path / "cache", logging.getLogger("cache-tests"))
    entry, _ = _saved(tmp_path, cache)
    sheets = cache.root / "sheets"
    old = time.time() - 2 * 86400
    ours = sheets / (".old-" + "1" * 32)
    ours.mkdir()
    (ours / ENTRY).write_bytes((entry / ENTRY).read_bytes())
    (ours / "001.png").write_bytes(b"image")
    empty = sheets / (".tmp-" + "2" * 32)
    empty.mkdir()
    foreign = sheets / (".tmp-" + "3" * 32)
    foreign.mkdir()
    (foreign / "keep.txt").write_text("a file of someone else", encoding="utf-8")
    recent = sheets / (".tmp-" + "4" * 32)
    recent.mkdir()
    (recent / ENTRY).write_bytes((entry / ENTRY).read_bytes())
    for folder in (ours, empty, foreign):
        os.utime(folder, (old, old))
    assert cache.prune() == 0
    assert not ours.exists() and not empty.exists()
    assert (foreign / "keep.txt").is_file() and recent.is_dir() and entry.is_dir()


def test_earlier_description_is_not_deleted_when_it_cannot_be_put_back(tmp_path, monkeypatch):
    logger = logging.getLogger("cache-tests")
    cache = DescriptionCache(tmp_path / "cache", logger)
    entry, relative = _saved(tmp_path, cache, name="first")
    source = tmp_path / "second"
    source.mkdir()
    for path in (tmp_path / "first").iterdir():
        (source / path.name).write_bytes(path.read_bytes())
    rename = paths.Path.rename

    def only_aside(self, target):
        # The entry can be moved aside, but nothing can take its place for now.
        if paths.Path(target).name == entry.name:
            raise PermissionError("in use")
        return rename(self, target)

    monkeypatch.setattr(paths.Path, "rename", only_aside)
    replacing = DescriptionCache(tmp_path / "cache", logger, read=False)
    assert not replacing.save_sheet("a" * 64, "7", source, relative, text_only=False)
    monkeypatch.undo()
    left = [path for path in (cache.root / "sheets").iterdir()]
    assert len(left) == 1 and left[0].name.startswith(".old-")
    assert json.loads((left[0] / "output.json").read_text("utf-8"))["data"] == {"summary": "first"}
    # It has a day before it is cleared, counted from when it was moved.
    assert left[0].stat().st_mtime > time.time() - 60


def test_cache_folder_swapped_for_a_link_is_not_followed(tmp_path):
    _winapi = pytest.importorskip("_winapi")
    cache = DescriptionCache(tmp_path / "cache", logging.getLogger("cache-tests"))
    entry, relative = _saved(tmp_path, cache)
    assert cache.find_sheet("a" * 64, "7") is not None
    (tmp_path / "cache").rename(tmp_path / "moved")
    _winapi.CreateJunction(str(tmp_path / "moved"), str(tmp_path / "cache"))
    assert cache.find_sheet("a" * 64, "7") is None and cache.prune() == 0
    source = tmp_path / "generation"
    assert not cache.save_sheet("f" * 64, "7", source, relative, text_only=False)
    assert [path.name for path in (tmp_path / "moved" / "sheets").iterdir()] == [entry.name]


def test_summary_that_fails_the_last_check_is_not_saved(exporting, capsys, monkeypatch):
    book, calls, _ = exporting
    generate = context.generate_markdown
    broken = [True]

    def with_foreign_image(config, evidence, images, usage, logger, *, on_output, **kwargs):
        if kwargs.get("stage") != "workbook" or not broken[0]:
            return generate(config, evidence, images, usage, logger, on_output=on_output, **kwargs)
        calls.append("workbook")
        kwargs["on_usage"]({"inputTokens": 1, "outputTokens": 1, "durationSeconds": 0.1})
        values = {"summary": "See ![figure](img/not-ours.png).", "uncertainties": []}
        on_output(values)
        return render_context(load_context_profile(config, stage="workbook"), values)

    monkeypatch.setattr(context, "generate_markdown", with_foreign_image)
    code, result = export(capsys, book)
    assert code == 1 and calls == ["Data", "Notes", "workbook"]
    assert not (default_root() / "overviews").exists()
    broken[0] = False
    code, result = export(capsys, book)
    assert code == 0 and calls == ["Data", "Notes", "workbook", "workbook"]
    assert statuses(result) == ["cached", "cached", "written"]


def test_sheet_shown_after_being_hidden_is_described_again(exporting, capsys):
    book, calls, _ = exporting
    shown = book.read_bytes()
    with zipfile.ZipFile(book) as archive:
        workbook = archive.read("xl/workbook.xml")
    hidden = workbook.replace(b'name="Notes" sheetId="2"', b'name="Notes" state="hidden" sheetId="2"')
    assert hidden != workbook
    book.write_bytes(rewrite_package(shown, {"xl/workbook.xml": hidden}))
    code, result = export(capsys, book, "--sheet", "Data", "--sheet", "Notes")
    assert code == 0 and calls == ["Data", "Notes", "workbook"]
    book.write_bytes(shown)
    code, result = export(capsys, book, "--force")
    assert code == 0 and calls == ["Data", "Notes", "workbook", "Notes", "workbook"]
    assert statuses(result) == ["cached", "written", "written"]


def test_export_goes_on_without_a_cache_it_cannot_reach(exporting, capsys, tmp_path):
    book, calls, _ = exporting
    blocked = tmp_path / "blocked"
    blocked.write_text("a file where the cache folder would be", encoding="utf-8")
    code, result = export(capsys, book, "--cache-dir", blocked)
    assert code == 0 and statuses(result) == ["written"] * 3
    assert blocked.read_text(encoding="utf-8") == "a file where the cache folder would be"
    assert "saved" not in result["results"][0]["context"]["results"][0]
    code, result = export(capsys, book, "--cache-dir", blocked, "--force")
    assert code == 0 and len(calls) == 6


def test_dry_run_does_not_promise_what_the_run_would_remove(exporting, capsys):
    book, calls, _ = exporting
    assert export(capsys, book)[0] == 0
    old = time.time() - 31 * 86400
    for entry in (default_root() / "sheets").iterdir():
        os.utime(entry / ENTRY, (old, old))
    code, result = export(capsys, book, "--force", "--dry-run")
    assert code == 0 and statuses(result) == ["planned", "planned", "planned"]
    code, result = export(capsys, book, "--force")
    assert code == 0 and len(calls) == 6 and statuses(result) == ["written"] * 3


def test_entry_holding_other_files_is_neither_removed_nor_replaced(tmp_path):
    logger = logging.getLogger("cache-tests")
    cache = DescriptionCache(tmp_path / "cache", logger)
    entry, relative = _saved(tmp_path, cache, name="first")
    (entry / "notes.txt").write_text("kept here by someone", encoding="utf-8")
    old = time.time() - 40 * 86400
    os.utime(entry / ENTRY, (old, old))
    assert cache.prune() == 0 and (entry / "notes.txt").is_file()
    source = tmp_path / "second"
    source.mkdir()
    for path in (tmp_path / "first").iterdir():
        (source / path.name).write_bytes(path.read_bytes())
    replacing = DescriptionCache(tmp_path / "cache", logger, read=False)
    replacing.save_sheet("a" * 64, "7", source, relative, text_only=False)
    assert (entry / "notes.txt").read_text(encoding="utf-8") == "kept here by someone"
    assert [path.name for path in (cache.root / "sheets").iterdir()] == [entry.name]


def test_refused_description_stays_saved_until_another_replaces_it(exporting, capsys):
    book, calls, failing = exporting
    assert export(capsys, book)[0] == 0
    notes = next(
        entry
        for entry in (default_root() / "sheets").iterdir()
        if b"Notes" in (entry / "001.png").read_bytes()
    )
    output = json.loads((notes / "output.json").read_text(encoding="utf-8"))
    output["data"]["summary"] = "## A heading where prose belongs"
    (notes / "output.json").write_text(json.dumps(output), encoding="utf-8")
    record = json.loads((notes / ENTRY).read_text(encoding="utf-8"))
    record["files"]["output.json"] = hashlib.sha256(
        (notes / "output.json").read_bytes()
    ).hexdigest()
    (notes / ENTRY).write_text(json.dumps(record), encoding="utf-8")
    refused = (notes / "output.json").read_bytes()
    # The new description cannot be made: what is saved is left as it is.
    failing.add("Notes")
    code, result = export(capsys, book, "--force")
    assert code == 1 and (notes / "output.json").read_bytes() == refused
    failing.clear()
    code, result = export(capsys, book, "--force")
    assert code == 0 and statuses(result) == ["cached", "written", "written"]
    assert (notes / "output.json").read_bytes() != refused


def test_full_mode_and_context_alias_write_the_same_note(exporting, capsys, monkeypatch):
    book, calls, _ = exporting
    target = book.with_suffix(".xlsx.md")
    for module in (context, export_module):
        monkeypatch.setattr(module, "utc_now", lambda: "2026-01-01T10:00:00+00:00")
    assert export(capsys, book)[0] == 0
    expected = target.read_bytes()
    assert b"overviewPurpose:" not in expected and b"overviewProfile:" not in expected
    assert b"overviewGeneratedAt:" not in expected and b"Overview only:" not in expected
    for options in ([], ["--context"]):
        assert cli.main(["export", str(book), "--mode", "full", "--force", *options]) == 0
        assert target.read_bytes() == expected
    assert calls == ["Data", "Notes", "workbook"]
