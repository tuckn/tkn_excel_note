from __future__ import annotations

import json
import re
import zipfile
from dataclasses import replace

import pytest
import yaml
from tkn_genai_bridge import Profile

import excel_catalog_pipeline.cli as cli
import excel_catalog_pipeline.context as context
import excel_catalog_pipeline.export as export_module
import excel_catalog_pipeline.paths as paths
from excel_catalog_pipeline.adapters.markdown import discover_notes, read_note
from excel_catalog_pipeline.context_profiles import load_context_profile, render_context
from excel_catalog_pipeline.models import AppConfig, SourceConfig, SyncConfig
from excel_catalog_pipeline.note_frontmatter import NoteLoader
from tests.helpers import create_workbook
from tests.test_context import rewrite_package
from tests.test_unified_notes import add_second_sheet


@pytest.fixture
def environment(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(paths, "app_root", lambda: tmp_path / "application")
    book = create_workbook(tmp_path / "books" / "book.xlsx")
    source = SourceConfig("library", book.parent, ("*.xlsx", "*.xlsm"), tmp_path / "managed")
    config = AppConfig("2.0.0", (source,), SyncConfig())
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: config)
    monkeypatch.setattr(context, "resolve_profile", lambda config: Profile())
    real_plan = context.generation_plan
    monkeypatch.setattr(context, "generation_plan", lambda profile, **kwargs: real_plan(profile))
    calls = []

    def render(snapshot, evidence, output, config):
        output.mkdir(parents=True)
        (output / "001.png").write_bytes(b"synthetic-image")
        return [{"image": "001.png", "range": "$A$1:$B$1", "overview": False}]

    def generate(config, evidence, images, usage, logger, *, on_usage, stage="sheet", **kwargs):
        calls.append(stage)
        on_usage({"inputTokens": 12, "outputTokens": 4, "durationSeconds": 0.1})
        values = {
            "summary": "Workbook meaning." if stage == "workbook" else "Sheet meaning.",
            "uncertainties": [],
        }
        if stage == "sheet":
            values.update(conclusion=None, key_points=[], sections=[])
        return render_context(load_context_profile(config, stage=stage), values)

    monkeypatch.setattr(context, "render_sheet", render)
    monkeypatch.setattr(context, "generate_markdown", generate)
    return config, book, calls


def test_plain_export_is_adjacent_and_independent(environment, capsys):
    config, book, calls = environment
    before = book.read_bytes()
    assert cli.main(["--json", "export", str(book)]) == 0
    result = json.loads(capsys.readouterr().out)
    output = book.with_name(book.name + ".md")
    note = read_note(output)
    assert note.frontmatter["type"] == "ExcelExport"
    assert note.frontmatter["sourceFileName"] == "book.xlsx"
    assert "contextProfiles" not in note.frontmatter
    assert not {"sourceRoot", "sourceId", "noteId", "fileKind"}.intersection(note.frontmatter)
    assert "A1: Catalog entry" in note.body and "B1: 42" in note.body
    assert note.body.count("### Data") == 1
    assert "\n## Extracted Text" not in note.body
    assert (
        note.body.index("## Workbook Map")
        < note.body.index("### Data")
        < note.body.index("#### Extracted Text")
    )
    assert "使用profile" not in note.body and "## ブック要約" not in note.body
    assert "Workbook Map" in note.body and "Populated cells" in note.body
    assert "excel-catalog:" not in note.body
    assert result["exported"] == 1 and result["usage"]["calls"] == 0
    assert book.read_bytes() == before and not calls
    assert not config.sources[0].note_root.exists() and not paths.app_root().exists()
    assert discover_notes(replace(config.sources[0], note_root=book.parent)) == []


def test_export_omits_hidden_sheets_unless_explicitly_selected(environment, capsys):
    _, book, _ = environment
    add_second_sheet(book, hidden=True)
    hidden = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b"<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is>"
        b"<t>Hidden-only sentinel</t></is></c></row></sheetData></worksheet>"
    )
    book.write_bytes(rewrite_package(book.read_bytes(), {"xl/worksheets/sheet2.xml": hidden}))

    assert cli.main(["--json", "export", str(book)]) == 0
    note_path = book.with_name(book.name + ".md")
    note = read_note(note_path)
    assert note.frontmatter["extractedSheets"] == ["Data"]
    assert "Hidden-only sentinel" not in note.body
    assert "Extraction omitted because worksheet is hidden by default." in note.body

    assert cli.main(["--json", "export", str(book), "--context", "--sheet", "Second", "--force"]) == 0
    note = read_note(note_path)
    assert "Hidden-only sentinel" in note.body


def _header(note):
    text = note.read_text(encoding="utf-8")
    assert text.startswith("---\n")
    return text[4 : text.index("\n---\n") + 1]


@pytest.mark.parametrize(
    ("created", "modified"),
    [
        ("2025-12-01T00:00:00Z", "2026-01-01T00:00:00+09:00"),
        ("2025-12-01", "2026-01-01T00:00:00.123456-05:00"),
    ],
)
def test_export_frontmatter_quotes_dates_versions_and_path(environment, created, modified):
    _, book, _ = environment
    book = create_workbook(
        book.with_name("O'Brien.xlsx"), subject="", created=created, modified=modified
    )
    assert cli.main(["--json", "export", str(book)]) == 0
    header = _header(book.with_name(book.name + ".md"))
    lines = header.splitlines()
    path = str(book.resolve())
    assert {"type: ExcelExport", "title: Example title", 'schemaVersion: "3.0"'} <= set(lines)
    # Values keep their original precision and offsets; only the quoting is fixed.
    assert f'sourceCreated: "{created}"' in lines and f'sourceModified: "{modified}"' in lines
    assert re.search(r'^generatedAt: "\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{6}\+00:00"$', header, re.M)
    assert "sourceFullPath: '" + path.replace("'", "''") + "'" in lines
    assert 'subject: ""' in lines
    # Hashes are quoted by key, even when the value would read as a string anyway.
    assert re.search(r'^sourceSnapshotSha256: "[0-9a-f]{64}"$', header, re.M)
    # A YAML 1.1 loader with timestamp resolution must still read plain strings.
    loaded = yaml.safe_load(header)
    assert loaded["schemaVersion"] == "3.0" and loaded["sourceFullPath"] == path
    assert (loaded["sourceCreated"], loaded["sourceModified"]) == (created, modified)
    assert isinstance(loaded["generatedAt"], str) and loaded["subject"] == ""


@pytest.mark.parametrize("title", ["yes", "y", "1.0", "1e3", "00123", "2026-10-11", "[x]", "a: b"])
def test_export_double_quotes_strings_that_need_quotes(environment, title):
    _, book, _ = environment
    book = create_workbook(book, title=title, subject="Weekly review")
    assert cli.main(["--json", "export", str(book)]) == 0
    header = _header(book.with_name(book.name + ".md"))
    lines = header.splitlines()
    assert f'title: "{title}"' in lines and "subject: Weekly review" in lines
    # Single quotes stay reserved for the Windows path.
    assert [line for line in lines if ": '" in line] == [
        line for line in lines if line.startswith("sourceFullPath: ")
    ]
    for loader in (yaml.SafeLoader, NoteLoader):
        assert yaml.load(header, Loader=loader)["title"] == title


def test_context_export_quotes_added_timestamps_and_fingerprint(environment):
    _, book, _ = environment
    assert cli.main(["--json", "export", str(book), "--context"]) == 0
    header = _header(book.with_name(book.name + ".md"))
    for key in ("generatedAt", "updated", "contextGeneratedAt"):
        assert re.search(rf'^{key}: "[^"]+\+00:00"$', header, re.M), key
    for key in ("sourceSnapshotSha256", "contextSourceFingerprint"):
        assert re.search(rf'^{key}: "[0-9a-f]{{64}}"$', header, re.M), key
    assert 'schemaVersion: "3.0"' in header.splitlines()
    assert re.search(r"^sourceFullPath: '[^']+'$", header, re.M)
    loaded = yaml.safe_load(header)
    assert all(isinstance(loaded[key], str) for key in ("updated", "contextGeneratedAt"))


def test_context_export_keeps_the_text_of_a_sheet_over_the_cell_limit(environment, monkeypatch):
    config, book, calls = environment
    limited = replace(config, context=replace(config.context, max_cells=1))
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: limited)
    assert cli.main(["--json", "export", str(book), "--context"]) == 0
    text = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    # The limit bounds what is sent to the AI; the text of the sheet is still extracted.
    assert "- A1: Catalog entry | B1: 42" in text and "Extraction skipped" not in text
    assert yaml.safe_load(text.split("---\n")[1])["extractedSheets"] == ["Data"]
    assert calls == []


def test_export_reads_a_workbook_over_the_size_limit_without_excel(environment, monkeypatch):
    config, book, calls = environment
    limited = replace(config, context=replace(config.context, max_workbook_mb=0))
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: limited)
    assert cli.main(["--json", "export", str(book)]) == 0
    text = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert "A1: Catalog entry" in text and calls == []


def test_recursive_folder_export_and_single_output(environment, tmp_path, capsys):
    _, book, _ = environment
    other = create_workbook(book.parent / "nested" / "other.xlsm", macro_enabled=True)
    create_workbook(book.parent / "~$locked.xlsx")
    (book.parent / "legacy.xls").write_bytes(b"unsupported")
    assert cli.main(["--json", "export", str(book.parent)]) == 0
    assert json.loads(capsys.readouterr().out)["files"] == 2
    assert other.with_name(other.name + ".md").exists()
    assert not (book.parent / "~$locked.xlsx.md").exists()
    output = tmp_path / "custom" / "note.md"
    assert cli.main(["--json", "export", str(book), "--output", str(output)]) == 0
    assert output.exists()
    assert cli.main(["--json", "export", str(book.parent), "--output", str(tmp_path / "bad.md")]) == 3
    assert json.loads(capsys.readouterr().out.splitlines()[-1])["status"] == "config-error"
    assert not (tmp_path / "bad.md").exists()


def test_existing_output_requires_force_and_bad_workbook_preserves_it(environment, capsys):
    _, book, calls = environment
    output = book.with_name(book.name + ".md")
    output.write_text("My existing document.", encoding="utf-8")
    assert cli.main(["--json", "export", str(book), "--context"]) == 1
    assert output.read_text() == "My existing document." and not calls
    assert cli.main(["--json", "export", str(book), "--force"]) == 0
    before = output.read_bytes()
    book.write_bytes(b"not a workbook")
    assert cli.main(["--json", "export", str(book), "--force"]) == 1
    assert output.read_bytes() == before
    assert not paths.app_root().exists()


@pytest.mark.parametrize("options", [[], ["--context"]])
def test_dry_run_creates_nothing(environment, tmp_path, capsys, options):
    _, book, calls = environment
    before = set(tmp_path.rglob("*"))
    output = tmp_path / "new-folder" / "note.md"
    assert cli.main(["--json", "export", str(book), "--output", str(output), "--dry-run", *options]) == 0
    result = json.loads(capsys.readouterr().out)
    assert result["planned"] == 1 and result["usage"]["calls"] == 0
    assert set(tmp_path.rglob("*")) == before and not calls


def test_context_export_has_overview_images_and_no_persistent_cache(environment, capsys):
    _, book, calls = environment
    before = book.read_bytes()
    assert cli.main(["--json", "export", str(book), "--context"]) == 0
    result = json.loads(capsys.readouterr().out)
    output = book.with_name(book.name + ".md")
    note = read_note(output)
    assert note.frontmatter["contextStatus"] == "current"
    assert note.frontmatter["contextProfiles"] == ["default-ja"]
    assert (
        note.body.index("Workbook Map")
        < note.body.index("Workbook meaning.")
        < note.body.index("Sheet meaning.")
    )
    assert "excel-catalog:" not in note.body
    assert note.body.count("### Data") == 1
    assert (
        note.body.index("## Workbook Map")
        < note.body.index("Sheet meaning.")
        < note.body.index("#### Extracted Text")
    )
    assert calls == ["sheet", "workbook"] and result["usage"]["calls"] == 2
    images = list(book.parent.glob("img/*/*/*/001.png"))
    assert len(images) == 1
    assert images[0].relative_to(book.parent).as_posix() in note.body
    assert not paths.state_path().exists() and not (paths.state_root() / "context").exists()
    assert book.read_bytes() == before
    assert cli.main(["--json", "export", str(book), "--context", "--force"]) == 0
    assert calls == ["sheet", "workbook", "sheet", "workbook"]
    assert images[0].exists()


def test_failed_overview_keeps_existing_output_and_published_assets(environment, monkeypatch):
    _, book, _ = environment
    output = book.with_name(book.name + ".md")
    output.write_text("Reviewed output.", encoding="utf-8")
    generate = context.generate_markdown

    def fail(*args, **kwargs):
        if kwargs.get("stage") == "workbook":
            raise RuntimeError("Overview failed")
        return generate(*args, **kwargs)

    monkeypatch.setattr(context, "generate_markdown", fail)
    assert cli.main(["--json", "export", str(book), "--context", "--force"]) == 1
    assert output.read_text() == "Reviewed output."
    assert not (book.parent / "img").exists()
    assert not paths.state_path().exists()


def test_edit_during_generation_is_preserved(environment, monkeypatch):
    _, book, _ = environment
    output = book.with_name(book.name + ".md")
    output.write_text("Previous.", encoding="utf-8")
    generate = context.generate_markdown

    def edit(*args, **kwargs):
        output.write_text("User edit during generation.", encoding="utf-8")
        return generate(*args, **kwargs)

    monkeypatch.setattr(context, "generate_markdown", edit)
    assert cli.main(["--json", "export", str(book), "--context", "--force"]) == 1
    assert output.read_text() == "User edit during generation."
    assert not list(book.parent.glob(".*.lock"))


def test_export_retains_long_text_and_formulas(environment):
    _, book, _ = environment
    with zipfile.ZipFile(book) as archive:
        shared = archive.read("xl/sharedStrings.xml").replace(
            b"Catalog entry", b"X" * 20000 + b"END"
        )
        sheet = archive.read("xl/worksheets/sheet1.xml").replace(
            b"<v>42</v>", b"<f>SUM(A2:A4)</f><v>42</v>"
        )
    book.write_bytes(
        rewrite_package(
            book.read_bytes(), {"xl/sharedStrings.xml": shared, "xl/worksheets/sheet1.xml": sheet}
        )
    )
    assert cli.main(["--json", "export", str(book)]) == 0
    text = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert "A1: " + "X" * 20000 + "END | B1: 42 (`=SUM(A2:A4)`)" in text


def test_folder_failure_reports_each_book_and_preserves_success(environment, capsys):
    _, book, _ = environment
    (book.parent / "broken.xlsx").write_bytes(b"broken")
    assert cli.main(["--json", "export", str(book.parent)]) == 1
    result = json.loads(capsys.readouterr().out)
    assert result["files"] == 2 and result["exported"] == 1 and result["errors"] == 1
    assert book.with_name(book.name + ".md").exists()
    assert not (book.parent / "broken.xlsx.md").exists()


@pytest.mark.parametrize("command", ["pull", "push", "status", "adopt", "delete-notes"])
def test_source_commands_require_explicit_source(command, monkeypatch):
    def forbidden(**kwargs):
        raise AssertionError("Configuration must not be read")

    monkeypatch.setattr(cli, "load_config", forbidden)
    with pytest.raises(SystemExit) as error:
        cli.main(["--json", command, *(["--all-missing"] if command == "delete-notes" else [])])
    assert error.value.code == 2


@pytest.mark.parametrize(
    "arguments",
    [["push", "book.xlsx.md", "--source", "library"]],
)
def test_push_rejects_direct_paths(arguments):
    with pytest.raises(SystemExit) as error:
        cli.build_parser().parse_args(arguments)
    assert error.value.code == 2


def test_publication_failure_releases_lock_and_keeps_previous_output(environment, monkeypatch):
    _, book, _ = environment
    output = book.with_name(book.name + ".md")
    output.write_text("Previous output.", encoding="utf-8")
    original = export_module._unchanged_output
    checks = []

    def fail(target, previous):
        checks.append(target)
        original(target, previous)
        if len(checks) == 3:
            raise OSError("Synthetic publication failure")

    monkeypatch.setattr(export_module, "_unchanged_output", fail)
    assert cli.main(["--json", "export", str(book), "--force"]) == 1
    assert output.read_text() == "Previous output."
    assert not list(book.parent.glob(".*.lock"))
    assert not list(book.parent.glob(".*.tmp"))


def test_export_does_not_read_existing_sync_state(environment):
    _, book, _ = environment
    paths.state_root().mkdir(parents=True)
    paths.state_path().write_bytes(b"invalid synchronization data")
    before = {path: path.read_bytes() for path in paths.app_root().rglob("*") if path.is_file()}
    assert cli.main(["--json", "export", str(book), "--context"]) == 0
    assert {path: path.read_bytes() for path in before} == before
    assert not (paths.state_root() / "context").exists()


def test_output_dir_keeps_relative_paths_and_default_names(environment, tmp_path, capsys):
    _, book, _ = environment
    other = create_workbook(book.parent / "nested" / "other.xlsm", macro_enabled=True)
    before = set(book.parent.rglob("*"))
    target = tmp_path / "exports" / "deep"
    assert cli.main(["--json", "export", str(book.parent), "--output-dir", str(target)]) == 0
    result = json.loads(capsys.readouterr().out)
    assert result["exported"] == 2
    expected = {target / "book.xlsx.md", target / "nested" / "other.xlsm.md"}
    assert {path for path in target.rglob("*") if path.is_file()} == expected
    assert {item["outputPath"] for item in result["results"]} == {str(path) for path in expected}
    assert read_note(target / "nested" / "other.xlsm.md").frontmatter["sourceFileName"] == (
        other.name
    )
    assert set(book.parent.rglob("*")) == before
    single = tmp_path / "single"
    assert cli.main(["--json", "export", str(book), "--output-dir", str(single)]) == 0
    assert [path.name for path in single.iterdir()] == ["book.xlsx.md"]


def test_output_dir_keeps_existing_output_guards(environment, tmp_path, capsys):
    _, book, calls = environment
    target = tmp_path / "exports"
    output = target / "book.xlsx.md"
    output.parent.mkdir()
    output.write_text("Reviewed output.", encoding="utf-8")
    assert cli.main(["--json", "export", str(book), "--output-dir", str(target), "--context"]) == 1
    assert output.read_text() == "Reviewed output." and not calls
    assert not list(target.glob(".*.lock"))
    arguments = ["--json", "export", str(book), "--output-dir", str(target), "--context", "--force"]
    assert cli.main(arguments) == 0
    images = list(target.glob("img/*/*/*/001.png"))
    assert len(images) == 1 and images[0].relative_to(target).as_posix() in output.read_text(
        encoding="utf-8"
    )
    assert not (book.parent / "img").exists() and not book.with_name(book.name + ".md").exists()
    capsys.readouterr()
    (tmp_path / "file.txt").write_text("not a folder", encoding="utf-8")
    assert cli.main(["--json", "export", str(book), "--output-dir", str(tmp_path / "file.txt")]) == 3
    assert json.loads(capsys.readouterr().out)["status"] == "config-error"


@pytest.mark.parametrize("options", [[], ["--context"]])
def test_output_dir_dry_run_creates_nothing(environment, tmp_path, capsys, options):
    _, book, calls = environment
    before = set(tmp_path.rglob("*"))
    target = tmp_path / "new" / "exports"
    arguments = ["--json", "export", str(book.parent), "--output-dir", str(target), "--dry-run"]
    assert cli.main([*arguments, *options]) == 0
    result = json.loads(capsys.readouterr().out)
    assert result["planned"] == 1 and result["results"][0]["outputPath"] == str(
        target / "book.xlsx.md"
    )
    assert set(tmp_path.rglob("*")) == before and not calls


def test_output_and_output_dir_cannot_be_combined(environment, tmp_path, capsys):
    _, book, _ = environment
    arguments = ["--json", "export", str(book), "--output", str(tmp_path / "a.md")]
    with pytest.raises(SystemExit) as error:
        cli.main([*arguments, "--output-dir", str(tmp_path / "out")])
    assert error.value.code == 2
    assert json.loads(capsys.readouterr().out)["status"] == "argument-error"
    assert not (tmp_path / "a.md").exists() and not (tmp_path / "out").exists()


def test_text_export_says_it_has_no_ai_descriptions(environment):
    _, book, _ = environment
    output = book.with_name(book.name + ".md")
    assert cli.main(["--json", "export", str(book)]) == 0
    text = output.read_text(encoding="utf-8")
    body = text[text.index("\n---\n") + 5 :]
    # The notice sits between the title and the Workbook Map after sheet arrangement.
    assert body.startswith("\n# Example title\n\n" + export_module.NO_CONTEXT_NOTICE + "\n\n## Workbook Map\n")
    assert body.count(export_module.NO_CONTEXT_NOTICE) == 1
    assert cli.main(["--json", "export", str(book), "--context", "--force"]) == 0
    assert export_module.NO_CONTEXT_NOTICE not in output.read_text(encoding="utf-8")


def test_export_frontmatter_records_last_modified_by(environment):
    _, book, _ = environment
    assert cli.main(["--json", "export", str(book)]) == 0
    lines = _header(book.with_name(book.name + ".md")).splitlines()
    assert lines[lines.index("author: Example author") + 1] == 'lastModifiedBy: ""'
    book = create_workbook(book, last_modified_by="Example editor")
    assert cli.main(["--json", "export", str(book), "--force"]) == 0
    note = read_note(book.with_name(book.name + ".md"))
    assert note.frontmatter["lastModifiedBy"] == "Example editor"
    keys = list(note.frontmatter)
    assert keys.index("lastModifiedBy") == keys.index("author") + 1


def test_context_export_log_summary_names_export(environment, capsys):
    _, book, _ = environment
    assert cli.main(["--json", "export", str(book), "--context"]) == 0
    err = capsys.readouterr().err
    assert "AI export: result=success" in err and "AI pull:" not in err


def test_force_does_not_replace_a_synchronized_proxy_note(environment, tmp_path):
    _, book, _ = environment
    target = tmp_path / "notes"
    output = target / "book.xlsx.md"
    output.parent.mkdir()
    proxy = '---\ntype: Excel\nschemaVersion: "4.0.0"\ntitle: Example\n---\n\nMy notes.\n'
    output.write_text(proxy, encoding="utf-8")
    assert cli.main(["--json", "export", str(book), "--output-dir", str(target), "--force"]) == 1
    assert output.read_text(encoding="utf-8") == proxy
    assert cli.main(["--json", "export", str(book), "--output", str(output), "--force"]) == 1
    assert output.read_text(encoding="utf-8") == proxy


def test_output_dir_dry_run_reports_a_file_blocking_the_folder(environment, tmp_path, capsys):
    _, book, calls = environment
    create_workbook(book.parent / "nested" / "other.xlsx")
    target = tmp_path / "exports"
    target.mkdir()
    (target / "nested").write_text("not a folder", encoding="utf-8")
    arguments = ["--json", "export", str(book.parent), "--output-dir", str(target), "--dry-run"]
    assert cli.main([*arguments, "--context"]) == 1
    result = json.loads(capsys.readouterr().out)
    assert result["planned"] == 1 and result["errors"] == 1 and not calls
    assert "blocked by a file" in next(
        item["message"] for item in result["results"] if item["status"] == "export-error"
    )


def test_output_dir_rejects_a_linked_subfolder_outside_it(environment, tmp_path, capsys):
    _winapi = pytest.importorskip("_winapi")
    _, book, _ = environment
    create_workbook(book.parent / "nested" / "other.xlsx")
    target = tmp_path / "exports"
    target.mkdir()
    outside = tmp_path / "outside"
    outside.mkdir()
    _winapi.CreateJunction(str(outside), str(target / "nested"))
    assert cli.main(["--json", "export", str(book.parent), "--output-dir", str(target)]) == 1
    result = json.loads(capsys.readouterr().out)
    assert result["exported"] == 1 and (target / "book.xlsx.md").exists()
    assert "escapes --output-dir" in next(
        item["message"] for item in result["results"] if item["status"] == "export-error"
    )
    assert list(outside.iterdir()) == []


def test_force_does_not_replace_markdown_with_unreadable_frontmatter(environment, tmp_path):
    _, book, _ = environment
    output = tmp_path / "notes" / "book.xlsx.md"
    output.parent.mkdir()
    broken = "---\ntype: Excel\ntitle: [unclosed\n---\n\nMy notes.\n"
    output.write_text(broken, encoding="utf-8")
    assert cli.main(["--json", "export", str(book), "--output", str(output), "--force"]) == 1
    assert output.read_text(encoding="utf-8") == broken


@pytest.mark.parametrize("options", [["--dry-run"], ["--force"]])
def test_output_dir_rejects_a_linked_assets_folder(environment, tmp_path, capsys, options):
    _winapi = pytest.importorskip("_winapi")
    _, book, calls = environment
    target = tmp_path / "exports"
    target.mkdir()
    outside = tmp_path / "outside"
    outside.mkdir()
    _winapi.CreateJunction(str(outside), str(target / "img"))
    arguments = ["--json", "export", str(book), "--output-dir", str(target), "--context"]
    assert cli.main([*arguments, *options]) == 1
    assert "assets directory" in json.loads(capsys.readouterr().out)["results"][0]["message"]
    assert list(outside.iterdir()) == [] and not calls


def test_output_dir_rejects_books_that_share_one_linked_output(environment, tmp_path, capsys):
    _winapi = pytest.importorskip("_winapi")
    _, book, _ = environment
    create_workbook(book.parent / "a" / "same.xlsx")
    create_workbook(book.parent / "b" / "same.xlsx")
    target = tmp_path / "exports"
    (target / "a").mkdir(parents=True)
    _winapi.CreateJunction(str(target / "a"), str(target / "b"))
    assert cli.main(["--json", "export", str(book.parent), "--output-dir", str(target)]) == 3
    assert "share one export output" in json.loads(capsys.readouterr().out)["message"]
    assert list((target / "a").iterdir()) == []


def test_text_export_ignores_a_linked_assets_folder(environment, tmp_path):
    _winapi = pytest.importorskip("_winapi")
    _, book, _ = environment
    target = tmp_path / "exports"
    target.mkdir()
    outside = tmp_path / "outside"
    outside.mkdir()
    _winapi.CreateJunction(str(outside), str(target / "img"))
    assert cli.main(["--json", "export", str(book), "--output-dir", str(target)]) == 0
    assert (target / "book.xlsx.md").exists() and list(outside.iterdir()) == []


def test_force_replaces_markdown_with_empty_frontmatter(environment, tmp_path):
    _, book, _ = environment
    output = tmp_path / "notes" / "book.xlsx.md"
    output.parent.mkdir()
    output.write_text("---\n---\n\nOld export.\n", encoding="utf-8")
    assert cli.main(["--json", "export", str(book), "--output", str(output), "--force"]) == 0
    assert read_note(output).frontmatter["type"] == "ExcelExport"


def test_force_keeps_a_proxy_note_with_a_byte_order_mark(environment, tmp_path):
    _, book, _ = environment
    output = tmp_path / "notes" / "book.xlsx.md"
    output.parent.mkdir()
    proxy = "﻿---\ntype: Excel\ntitle: Example\n---\n\nMy notes.\n".encode()
    output.write_bytes(proxy)
    assert cli.main(["--json", "export", str(book), "--output", str(output), "--force"]) == 1
    assert output.read_bytes() == proxy


def test_export_works_where_the_junction_tag_is_undefined(environment, tmp_path, monkeypatch):
    # Only Windows defines the reparse tag; elsewhere every real path is not a junction.
    monkeypatch.delattr(paths.stat, "IO_REPARSE_TAG_MOUNT_POINT", raising=False)
    _, book, _ = environment
    assert not export_module._is_link(book) and not export_module._is_link(book.parent)
    target = tmp_path / "exports"
    (target / "img").mkdir(parents=True)
    arguments = ["--json", "export", str(book), "--output-dir", str(target), "--context"]
    assert cli.main(arguments) == 0
    assert cli.main([*arguments, "--force"]) == 0
    assert (target / "book.xlsx.md").exists() and list(target.glob("img/*/*/*/001.png"))


def _review(book):
    from tests.helpers import create_review_workbook

    return create_review_workbook(book)


def test_export_shows_marks_tables_and_threads(environment):
    _, book, _ = environment
    _review(book)
    assert cli.main(["--json", "export", str(book)]) == 0
    text = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert yaml.safe_load(text.split("---\n")[1])["layout"] == "single"
    body = text[text.index("#### Extracted Text") :]
    assert "`~~text~~` is struck through" in body
    assert "- A1: {color:FF0000}Title{/color}\n" in body
    assert "\n\n**Table: Items (A3:C6)**\n\n| Row | No (A) | Item (B) | Note (C) |\n" in body
    assert "| 5 | 2 | ~~gone~~ | ~~old~~{color:FF0000}new{/color} |\n" in body
    # Only red text is marked; the theme color of this cell is decoration.
    assert "| 6 | 3 | themed | 2026-11-20 (`=TODAY()`) |\n\n" in body
    assert "is red text and `==text==` is on a yellow fill" in body
    assert (
        "- Thread at B4 [resolved]: Reviewer One (2026-11-20T01:15Z): Check this\n"
        "  Reply: Author Two (2026-11-21T00:02Z): Fixed\n- Comment at C5: Old note\n" in body
    )
    assert "Threaded comment" not in text and "example.com" not in text


def test_no_marks_leaves_text_as_saved(environment):
    _, book, _ = environment
    _review(book)
    assert cli.main(["--json", "export", str(book), "--no-marks"]) == 0
    text = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert "| 5 | 2 | gone | oldnew |" in text and "- A1: Title\n" in text
    assert "- A8: ~~tilde~~ {color:x} | B8: link" in text
    assert "is struck through" not in text and "{color:FF0000}" not in text
    assert cli.main(["--json", "export", str(book), "--no-marks", "--all-colors", "--force"]) == 3


def test_all_colors_marks_every_text_color(environment):
    _, book, _ = environment
    _review(book)
    arguments = ["--json", "export", str(book), "--all-colors", "--layout", "split"]
    assert cli.main(arguments) == 0
    index = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert "| # | Sheet | Characters | Tables | Struck | Colored | Highlighted | Comments |" in index
    assert "Struck, Colored and Highlighted: cells and shapes with struck-through text, colored text" in index
    folder = book.with_name(book.name + ".d")
    sheet = (folder / "sheets" / "01_Data.md").read_text(encoding="utf-8")
    assert "| 6 | 3 | {color:C04F15}themed{/color} | 2026-11-20 (`=TODAY()`) |" in sheet
    assert "`{color:RRGGBB}text{/color}` has that text color and `==text==`" in sheet
    changes = (folder / "changes.md").read_text(encoding="utf-8")
    assert "### Colored text\n\n- A1: {color:FF0000}Title{/color}\n" in changes
    assert "- B6: {color:C04F15}themed{/color}\n" in changes


def test_split_layout_writes_an_index_and_a_folder(environment, capsys):
    from tests.helpers import create_review_workbook

    _, book, _ = environment
    create_review_workbook(book, rows=40)
    assert cli.main(["--json", "export", str(book), "--layout", "split"]) == 0
    result = json.loads(capsys.readouterr().out)["results"][0]
    index = book.with_name("book.xlsx.md")
    folder = book.with_name("book.xlsx.d")
    assert result["folderPath"] == str(folder)
    assert sorted(path.relative_to(folder).as_posix() for path in folder.rglob("*.*")) == [
        "changes.md",
        "manifest.json",
        "sheets/01_Data.md",
        "tables/Items.jsonl",
    ]
    listed = json.loads((folder / "manifest.json").read_text(encoding="utf-8"))["files"]
    assert sorted(listed) == ["changes.md", "sheets/01_Data.md", "tables/Items.jsonl"]
    text = index.read_text(encoding="utf-8")
    assert yaml.safe_load(text.split("---\n")[1])["layout"] == "split"
    assert "## Workbook Map" in text and "#### Extracted Text" not in text
    assert "| # | Sheet | Characters | Tables | Struck | Red | Highlighted | Comments |" in text
    assert "Struck, Red and Highlighted: cells and shapes with struck-through text, red text" in text
    row = next(line for line in text.splitlines() if line.startswith("| 1 |"))
    assert "[Data](book.xlsx.d/sheets/01_Data.md)" in row
    assert "[Items](book.xlsx.d/tables/Items.jsonl) (40 rows) | 2 | 2 |  | 3 |" in row
    sheet = (folder / "sheets" / "01_Data.md").read_text(encoding="utf-8")
    assert sheet.startswith("# book.xlsx / Data\n\nIndex: [book.xlsx.md](../../book.xlsx.md)\n")
    assert "- A1: {color:FF0000}Title{/color}" in sheet and "| 5 | 2 |" not in sheet
    assert (
        "**Table: Items (A3:C43)**\n\n40 rows; columns: No (A), Item (B), Note (C). "
        "All rows, one JSON object per line: [Items.jsonl](../tables/Items.jsonl)" in sheet
    )
    records = [
        json.loads(line)
        for line in (folder / "tables" / "Items.jsonl").read_text(encoding="utf-8").splitlines()
    ]
    assert records[0]["_range"] == "A3:C43" and len(records) == 41
    assert records[2] == {"_row": 5, "No": "2", "Item": "~~gone~~", "Note": "~~old~~{color:FF0000}new{/color}"}
    assert records[-1] == {"_row": 43, "No": "40", "Item": "filler"}
    changes = (folder / "changes.md").read_text(encoding="utf-8")
    assert "### Struck through\n\n- B5: ~~gone~~\n" in changes
    assert "### Red text\n\n- A1: {color:FF0000}Title{/color}\n" in changes
    assert "themed" not in changes and "Yellow fill" not in changes
    assert "- Thread at B4 [resolved]: Reviewer One" in changes


def test_split_layout_keeps_small_tables_in_the_sheet_file(environment):
    _, book, _ = environment
    _review(book)
    assert cli.main(["--json", "export", str(book), "--layout", "split"]) == 0
    folder = book.with_name("book.xlsx.d")
    assert not (folder / "tables").exists()
    assert "| 5 | 2 | ~~gone~~ |" in (folder / "sheets" / "01_Data.md").read_text(encoding="utf-8")


def test_split_force_replaces_only_files_it_listed(environment, capsys):
    from tests.helpers import create_review_workbook

    _, book, _ = environment
    create_review_workbook(book, rows=40)
    arguments = ["--json", "export", str(book), "--layout", "split"]
    assert cli.main(arguments) == 0
    folder = book.with_name("book.xlsx.d")
    # Without --force, neither the index nor the folder is replaced.
    assert cli.main(arguments) == 1
    kept = folder / "sheets" / "my notes.md"
    kept.write_text("mine", encoding="utf-8")
    _review(book)  # The table is small now, so its file is no longer written.
    capsys.readouterr()
    assert cli.main([*arguments, "--force"]) == 0
    assert not (folder / "tables" / "Items.jsonl").exists()
    assert kept.read_text(encoding="utf-8") == "mine"
    listed = json.loads((folder / "manifest.json").read_text(encoding="utf-8"))["files"]
    assert sorted(listed) == ["changes.md", "sheets/01_Data.md"]
    # A file that was edited after export wrote it stops the next export before any write.
    sheet = folder / "sheets" / "01_Data.md"
    sheet.write_text("edited by hand", encoding="utf-8")
    index = book.with_name("book.xlsx.md").read_bytes()
    capsys.readouterr()
    assert cli.main([*arguments, "--force"]) == 1
    message = json.loads(capsys.readouterr().out)["results"][0]["message"]
    assert message.endswith("or that was changed since: sheets/01_Data.md")
    assert sheet.read_text(encoding="utf-8") == "edited by hand"
    assert book.with_name("book.xlsx.md").read_bytes() == index


def test_split_force_keeps_an_obsolete_file_that_was_edited(environment):
    from tests.helpers import create_review_workbook

    _, book, _ = environment
    create_review_workbook(book, rows=40)
    arguments = ["--json", "export", str(book), "--layout", "split"]
    assert cli.main(arguments) == 0
    table = book.with_name("book.xlsx.d") / "tables" / "Items.jsonl"
    table.write_text("edited by hand", encoding="utf-8")
    _review(book)  # The table is small now; its file would be removed as obsolete.
    assert cli.main([*arguments, "--force"]) == 0
    assert table.read_text(encoding="utf-8") == "edited by hand"
    listed = json.loads(table.parent.parent.joinpath("manifest.json").read_text(encoding="utf-8"))
    assert sorted(listed["files"]) == ["changes.md", "sheets/01_Data.md"]


def test_split_refuses_a_manifest_that_export_did_not_write(environment, capsys):
    _, book, _ = environment
    folder = book.with_name("book.xlsx.d")
    folder.mkdir()
    (folder / "manifest.json").write_text('{"files": {"changes.md": ["0"]}}', encoding="utf-8")
    (folder / "changes.md").write_text("mine", encoding="utf-8")
    arguments = ["--json", "export", str(book), "--layout", "split", "--force"]
    assert cli.main(arguments) == 1
    message = json.loads(capsys.readouterr().out)["results"][0]["message"]
    assert "no manifest.json written by export" in message
    assert (folder / "changes.md").read_text(encoding="utf-8") == "mine"


def test_split_keeps_obsolete_files_when_the_index_cannot_be_replaced(environment, monkeypatch):
    from tests.helpers import create_review_workbook

    _, book, _ = environment
    create_review_workbook(book, rows=40)
    arguments = ["--json", "export", str(book), "--layout", "split"]
    assert cli.main(arguments) == 0
    folder = book.with_name("book.xlsx.d")
    index = book.with_name("book.xlsx.md").read_bytes()
    sheet = (folder / "sheets" / "01_Data.md").read_bytes()
    _review(book)
    real = export_module._unchanged_output
    calls = []

    def fail_late(target, previous):
        calls.append(target)
        if len(calls) == 3:  # The check just before the index is replaced.
            raise export_module.ContextError("Export output changed during generation")
        real(target, previous)

    monkeypatch.setattr(export_module, "_unchanged_output", fail_late)
    assert cli.main([*arguments, "--force"]) == 1
    # The old index still finds the file it links to.
    assert book.with_name("book.xlsx.md").read_bytes() == index
    assert (folder / "tables" / "Items.jsonl").is_file()
    # Files that were already replaced are put back, so they match the old index.
    assert (folder / "sheets" / "01_Data.md").read_bytes() == sheet
    monkeypatch.setattr(export_module, "_unchanged_output", real)
    assert cli.main([*arguments, "--force"]) == 0
    assert not (folder / "tables" / "Items.jsonl").exists()


def test_split_names_avoid_reserved_names_and_escape_fragments():
    from excel_catalog_pipeline.export_layout import link, safe_name

    assert safe_name("CON", "table") == "CON_" and safe_name("com1", "table") == "com1_"
    assert safe_name("Console", "table") == "Console" and safe_name('a<b>:"c"', "x") == "a b c"
    assert safe_name("CON.release", "table") == "CON_.release"
    assert link("a&amp;b", "a&amp;b.d/changes.md") == "[a&amp;b](a%26amp;b.d/changes.md)"
    assert safe_name(" . ", "sheet") == "sheet"
    assert link("Review #1", "book.d/sheets/01_Review #1.md") == (
        "[Review #1](<book.d/sheets/01_Review %231.md>)"
    )
    assert link("50%", "a/50%.md") == "[50%](a/50%25.md)"


def test_split_refuses_a_folder_without_a_manifest(environment, capsys):
    _, book, _ = environment
    folder = book.with_name("book.xlsx.d")
    folder.mkdir()
    (folder / "report.md").write_text("mine", encoding="utf-8")
    arguments = ["--json", "export", str(book), "--layout", "split"]
    assert cli.main(arguments) == 1
    assert "use --force" in json.loads(capsys.readouterr().out)["results"][0]["message"]
    assert cli.main([*arguments, "--force"]) == 1
    assert "no manifest.json written by export" in json.loads(capsys.readouterr().out)["results"][0]["message"]
    assert not book.with_name("book.xlsx.md").exists()
    assert [path.name for path in folder.iterdir()] == ["report.md"]


def test_split_dry_run_creates_nothing(environment):
    _, book, _ = environment
    assert cli.main(["--json", "export", str(book), "--layout", "split", "--dry-run"]) == 0
    assert [path.name for path in book.parent.iterdir()] == ["book.xlsx"]


def test_split_context_keeps_images_in_the_folder(environment, tmp_path):
    _, book, calls = environment
    target = tmp_path / "exports"
    arguments = ["--json", "export", str(book), "--output-dir", str(target), "--context"]
    assert cli.main([*arguments, "--layout", "split"]) == 0
    folder = target / "book.xlsx.d"
    assert calls == ["sheet", "workbook"]
    assert not (target / "img").exists() and list(folder.glob("img/*/sheet-1/*/001.png"))
    index = (target / "book.xlsx.md").read_text(encoding="utf-8")
    assert "Workbook meaning." in index and "Sheet meaning." not in index
    assert (
        "| # | Sheet | Characters | Tables | Images | Struck | Red | Highlighted | Comments |" in index
    )
    assert "| 1 | [Data](book.xlsx.d/sheets/01_Data.md) |" in index
    sheet = (folder / "sheets" / "01_Data.md").read_text(encoding="utf-8")
    assert "Sheet meaning." in sheet and "- A1: Catalog entry | B1: 42" in sheet
    link = re.search(r"\]\((\.\./img/[^)]+/001\.png)\)", sheet)
    assert link and (folder / "sheets" / link[1]).resolve().is_file()
    assert "excel-catalog:" not in index + sheet


def test_split_rejects_a_linked_folder(environment, tmp_path, capsys):
    _, book, _ = environment
    outside = tmp_path / "outside"
    outside.mkdir()
    folder = book.with_name("book.xlsx.d")
    try:
        folder.symlink_to(outside, target_is_directory=True)
    except OSError:
        pytest.skip("Symbolic links are not available")
    assert cli.main(["--json", "export", str(book), "--layout", "split", "--force"]) == 1
    message = json.loads(capsys.readouterr().out)["results"][0]["message"]
    assert message == "Export folder must not be a symbolic link or junction"
    assert not list(outside.iterdir())


def test_split_force_follows_a_sheet_renamed_only_in_case(environment):

    _, book, _ = environment
    arguments = ["--json", "export", str(book), "--layout", "split"]
    assert cli.main(arguments) == 0
    folder = book.with_name("book.xlsx.d")
    with zipfile.ZipFile(book) as archive:
        workbook = archive.read("xl/workbook.xml").replace(b'name="Data"', b'name="DATA"')
    book.write_bytes(rewrite_package(book.read_bytes(), {"xl/workbook.xml": workbook}))
    assert cli.main([*arguments, "--force"]) == 0
    listed = json.loads((folder / "manifest.json").read_text(encoding="utf-8"))["files"]
    assert sorted(listed) == ["changes.md", "sheets/01_DATA.md"]
    names = [path.name for path in (folder / "sheets").iterdir()]
    assert len(names) == 1 and names[0].casefold() == "01_data.md"
    assert "# book.xlsx / DATA" in (folder / "sheets" / "01_DATA.md").read_text(encoding="utf-8")


def test_failed_split_takes_back_only_files_it_still_recognizes(tmp_path):
    folder = tmp_path / "book.xlsx.d"
    earlier = {"sheets/a.md": "old a", "sheets/b.md": "old b"}
    arguments = (folder, None, True)
    export_module._finish_folder(
        folder, earlier, export_module._write_folder(folder, earlier, *arguments[1:])
    )
    manifest = (folder / "manifest.json").read_bytes()
    update = {"sheets/a.md": "new a", "sheets/b.md": "new b", "sheets/c.md": "new c"}
    state = export_module._write_folder(folder, update, *arguments[1:])
    # Someone saves one of the files before the export fails and is taken back.
    (folder / "sheets" / "b.md").write_text("saved by someone", encoding="utf-8")
    export_module._restore_folder(folder, state)
    assert (folder / "sheets" / "a.md").read_text(encoding="utf-8") == "old a"
    assert (folder / "sheets" / "b.md").read_text(encoding="utf-8") == "saved by someone"
    assert not (folder / "sheets" / "c.md").exists()
    # The record still allows both contents of the files, since one could not be taken back.
    assert (folder / "manifest.json").read_bytes() != manifest
    # When everything is taken back, the record from before the attempt is in place again.
    (folder / "sheets" / "b.md").write_text("old b", encoding="utf-8")
    before = (folder / "manifest.json").read_bytes()
    state = export_module._write_folder(folder, update, *arguments[1:])
    export_module._restore_folder(folder, state)
    assert (folder / "manifest.json").read_bytes() == before
    assert (folder / "sheets" / "a.md").read_text(encoding="utf-8") == "old a"
    assert sorted(path.name for path in (folder / "sheets").iterdir()) == ["a.md", "b.md"]


def test_split_links_escape_question_marks():
    from excel_catalog_pipeline.export_layout import link

    assert link("report?v1.md", "../../report?v1.md") == "[report?v1.md](../../report%3Fv1.md)"


def test_split_layout_lists_yellow_fills_of_cells_and_shapes(environment):
    from tests.test_context import rewrite_package
    from tests.test_sheet_text import SHAPES, styled_book

    _, book, _ = environment
    styled_book(book)
    # Two shapes of the group are yellow; the group is one drawing in the lists.
    shapes = SHAPES.replace("FFFF99", "FFFF00")
    book.write_bytes(
        rewrite_package(book.read_bytes(), {"xl/drawings/drawing1.xml": shapes.encode()})
    )
    assert cli.main(["--json", "export", str(book), "--layout", "split"]) == 0
    index = book.with_name(book.name + ".md").read_text(encoding="utf-8")
    assert "| # | Sheet | Characters | Tables | Struck | Red | Highlighted | Comments |" in index
    row = next(line for line in index.splitlines() if line.startswith("| 1 |"))
    assert row.endswith("|  | 1 | 2 | 3 | 1 |")
    assert "a group of shapes counts once" in index
    folder = book.with_name(book.name + ".d")
    changes = (folder / "changes.md").read_text(encoding="utf-8")
    assert (
        "### Yellow fill\n\n- D2:     =={color:FF0000}Rich label{/color}==\n"
        "- Shape at B2: ==~~old~~ {color:FF0000}new{/color} blue== / "
        "==\\~\\~second\\~\\~==\n"
        "- Shape group at A6: plain / ==marked== / ==pale==\n" in changes
    )
    assert "### Struck through\n\n- Shape at B2: " in changes
    sheet = (folder / "sheets" / "01_Data.md").read_text(encoding="utf-8")
    assert "| D2:     =={color:FF0000}Rich label{/color}==\n" in sheet
    assert "- Shape group at A6: plain / ==marked== / ==pale==\n" in sheet
