from __future__ import annotations

import json
import re
import zipfile
from dataclasses import replace
from pathlib import Path

import pytest
from tkn_genai_bridge import Profile

import excel_catalog_pipeline.cli as cli
import excel_catalog_pipeline.context as context
import excel_catalog_pipeline.paths as paths
from excel_catalog_pipeline.adapters.markdown import read_note
from excel_catalog_pipeline.adapters.ooxml import read_core_properties
from excel_catalog_pipeline.context_profiles import load_context_profile, render_context
from excel_catalog_pipeline.context_source import SheetSkipError
from excel_catalog_pipeline.models import AppConfig, SourceConfig, SyncConfig
from tests.helpers import create_workbook
from tests.test_context import rewrite_package


@pytest.fixture
def setup(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(paths, "app_root", lambda: tmp_path / "application")
    book = create_workbook(tmp_path / "books" / "nested" / "book.xlsx")
    output = tmp_path / "notes" / "book.xlsx.md"
    source = SourceConfig(
        "library", book.parent, ("*.xlsx", "*.xlsm"), output.parent, frontmatter_term_format="plain"
    )
    config = AppConfig("2.0.0", (source,), SyncConfig())
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: config)
    monkeypatch.setattr(context, "resolve_profile", lambda config: Profile())
    real_plan = context.generation_plan
    monkeypatch.setattr(context, "generation_plan", lambda profile, **kwargs: real_plan(profile))
    calls = []

    def render(snapshot, evidence, output, config):
        output.mkdir(parents=True)
        (output / "001.png").write_bytes(b"image")
        return [{"image": "001.png", "range": "$A$1:$B$1", "overview": False}]

    def generate(
        config, evidence, images, usage, logger, *, on_usage, stage="sheet", on_output=None, **kwargs
    ):
        calls.append((stage, evidence))
        on_usage({"inputTokens": 12, "outputTokens": 4, "durationSeconds": 0.1})
        values = {
            "summary": "Workbook meaning." if stage == "workbook" else "Sheet meaning.",
            "uncertainties": [],
        }
        if stage == "sheet":
            values.update(conclusion=None, key_points=[], sections=[])
        if on_output is not None:
            on_output(values)
        return render_context(load_context_profile(config, stage=stage), values)

    monkeypatch.setattr(context, "render_sheet", render)
    monkeypatch.setattr(context, "generate_markdown", generate)
    return config, book, output, calls


def pull(book, output=None, *options):
    return cli.main(["--json", "pull", "--source", "library", *options])


def change_cell(book):
    with zipfile.ZipFile(book) as archive:
        sheet = archive.read("xl/worksheets/sheet1.xml").replace(b"<v>42</v>", b"<v>43</v>")
    book.write_bytes(rewrite_package(book.read_bytes(), {"xl/worksheets/sheet1.xml": sheet}))


def test_source_create_update_push_preserves_identity_and_user_text(setup):
    _, book, output, calls = setup
    before = book.read_bytes()
    assert pull(book, output) == 0
    first = read_note(output)
    assert first.frontmatter["type"] == "Excel"
    assert first.frontmatter["contextStatus"] == "not-generated"
    assert "contextProfiles" not in first.frontmatter
    assert book.read_bytes() == before and not calls
    output.write_text(
        output.read_text(encoding="utf-8").replace('title: "Example title"', 'title: "Edited title"')
        + "\n## My notes\nKeep this.\n",
        encoding="utf-8",
    )
    assert pull(book) == 0
    assert not book.with_name(book.name + ".md").exists()
    assert read_note(output).note_id == first.note_id
    assert "Keep this." in read_note(output).body
    body_before_push = read_note(output).body
    assert cli.main(["--json", "push", "--source", "library", "--note", str(output)]) == 0
    assert read_note(output).body == body_before_push
    with zipfile.ZipFile(book) as archive:
        assert read_core_properties(archive)["title"] == "Edited title"
    assert read_note(output).note_id == first.note_id
    assert "Keep this." in read_note(output).body


def test_ai_creates_overview_and_frontmatter_reuses_cache_then_marks_stale(setup):
    _, book, output, calls = setup
    assert pull(book, output, "--context") == 0
    note = read_note(output)
    assert note.frontmatter["contextStatus"] == "current"
    assert note.frontmatter["contextAnalyzedSheets"] == ["Data"]
    assert note.frontmatter["contextProfiles"] == ["default-ja"]
    assert "Workbook meaning." in note.body and "Sheet meaning." in note.body
    assert note.body.index("context-workbook") < note.body.index("context-1")
    assert [stage for stage, _ in calls] == ["sheet", "workbook"]
    assert pull(book, None, "--context") == 0
    assert len(calls) == 2
    change_cell(book)
    assert pull(book) == 0
    assert read_note(output).frontmatter["contextStatus"] == "stale"
    assert read_note(output).frontmatter["contextProfiles"] == ["default-ja"]
    assert "Workbook meaning." in read_note(output).body and len(calls) == 2
    assert pull(book, None, "--context") == 0
    assert len(calls) == 4 and read_note(output).frontmatter["contextStatus"] == "current"


def test_first_ai_dry_run_does_not_create_note_assets_or_state(setup, capsys):
    _, book, output, calls = setup
    before = book.read_bytes()
    assert pull(book, output, "--context", "--dry-run") == 0
    result = json.loads(capsys.readouterr().out)
    assert result["usage"]["calls"] == 0
    assert not output.parent.exists() and not paths.app_root().exists() and not calls
    assert book.read_bytes() == before


@pytest.mark.parametrize("phrase", ["Sheet meaning.", "Workbook meaning."])
def test_edited_ai_sections_are_protected_before_writes(setup, phrase):
    _, book, output, calls = setup
    assert pull(book, output, "--context") == 0
    output.write_text(
        output.read_text(encoding="utf-8").replace(phrase, "Reviewed text.")
        + "\nPersonal annotation.\n",
        encoding="utf-8",
    )
    before = output.read_bytes()
    assert pull(book, None, "--context") == 1
    assert output.read_bytes() == before and len(calls) == 2
    assert pull(book, None, "--context", "--force") == 0
    assert "Personal annotation." in output.read_text(encoding="utf-8")


def test_source_root_change_preserves_note_and_base(setup, monkeypatch):
    config, book, output, _ = setup
    assert pull(book, output) == 0
    note_id = read_note(output).note_id
    output.write_text(
        output.read_text(encoding="utf-8").replace('title: "Example title"', 'title: "My title"'),
        encoding="utf-8",
    )
    source = SourceConfig(
        "library",
        book.parent.parent,
        ("*.xlsx",),
        output.parent,
        recursive=True,
        frontmatter_term_format="plain",
    )
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: replace(config, sources=(source,)))
    assert cli.main(["--json", "pull", "--source", "library"]) == 0
    note = read_note(output)
    assert note.note_id == note_id and note.frontmatter["title"] == "My title"
    assert note.frontmatter["sourceFileName"] == "nested/book.xlsx"
    assert list(output.parent.rglob("*.md")) == [output]
    state = json.loads(paths.state_path().read_text(encoding="utf-8"))
    assert len(state["entries"]) == 1
    assert cli.main(["--json", "push", "--source", "library", "--note", str(output)]) == 0
    with zipfile.ZipFile(book) as archive:
        assert read_core_properties(archive)["title"] == "My title"


def test_unknown_sheet_fails_before_first_note_is_written(setup):
    _, book, output, calls = setup
    assert pull(book, output, "--context", "--sheet", "Missing") == 1
    assert not output.exists() and not paths.state_path().exists() and not calls


def test_ai_failure_keeps_previous_overview_and_marks_stale(setup, monkeypatch):
    _, book, output, _ = setup
    assert pull(book, output, "--context") == 0
    change_cell(book)
    original_generate = context.generate_markdown

    def fail(*args, **kwargs):
        if kwargs.get("stage") == "workbook":
            raise RuntimeError("overview failed")
        return original_generate(*args, **kwargs)

    monkeypatch.setattr(context, "generate_markdown", fail)
    assert pull(book, None, "--context") == 1
    note = read_note(output)
    assert note.frontmatter["contextStatus"] == "stale"
    assert "Workbook meaning." in note.body


def test_batch_ai_uses_same_note_format(setup, monkeypatch):
    config, book, output, calls = setup
    create_workbook(book.parent / "second.xlsx")
    source = SourceConfig("library", book.parent, ("*.xlsx",), output.parent)
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: replace(config, sources=(source,)))
    assert cli.main(["--json", "pull", "--source", "library", "--context"]) == 0
    notes = list(output.parent.glob("*.md"))
    assert len(notes) == 2 and len(calls) == 4
    assert all(read_note(note).frontmatter["contextStatus"] == "current" for note in notes)


def test_conflicting_changes_do_not_overwrite_either_side(setup):
    _, book, output, _ = setup
    assert pull(book, output) == 0
    output.write_text(
        output.read_text(encoding="utf-8").replace('title: "Example title"', 'title: "Note edit"'),
        encoding="utf-8",
    )
    create_workbook(book, title="Excel edit")
    before = book.read_bytes(), output.read_bytes()
    assert cli.main(["--json", "push", "--source", "library", "--note", str(output)]) == 2
    assert (book.read_bytes(), output.read_bytes()) == before


def test_application_store_uses_new_name_even_if_legacy_directory_exists(tmp_path, monkeypatch):
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path))
    assert paths.app_root() == tmp_path / ".tkn" / "excel_note"
    legacy = tmp_path / ".tkn" / "excel_catalog_pipeline"
    legacy.mkdir(parents=True)
    assert paths.app_root() == tmp_path / ".tkn" / "excel_note"
    assert not (tmp_path / ".tkn" / "excel_note").exists()


def test_old_generation_commands_are_not_available():
    for command in ("context",):
        with pytest.raises(SystemExit) as failure:
            cli.build_parser().parse_args([command])
        assert failure.value.code == 2


def add_second_sheet(book, *, hidden=False):
    with zipfile.ZipFile(book) as archive:
        state = ' state="hidden"' if hidden else ""
        workbook = archive.read("xl/workbook.xml").replace(
            b"</sheets>", f'<sheet name="Second" sheetId="2" r:id="rId3"{state}/></sheets>'.encode()
        )
        relations = archive.read("xl/_rels/workbook.xml.rels").replace(
            b"</Relationships>",
            b'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
        )
        second = archive.read("xl/worksheets/sheet1.xml")
    book.write_bytes(
        rewrite_package(
            book.read_bytes(),
            {
                "xl/workbook.xml": workbook,
                "xl/_rels/workbook.xml.rels": relations,
                "xl/worksheets/sheet2.xml": second,
            },
        )
    )


def test_only_changed_sheet_is_regenerated_and_overview_is_refreshed(setup):
    _, book, output, calls = setup
    add_second_sheet(book)
    assert pull(book, output, "--context") == 0
    original = context.existing_block(output.read_text(encoding="utf-8"), "2")
    assert len(calls) == 3
    change_cell(book)
    assert pull(book, None, "--context") == 0
    assert [(stage, evidence["sheet"]) for stage, evidence in calls[3:]] == [
        ("sheet", "Data"),
        ("workbook", "Workbook overview"),
    ]
    assert context.existing_block(output.read_text(encoding="utf-8"), "2") == original
    before = output.read_bytes()
    assert pull(book, None, "--context") == 0
    assert output.read_bytes() == before and len(calls) == 5


def test_hidden_sheet_is_omitted_until_explicitly_selected(setup):
    _, book, output, calls = setup
    add_second_sheet(book, hidden=True)
    assert pull(book, output, "--context") == 0
    note = read_note(output)
    assert note.frontmatter["contextStatus"] == "partial"
    assert note.frontmatter["contextOmittedSheets"] == ["Second"]
    assert len(calls) == 2
    assert pull(book, None, "--context", "--sheet", "Data", "--sheet", "Second") == 0
    note = read_note(output)
    assert note.frontmatter["contextStatus"] == "current"
    assert note.frontmatter["contextAnalyzedSheets"] == ["Data", "Second"]
    assert len(calls) == 4


def test_sheet_over_a_limit_is_skipped_and_the_rest_continue(setup, monkeypatch):
    _, book, output, calls = setup
    add_second_sheet(book)
    real_render = context.render_sheet

    def render(snapshot, evidence, images, config):
        if evidence["sheet"] == "Data":
            raise SheetSkipError("Rendering exceeds generation.limits.max_images; no AI was called")
        return real_render(snapshot, evidence, images, config)

    monkeypatch.setattr(context, "render_sheet", render)
    assert pull(book, output, "--context") == 0
    note = read_note(output)
    assert [(stage, evidence["sheet"]) for stage, evidence in calls] == [
        ("sheet", "Second"),
        ("workbook", "Workbook overview"),
    ]
    assert calls[1][1]["omittedSheets"] == ["Data"]
    assert note.frontmatter["contextStatus"] == "partial"
    assert note.frontmatter["contextOmittedSheets"] == ["Data"]
    assert "Workbook meaning." in note.body


def test_browsing_and_saving_a_workbook_does_not_regenerate_context(setup):
    _, book, output, calls = setup

    def save_view(view):
        with zipfile.ZipFile(book) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
        sheet = re.sub(r"<sheetViews>.*?</sheetViews>", "", sheet)
        sheet = sheet.replace("<sheetData>", f"<sheetViews>{view}</sheetViews><sheetData>", 1)
        book.write_bytes(
            rewrite_package(book.read_bytes(), {"xl/worksheets/sheet1.xml": sheet.encode()})
        )

    save_view('<sheetView workbookViewId="0"/>')
    assert pull(book, output, "--context") == 0
    assert len(calls) == 2
    save_view(
        '<sheetView tabSelected="1" zoomScale="70" workbookViewId="0">'
        '<selection activeCell="B1" sqref="B1"/></sheetView>'
    )
    assert pull(book, None, "--context") == 0
    assert len(calls) == 2
    assert read_note(output).frontmatter["contextStatus"] == "current"


def test_workbook_summary_is_skipped_when_every_sheet_is_skipped(setup, monkeypatch):
    _, book, output, calls = setup

    def render(*args, **kwargs):
        raise SheetSkipError("Selected worksheet has no visible cells or shapes to render")

    monkeypatch.setattr(context, "render_sheet", render)
    assert pull(book, output, "--context") == 0
    note = read_note(output)
    assert calls == []
    assert note.frontmatter["contextStatus"] == "not-generated"
    assert note.frontmatter["contextOmittedSheets"] == ["Data"]
    assert "context-workbook" not in note.body
    before = output.read_bytes()
    assert pull(book, None, "--context") == 0
    assert output.read_bytes() == before


def test_skipped_sheets_still_retire_removed_context_and_the_summary(setup, monkeypatch, capsys):
    _, book, output, calls = setup
    add_second_sheet(book)
    assert pull(book, output, "--context", "--sheet", "Second") == 0
    assert "context-2" in output.read_text(encoding="utf-8")
    create_workbook(book)

    def render(*args, **kwargs):
        raise SheetSkipError("Selected worksheet has no visible cells or shapes to render")

    monkeypatch.setattr(context, "render_sheet", render)
    capsys.readouterr()
    assert pull(book, None, "--context", "--dry-run") == 0
    planned = json.loads(capsys.readouterr().out)
    assert planned["results"][0]["status"] == "would-update"
    assert pull(book, None, "--context") == 0
    applied = json.loads(capsys.readouterr().out)
    assert applied["results"][0]["status"] == "updated" and applied["changed"] == 1
    note = read_note(output)
    assert "context-2" not in note.body and "context-workbook" not in note.body
    assert note.frontmatter["contextStatus"] == "not-generated"
    assert note.frontmatter["contextAnalyzedSheets"] == []
    assert note.frontmatter["contextOmittedSheets"] == ["Data"]
    assert [stage for stage, _ in calls] == ["sheet", "workbook"]


@pytest.mark.parametrize("edited", [False, True])
def test_removed_sheet_context_is_retired_but_manual_edits_are_protected(setup, edited):
    _, book, output, _ = setup
    add_second_sheet(book)
    assert pull(book, output, "--context") == 0
    if edited:
        text = output.read_text(encoding="utf-8")
        block = context.existing_block(text, "2")
        output.write_text(
            text.replace(block, block.replace("Sheet meaning.", "My reviewed meaning.")),
            encoding="utf-8",
        )
    create_workbook(book)
    before = output.read_bytes()
    assert pull(book, None, "--context") == (1 if edited else 0)
    if edited:
        assert output.read_bytes() == before
        assert pull(book, None, "--context", "--force") == 0
    note = read_note(output)
    assert "context-2" not in note.body
    assert note.frontmatter["contextStatus"] == "current"


@pytest.mark.parametrize("single", [False, True])
def test_copied_workbook_gets_its_own_note_and_leaves_the_original(setup, single):
    _, book, output, _ = setup
    create_workbook(book, workbook_id="same-id")
    assert pull(book, output) == 0
    before = output.read_bytes()
    other = create_workbook(book.parent / "copy.xlsx", workbook_id="same-id", title="Copy")
    options = ["copy.xlsx"] if single else []
    assert pull(other, None, *options) == 0
    assert output.read_bytes() == before
    copy_note = read_note(output.with_name("copy.xlsx.md"))
    assert copy_note.frontmatter["title"] == "Copy"
    assert copy_note.source_id == "library:copy.xlsx"
    assert copy_note.note_id != read_note(output).note_id
    state = json.loads(paths.state_path().read_text(encoding="utf-8"))
    assert state["entries"]["workbook:same-id"]["workbookPath"] == str(book.resolve())
    assert pull(other) == 0
    assert output.read_bytes() == before


def test_relative_sheet_listing_needs_no_note_or_state(setup, monkeypatch, capsys):
    _, book, _, calls = setup
    monkeypatch.chdir(book.parent.parent)
    unrelated = book.with_name(book.name + ".md")
    unrelated.write_text("An unrelated document.", encoding="utf-8")
    assert cli.main(["--json", "workbook", "list-sheets", "--workbook", "nested/book.xlsx"]) == 0
    result = json.loads(capsys.readouterr().out)
    assert result["sheets"][0]["name"] == "Data"
    assert not paths.app_root().exists() and not calls
    assert unrelated.read_text() == "An unrelated document."


def test_plain_pull_never_resolves_ai_connection(setup, monkeypatch):
    _, book, output, _ = setup

    def forbidden(*args, **kwargs):
        raise AssertionError("plain pull accessed the AI connection")

    monkeypatch.setattr(context, "resolve_profile", forbidden)
    assert pull(book, output) == 0


def test_separate_sheet_pulls_accumulate_context_and_use_workbook_order(setup):
    _, book, output, calls = setup
    add_second_sheet(book)
    before = book.read_bytes()
    assert pull(book, output, "--context", "--sheet", "Second") == 0
    second = context.existing_block(output.read_text(encoding="utf-8"), "2")
    assert pull(book, None, "--context", "--sheet", "Data") == 0
    note = read_note(output)
    assert note.frontmatter["contextAnalyzedSheets"] == ["Data", "Second"]
    assert note.frontmatter["contextOmittedSheets"] == []
    assert note.frontmatter["contextStatus"] == "current"
    assert [item["sheet"] for item in calls[-1][1]["notes"]] == ["Data", "Second"]
    assert context.existing_block(output.read_text(encoding="utf-8"), "2") == second
    headings = [line for line in note.body.splitlines() if line.startswith(("# ", "## ", "### "))]
    assert headings == [
        "# Example title",
        "## Workbook Map",
        "## ブック要約",
        "## シート",
        "### Data",
        "### Second",
    ]
    assert book.read_bytes() == before
    assert [stage for stage, _ in calls] == ["sheet", "workbook", "sheet", "workbook"]
    unchanged = output.read_bytes()
    assert pull(book, None, "--context", "--sheet", "Data") == 0
    assert output.read_bytes() == unchanged and len(calls) == 4
    assert pull(book) == 0
    assert "## シート" in read_note(output).body
    assert read_note(output).body.index("workbook-map") < read_note(output).body.index("context-2")


def test_unselected_changed_sheet_is_included_as_stale_without_regeneration(setup):
    _, book, output, calls = setup
    add_second_sheet(book)
    assert pull(book, output, "--context") == 0
    old = context.existing_block(output.read_text(encoding="utf-8"), "1")
    change_cell(book)
    assert pull(book, None, "--context", "--sheet", "Second") == 0
    note = read_note(output)
    assert note.frontmatter["contextStatus"] == "stale"
    assert note.frontmatter["contextStaleSheets"] == ["Data"]
    assert note.frontmatter["contextAnalyzedSheets"] == ["Data", "Second"]
    assert calls[-1][1]["notes"][0]["status"] == "stale"
    assert context.existing_block(output.read_text(encoding="utf-8"), "1") == old
    assert [stage for stage, _ in calls[3:]] == ["workbook"]
    assert pull(book, None, "--context", "--sheet", "Data") == 0
    assert read_note(output).frontmatter["contextStatus"] == "current"
    assert read_note(output).frontmatter["contextStaleSheets"] == []


def test_unselected_reviewed_context_is_kept_and_marked_unverified(setup):
    _, book, output, calls = setup
    add_second_sheet(book)
    assert pull(book, output, "--context") == 0
    text = output.read_text(encoding="utf-8")
    old = context.existing_block(text, "1")
    edited = old.replace("Sheet meaning.", "Reviewed statement.")
    output.write_text(
        text.replace(old, edited) + "\n## Personal\nKeep this exactly.\n", encoding="utf-8"
    )
    assert pull(book, None, "--context", "--sheet", "Second") == 0
    note = read_note(output)
    assert note.frontmatter["contextUnverifiedSheets"] == ["Data"]
    assert note.frontmatter["contextStatus"] == "unverified"
    assert "Reviewed statement." in calls[-1][1]["notes"][0]["markdown"]
    assert context.existing_block(output.read_text(encoding="utf-8"), "1") == edited
    assert "\n## Personal\nKeep this exactly.\n" in output.read_text(encoding="utf-8")
    assert [stage for stage, _ in calls[3:]] == ["workbook"]


def test_individual_profile_names_survive_later_sheet_pulls(setup):
    _, book, output, calls = setup
    add_second_sheet(book)
    assert pull(book, output, "--context", "--sheet", "Data", "--profile", "default-en") == 0
    assert pull(book, None, "--context", "--sheet", "Second", "--profile", "default-ja") == 0
    text = output.read_text(encoding="utf-8")
    assert "Profile: default-en" in context.existing_block(text, "1")
    assert "使用profile: default-ja" in context.existing_block(text, "2")
    assert [n["profile"] for n in calls[-1][1]["notes"]] == ["default-en", "default-ja"]
    assert read_note(output).frontmatter["contextProfiles"] == ["default-en", "default-ja"]
    assert pull(book) == 0
    assert read_note(output).frontmatter["contextProfiles"] == ["default-en", "default-ja"]
    assert pull(book, None, "--context", "--profile", "default-ja") == 0
    assert read_note(output).frontmatter["contextProfiles"] == ["default-ja"]


def test_an_older_property_order_alone_never_rewrites_a_note(setup, capsys):
    _, book, output, calls = setup
    assert pull(book, output, "--context") == 0
    text = output.read_bytes().decode("utf-8")
    newline = "\r\n" if "\r\n" in text else "\n"
    tags = "tags: []" + newline
    assert text.count(tags) == 1
    older = text.replace(tags, "").replace("created:", tags + "created:", 1)
    output.write_bytes(older.encode("utf-8"))
    for options in ((), ("--context",), ("--dry-run",), ("--context", "--dry-run")):
        capsys.readouterr()
        assert pull(book, None, *options) == 0
        assert json.loads(capsys.readouterr().out)["changed"] == 0
        assert output.read_bytes().decode("utf-8") == older
    assert len(calls) == 2
    # A real change writes the note in the current order.
    change_cell(book)
    assert pull(book) == 0
    keys = list(read_note(output).frontmatter)
    assert keys[:6] == ["type", "schemaVersion", "title", "description", "tags", "cover"]
    assert keys[-3:] == ["created", "updated", "noteId"]


def test_cached_context_backfills_profiles_without_regenerating(setup):
    _, book, output, calls = setup
    assert pull(book, output, "--context") == 0
    text = output.read_bytes()
    newline = b"\r\n" if b"\r\n" in text else b"\n"
    field = b"contextProfiles:" + newline + b"- default-ja" + newline
    assert field in text
    output.write_bytes(text.replace(field, b""))
    assert pull(book, None, "--context") == 0
    assert read_note(output).frontmatter["contextProfiles"] == ["default-ja"]
    assert len(calls) == 2


def test_failed_overview_records_new_sheet_and_retained_overview_profiles(setup, monkeypatch):
    _, book, output, _ = setup
    assert pull(book, output, "--context", "--profile", "default-en") == 0
    original_generate = context.generate_markdown

    def fail(*args, **kwargs):
        if kwargs.get("stage") == "workbook":
            raise RuntimeError("overview failed")
        return original_generate(*args, **kwargs)

    monkeypatch.setattr(context, "generate_markdown", fail)
    assert pull(book, None, "--context", "--profile", "default-ja") == 1
    note = read_note(output)
    assert note.frontmatter["contextStatus"] == "stale"
    assert note.frontmatter["contextProfiles"] == ["default-en", "default-ja"]


def test_invalid_profile_fails_before_note_or_state_writes(setup):
    _, book, output, calls = setup
    assert pull(book, output, "--context", "--profile", "missing-profile") == 1
    assert not output.exists() and not paths.state_path().exists() and not calls


def test_custom_templates_rerender_saved_output_without_ai(setup, monkeypatch, tmp_path):
    from tests.test_context_profiles import custom_profile

    config, book, output, calls = setup
    writing, folder = custom_profile(tmp_path)
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: replace(config, context=writing))
    assert pull(book, output, "--context") == 0
    assert "使用profile: custom" in read_note(output).body
    assert len(calls) == 2
    workbook_template = folder / "workbook-template.md"
    workbook_template.write_text(
        workbook_template.read_text(encoding="utf-8").replace("ブック要約", "全体要約"),
        encoding="utf-8",
    )
    assert pull(book, None, "--context") == 0
    assert len(calls) == 2
    assert "## 全体要約" in read_note(output).body
    sheet_template = folder / "template.md"
    sheet_template.write_text(
        sheet_template.read_text(encoding="utf-8").replace("シート要約", "シート概要"),
        encoding="utf-8",
    )
    before = output.read_bytes()
    assert pull(book, None, "--context", "--dry-run") == 0
    assert output.read_bytes() == before and len(calls) == 2
    assert pull(book, None, "--context") == 0
    # Re-rendered sheets keep their saved output, so the workbook summary stays cached too.
    assert len(calls) == 2
    body = read_note(output).body
    assert "#### シート概要" in body and "## 全体要約" in body
    assert "Sheet meaning." in body and "Workbook meaning." in body
    prompt = folder / "prompt.md"
    prompt.write_text(prompt.read_text(encoding="utf-8") + "\nBe brief.\n", encoding="utf-8")
    assert pull(book, None, "--context") == 0
    assert [stage for stage, _ in calls[2:]] == ["sheet", "workbook"]


def test_plain_refresh_keeps_reviewed_context_and_updates_sheet_local_text(setup):
    _, book, output, calls = setup
    add_second_sheet(book)
    assert pull(book, output, "--context", "--sheet", "Second") == 0
    text = output.read_text(encoding="utf-8")
    assert text.count("### Data") == text.count("### Second") == 1
    assert text.count("#### Extracted Text") == 2
    old = context.existing_block(text, "2")
    reviewed = old.replace("Sheet meaning.", "Reviewed meaning.")
    output.write_text(text.replace(old, reviewed) + "\nUser annotation.\n", encoding="utf-8")
    count = len(calls)
    change_cell(book)
    assert pull(book) == 0
    updated = output.read_text(encoding="utf-8")
    assert context.existing_block(updated, "2") == reviewed
    assert "B1: 43" in updated and "User annotation." in updated
    assert len(calls) == count
    assert updated.count("### Data") == updated.count("### Second") == 1
    assert updated.index("### Data") < updated.index("B1: 43") < updated.index("### Second")
    assert pull(book, None, "--context", "--sheet", "Second") == 1
    assert output.read_text(encoding="utf-8") == updated


def test_each_edit_of_an_unselected_sheet_refreshes_the_workbook_summary(setup):
    _, book, output, calls = setup
    add_second_sheet(book)
    assert pull(book, output, "--context") == 0

    def stages():
        return [stage for stage, _ in calls]

    assert stages() == ["sheet", "sheet", "workbook"]
    for edit in ("First review.", "Second review."):
        text = output.read_text(encoding="utf-8")
        block = context.existing_block(text, "2")
        changed = re.sub(r"Sheet meaning\.|First review\.", edit, block, count=1)
        output.write_text(text.replace(block, changed), encoding="utf-8")
        assert pull(book, None, "--context", "--sheet", "Data") == 0
        overview = [item for _, item in calls if item.get("sheet") == "Workbook overview"][-1]
        assert edit in json.dumps(overview, ensure_ascii=False)
    assert stages() == ["sheet", "sheet", "workbook", "workbook", "workbook"]


def test_renaming_an_unselected_sheet_refreshes_the_workbook_summary(setup):
    _, book, output, calls = setup
    add_second_sheet(book)
    assert pull(book, output, "--context") == 0
    text = output.read_text(encoding="utf-8")
    block = context.existing_block(text, "2")
    output.write_text(text.replace(block, block.replace("Sheet meaning.", "Edited.")), encoding="utf-8")
    assert pull(book, None, "--context", "--sheet", "Data") == 0
    count = len(calls)
    book.write_bytes(
        rewrite_package(
            book.read_bytes(),
            {
                "xl/workbook.xml": zipfile.ZipFile(book)
                .read("xl/workbook.xml")
                .replace(b'name="Second"', b'name="Renamed"')
            },
        )
    )
    assert pull(book, None, "--context", "--sheet", "Data") == 0
    assert [stage for stage, _ in calls[count:]] == ["workbook"]
    assert "Renamed" in json.dumps(calls[-1][1], ensure_ascii=False)


@pytest.mark.parametrize("dry_run", [False, True])
def test_pull_selected_workbook_and_sheet_only(setup, capsys, dry_run):
    config, book, output, calls = setup
    other = create_workbook(book.parent / "other.xlsx")
    add_second_sheet(book)
    before = book.read_bytes()
    other_before = other.read_bytes()

    assert cli.main(
        ["--json", *(["pull", "--source", "library", book.name, "--sheet", "Data", "--context"]
        + (["--dry-run"] if dry_run else []))]
    ) == 0
    result = json.loads(capsys.readouterr().out)
    assert result["statusCounts"] == {"would-create" if dry_run else "created": 1}
    assert book.read_bytes() == before and other.read_bytes() == other_before
    assert not (output.parent / "other.xlsx.md").exists()
    if dry_run:
        assert not calls and not output.exists() and not paths.app_root().exists()
        assert result["usage"]["calls"] == 0
    else:
        note = read_note(output)
        assert note.frontmatter["contextAnalyzedSheets"] == ["Data"]
        assert note.frontmatter["contextStatus"] == "partial"
        assert [stage for stage, _ in calls] == ["sheet", "workbook"]
        assert note.frontmatter["sourceRoot"] == config.sources[0].id


def test_context_pull_log_summary_keeps_pull_label(setup, capsys):
    _, book, _, _ = setup
    assert pull(book, None, "--context") == 0
    err = capsys.readouterr().err
    assert "AI pull: result=success" in err and "AI export:" not in err
