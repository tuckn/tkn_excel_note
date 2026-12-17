"""Workbook-level overviews use synthetic books and never start Excel or a provider."""

from __future__ import annotations

import json
import shutil
import sys
import zipfile
from dataclasses import replace
from pathlib import Path

import pytest
from tkn_genai_bridge import CliSettings, Profile
from tkn_genai_bridge.providers import cli as bridge_cli

from excel_catalog_pipeline import cli, context_provider, overview, paths
from excel_catalog_pipeline.adapters.markdown import read_note
from excel_catalog_pipeline.adapters.sheet_text import SheetText, TableBlock, TableRow
from excel_catalog_pipeline.context_source import sheet_list
from excel_catalog_pipeline.models import (
    AppConfig,
    ContextConfig,
    SheetInventory,
    SyncConfig,
    WorkbookInfo,
)
from excel_catalog_pipeline.overview_input import build_input, image_candidates
from excel_catalog_pipeline.overview_render import RenderedOverviews
from tests.test_context import rewrite_package
from tests.test_export_reuse import two_sheets

ANSWER = {
    "purpose": "Review\nrevisions.",
    "summary": "Use this example for review.",
    "sheets": [{"name": "Notes", "role": "Changes"}, {"name": "Wrong", "role": "Invented"}],
    "related_documents": [
        {"name": "example.pdf", "where": "Notes!A1"},
        {"name": "EXAMPLE.PDF", "where": "Notes!A2"},
        {"name": "Invented.docx", "where": "Data!F1"},
    ],
    "version_clues": [{"clue": "v2", "where": "Notes!B2"}],
    "uncertainties": [],
}


def diagram_book(path, note):
    book = two_sheets(path, note)
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    drawing_ns = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    drawing_text_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    changes = {}
    with zipfile.ZipFile(book) as archive:
        for i in (1, 2):
            part = f"xl/worksheets/sheet{i}.xml"
            changes[part] = archive.read(part).replace(
                b"</worksheet>", f'<drawing xmlns:r="{rel}" r:id="draw"/></worksheet>'.encode()
            )
            changes[f"xl/worksheets/_rels/sheet{i}.xml.rels"] = (
                f'<Relationships><Relationship Id="draw" Type="{rel}/drawing" '
                f'Target="../drawings/drawing{i}.xml"/></Relationships>'
            ).encode()
            changes[f"xl/drawings/drawing{i}.xml"] = (
                f'<wsDr xmlns="{drawing_ns}" xmlns:a="{drawing_text_ns}"><twoCellAnchor>'
                '<sp><nvSpPr><cNvPr id="1" name="Check"/></nvSpPr>'
                "<txBody><a:p><a:r><a:t>Over limit?</a:t></a:r></a:p></txBody></sp>"
                '<sp><nvSpPr><cNvPr id="2" name="Hold"/></nvSpPr></sp>'
                '<cxnSp><nvCxnSpPr><cNvCxnSpPr><a:stCxn id="1"/><a:endCxn id="2"/>'
                '</cNvCxnSpPr></nvCxnSpPr><spPr><a:ln><a:tailEnd type="triangle"/></a:ln></spPr>'
                "</cxnSp></twoCellAnchor></wsDr>"
            ).encode()
    book.write_bytes(rewrite_package(book.read_bytes(), changes))
    return book


@pytest.fixture
def scenario(tmp_path, monkeypatch):
    book = diagram_book(tmp_path / "books" / "example.xlsx", "See Ｅxample.PDF")
    config = AppConfig(
        "2.0.0",
        (),
        SyncConfig(),
        genai_profiles={
            "codex-default": Profile(
                model="example-model", cli=CliSettings(executable=sys.executable)
            )
        },
    )
    settings = [config]
    monkeypatch.setattr(cli, "load_config", lambda **kwargs: settings[0])
    monkeypatch.setattr(paths, "app_root", lambda: tmp_path / "app")
    renders, requests = [], []

    def render(data, extension, candidates, folder, config):
        renders.append(candidates)
        images = {}
        for index, (name, _) in enumerate(candidates):
            path = folder / f"{index}.png"
            path.write_bytes(b"\x89PNG\r\n\x1a\n" + name.encode())
            images[name] = path
        return RenderedOverviews(images)

    def run(command, prompt, *args, **kwargs):
        evidence = json.loads(prompt.split("SOURCE EVIDENCE (JSON):\n", 1)[1])
        images = [
            Path(command[i + 1]).read_bytes()[8:].decode()
            for i, arg in enumerate(command)
            if arg == "--image"
        ]
        assert evidence["imageSheets"] == images
        requests.append(evidence)
        Path(command[command.index("--output-last-message") + 1]).write_text(
            json.dumps(ANSWER), encoding="utf-8"
        )
        return '{"type":"turn.completed","usage":{"input_tokens":30,"output_tokens":12}}'

    monkeypatch.setattr(overview, "render_overviews", render)
    monkeypatch.setattr(bridge_cli, "run_process", run)
    monkeypatch.setattr(context_provider, "_sleep", lambda _: None)
    return book, requests, renders, settings


def run(capsys, book, *options, mode="overview"):
    capsys.readouterr()
    args = ["--mode", mode] if mode else []
    code = cli.main(["--json", "export", str(book), *args, *map(str, options)])
    captured = capsys.readouterr()
    return code, json.loads(captured.out), captured.err


@pytest.mark.parametrize(
    ("mode", "opts"),
    [
        ("text", ["--context"]),
        ("overview", ["--context"]),
        ("overview", ["--sheet", "Data"]),
        ("text", ["--sheet", "Data"]),
        ("text", ["--reference", "example"]),
    ],
)
def test_mode_conflicts(scenario, capsys, mode, opts):
    assert run(capsys, scenario[0], *opts, mode=mode)[0] == 3
    assert not scenario[1] and not scenario[2]


@pytest.mark.parametrize("layout", ["single", "split"])
def test_overview_layout_and_cache(scenario, capsys, layout, tmp_path):
    book, requests, renders, _ = scenario
    original = book.read_bytes()
    code, result, log = run(capsys, book, "--layout", layout)
    assert code == 0, result
    note = read_note(book.with_suffix(".xlsx.md"))
    assert note.frontmatter["schemaVersion"] == "3.0"
    assert note.frontmatter["contextStatus"] == "not-generated"
    assert note.frontmatter["generationMethod"] == "overview"
    assert note.frontmatter["overviewPurpose"] == "Review revisions."
    assert note.frontmatter["overviewProfile"] == "default-ja"
    assert note.frontmatter["overviewGeneratedAt"]
    assert (
        note.body.index("Overview only:")
        < note.body.index("## 概要")
        < note.body.index("## Workbook Map")
    )
    assert "| Data | （説明なし） |" in note.body and "| Notes | Changes |" in note.body
    assert "Wrong" not in note.body and "Invented" not in note.body
    assert note.body.count("- example.pdf") == 1 and "### 不確実な点" not in note.body
    assert "profile: default-ja;" in note.body
    assert "No AI descriptions:" not in note.body
    stats = result["results"][0]["overview"]
    assert stats["images"] == 2 and not stats["textOnly"]
    assert stats["inputChars"] == len(
        json.dumps(requests[0], ensure_ascii=False, separators=(",", ":"))
    )
    assert stats["droppedDocuments"] == 1
    assert stats["aiCalls"] == result["usage"]["calls"] == 1
    assert result["usage"]["inputTokens"] == 30 and "indexPath" not in result
    assert "AI overview: result=success | reused=0 | generated=1" in log
    assert len(requests) == len(renders) == 1 and requests[0]["imageSheets"] == ["Data", "Notes"]
    assert book.read_bytes() == original and not list(book.parent.rglob("*.png"))
    assert len(list((paths.state_root() / "export" / "usage").glob("*.json"))) == 1
    for extra, expected in [(["--dry-run"], "would-reuse"), ([], "cached")]:
        code, result, _ = run(capsys, book, "--force", "--layout", layout, *extra)
        assert code == 0 and result["results"][0]["overview"]["status"] == expected
        assert result["usage"]["calls"] == 0 and len(renders) == len(requests) == 1
    if layout == "split":
        sheets = book.with_suffix(".xlsx.d") / "sheets"
        assert len(list(sheets.glob("*.md"))) == 2
        assert all("## 概要" not in p.read_text("utf-8") for p in sheets.glob("*.md"))


def test_overview_excludes_hidden_sheet_from_ai_input(scenario, capsys):
    book, requests, renders, _ = scenario
    with zipfile.ZipFile(book) as archive:
        workbook = archive.read("xl/workbook.xml").replace(
            b'<sheet name="Notes" sheetId="2" r:id="rId3"/>',
            b'<sheet name="Notes" sheetId="2" r:id="rId3" state="hidden"/>',
        )
        hidden_sheet = archive.read("xl/worksheets/sheet2.xml").replace(
            b"See", b"Hidden-only sentinel"
        )
    book.write_bytes(
        rewrite_package(
            book.read_bytes(),
            {
                "xl/workbook.xml": workbook,
                "xl/worksheets/sheet2.xml": hidden_sheet,
            },
        )
    )

    code, result, _ = run(capsys, book)
    assert code == 0, result
    evidence = requests[0]
    assert evidence["sheetCount"] == 1
    assert [sheet["name"] for sheet in evidence["sheets"]] == ["Data"]
    assert "Hidden-only sentinel" not in json.dumps(evidence, ensure_ascii=False)
    assert [name for name, _ in renders[0]] == ["Data"]
    note = read_note(book.with_suffix(".xlsx.md"))
    assert "Hidden-only sentinel" not in note.body
    assert "| Notes | 2 | hidden |" in note.body


def test_cache_controls_and_changed_inputs(scenario, capsys, tmp_path):
    book, requests, _, settings = scenario
    folder = tmp_path / "cache"

    def generate(*opts):
        code, result, _ = run(capsys, book, "--force", *opts)
        assert code == 0, result
        return result["results"][0]["overview"]["status"]

    assert generate("--no-cache") == "written" and not (paths.cache_root() / "export").exists()
    assert generate("--cache-dir", folder) == "written"
    assert generate("--cache-dir", folder) == "cached"
    assert generate("--cache-dir", folder, "--regenerate") == "written"
    assert generate("--cache-dir", folder, "--reference", "Example reference") == "written"
    assert generate("--cache-dir", folder, "--profile", "default-en") == "written"
    settings[0] = replace(
        settings[0],
        genai_profiles={
            "codex-default": Profile(
                model="another-model", cli=CliSettings(executable=sys.executable)
            )
        },
    )
    assert generate("--cache-dir", folder) == "written"
    two_sheets(book, "A new value")
    assert generate("--cache-dir", folder) == "written"
    assert len(requests) == 7


def test_template_rerenders_without_provider(scenario, capsys, tmp_path):
    book, requests, renders, settings = scenario
    settings[0] = replace(settings[0], context=ContextConfig(profile_dirs=(str(tmp_path),)))
    profile = tmp_path / "example-profile"
    shutil.copytree(Path(overview.__file__).parent / "context_profiles" / "default-ja", profile)
    args = ("--profile", profile.name, "--force")
    assert run(capsys, book, *args)[0] == 0
    template = profile / "overview-template.md"
    template.write_text(template.read_text("utf-8").replace("**目的**", "**用途**"), "utf-8")
    assert run(capsys, book, *args)[1]["results"][0]["overview"]["status"] == "cached"
    assert "**用途**: Review revisions." in read_note(book.with_suffix(".xlsx.md")).body
    assert len(requests) == len(renders) == 1
    prompt = profile / "overview-prompt.md"
    prompt.write_text(prompt.read_text("utf-8") + "\nMore detail.\n", "utf-8")
    assert run(capsys, book, *args)[1]["results"][0]["overview"]["status"] == "written"
    prompt.unlink()
    assert run(capsys, book, *args)[0] == 3
    assert run(capsys, book, "--force", mode="text")[0] == 0
    assert run(capsys, book, *args, "--dry-run", mode="full")[0] == 0


def test_image_failure_is_cached_separately(scenario, capsys, monkeypatch):
    book, requests, _, _ = scenario
    called = []
    original = overview.render_overviews

    def unavailable(*args):
        called.append(True)
        raise TimeoutError("Synthetic timeout")

    monkeypatch.setattr(overview, "render_overviews", unavailable)
    for expected in ["written", "cached"]:
        code, result, log = run(capsys, book, "--force")
        assert code == 0 and "Synthetic timeout" in log
        stats = result["results"][0]["overview"]
        assert stats["status"] == expected and stats["textOnly"] and stats["images"] == 0
    assert len(called) == 2 and len(requests) == 1
    assert (
        run(capsys, book, "--force", "--dry-run")[1]["results"][0]["overview"]["status"]
        == "would-generate"
    )
    monkeypatch.setattr(overview, "render_overviews", original)
    assert run(capsys, book, "--force")[1]["results"][0]["overview"]["status"] == "written"
    assert len(requests) == 2


def test_folder_keeps_full_note_and_lists_failures(scenario, capsys, tmp_path):
    book, requests, renders, _ = scenario
    other = two_sheets(book.parent / "sub" / "example #2.xlsx")
    out = tmp_path / "notes"
    kept = out / "sub" / (other.name + ".md")
    kept.parent.mkdir(parents=True)
    earlier = (
        "---\ntype: ExcelExport\ngenerationMethod: context\nextractedSheets: [Data, Notes]\n"
        f"sourceFullPath: '{other.resolve()}'\n"
        "---\n# Sample\n\n## Workbook Map\n\nMap\n\n## Workbook summary\n\nFirst sentence. Second sentence.\n"
    )
    kept.write_bytes(earlier.encode())
    (book.parent / "broken.xlsx").write_bytes(b"not a workbook")
    args = ("--output-dir", out, "--force")
    index = out / "excel-overview.md"
    code, result, _ = run(capsys, book.parent, *args, "--dry-run")
    assert code == 1 and result["indexStatus"] == "would-write"
    assert not index.exists() and not requests and not renders
    code, result, _ = run(capsys, book.parent, *args)
    assert code == 1 and result["errors"] == 1 and result["kept"] == 1 and result["exported"] == 1
    assert result["indexStatus"] == "written" and result["indexPath"] == str(index)
    note = read_note(index)
    assert note.frontmatter["type"] == "ExcelExportIndex" and note.frontmatter["workbooks"] == 3
    assert note.frontmatter["schemaVersion"] == "1.0"
    assert note.body.splitlines()[-1] == "<!-- excel-catalog:end workbook-index -->"
    rows = note.body.splitlines()[-4:-1]
    assert "broken.xlsx" in rows[0] and "export-error" in rows[0]
    assert "Review revisions." in rows[1] and "exported" in rows[1]
    assert "(<sub/example %232.xlsx.md>) | 2 | First sentence." in rows[2] and "kept" in rows[2]
    assert kept.read_bytes() == earlier.encode() and len(requests) == 1
    assert run(capsys, other, "--output", kept)[0] == 1
    # What the reader added to the index stays; only the table is renewed.
    written = index.read_text(encoding="utf-8")
    index.write_text(
        written.replace("---\n\n#", "reviewed: true\n---\n\nRead first: example.\n\n#", 1)
        + "\nMy notes.\n",
        encoding="utf-8",
        newline="\n",
    )
    code, result, _ = run(capsys, book.parent, *args)
    assert code == 1 and result["indexStatus"] == "written"
    renewed = read_note(index)
    assert renewed.frontmatter["reviewed"] is True and renewed.frontmatter["workbooks"] == 3
    assert "Read first: example." in renewed.body and renewed.body.endswith("\nMy notes.\n")
    # The workbook that failed has no note of its own, so its row is not a link.
    assert renewed.body.count("| [") == 2 and "| broken.xlsx |" in renewed.body
    # The descriptions of another workbook are neither kept as this one's nor replaced.
    foreign = earlier.replace(str(other.resolve()), str(other.resolve()) + ".other")
    kept.write_bytes(foreign.encode())
    code, result, _ = run(capsys, book.parent, *args)
    assert result["kept"] == 0 and result["errors"] == 2 and kept.read_bytes() == foreign.encode()
    assert "another workbook" in result["results"][-1]["message"]
    kept.write_bytes(earlier.encode())
    index.write_bytes(b"# Personal index")
    code, result, _ = run(capsys, book.parent, *args)
    assert code == 1 and result["indexStatus"] == "error" and result["exported"] == 1
    assert index.read_bytes() == b"# Personal index"


def test_bounded_evidence_and_reference_checks(tmp_path):
    book = two_sheets(tmp_path / "data.xlsx")
    sheets = sheet_list(book.read_bytes())
    inv = {
        "1": SheetInventory(populated_cells=30, shapes=0, images=0, charts=0),
        "2": SheetInventory(populated_cells=1, shapes=3, images=1, charts=1),
    }
    info = WorkbookInfo(
        book,
        book.name,
        "test",
        ".xlsx",
        0,
        "",
        sheet_inventory=inv,
        core={"creator": "Example Author", "lastModifiedBy": "Example Editor"},
    )
    data = [TableRow(n, [f"file{n}.pdf"], [f"file{n}.pdf"], [None]) for n in range(2, 13)]
    table = TableBlock("History", "A1:A12", [("A", "Version")], ["Version"], data)
    texts = {"Data": SheetText([table]), "Notes": SheetText(["B2: old"], ["Figure"], ["Comment"])}
    evidence = build_input(info, sheets, texts, [], None)
    summary = evidence.evidence["sheets"][0]["text"]
    assert "11 rows" in summary and "3 rows omitted" in summary and "A: Version" in summary
    for n in (2, 3, 4, 5, 6, 10, 11, 12):
        assert f"file{n}.pdf" in summary
    assert evidence.truncated == [] and not evidence.evidence["sheets"][0]["truncated"]
    assert "file7.pdf" not in summary
    assert "Figure" in str(evidence.evidence) and "Comment" in str(evidence.evidence)
    assert "Example Editor" not in str(evidence.evidence) and "Example Author" not in str(
        evidence.evidence
    )
    assert image_candidates(info, sheets, 1)[0][0] == "Notes"
    for text in texts.values():
        text.lines = ["A1: " + 'x"y' * 5000]
    assert len(build_input(info, sheets, texts, [], None).evidence["sheets"][0]["text"]) == 4000
    bounded = build_input(info, sheets, texts, [], 2700)
    assert bounded == build_input(info, sheets, texts, [], 2700)
    assert bounded.truncated == ["Data", "Notes"] and bounded.chars <= 2700
    lengths = [len(row["text"]) for row in bounded.evidence["sheets"]]
    assert min(lengths) >= 500 and max(lengths) - min(lengths) <= 1

    texts = {"Data": SheetText(connectors=["Connector: Left → Right"] * 400), "Notes": SheetText()}
    edges = build_input(info, sheets, texts, [], None)
    assert edges.truncated == ["Data"]
    assert len(edges.evidence["sheets"][0]["text"]) == 4000
    assert edges.evidence["sheets"][0]["text"].startswith("Connector: Left → Right")


def test_hidden_sheet_and_no_related_documents(scenario, capsys):
    book, requests, _, _ = scenario
    with zipfile.ZipFile(book) as archive:
        xml = archive.read("xl/workbook.xml").replace(
            b'name="Notes"', b'name="Notes" state="hidden"'
        )
    diagram_book(book, "No references")
    book.write_bytes(rewrite_package(book.read_bytes(), {"xl/workbook.xml": xml}))
    assert run(capsys, book)[0] == 0
    note = read_note(book.with_suffix(".xlsx.md"))
    assert "Notes（非表示）" in note.body and requests[0]["imageSheets"] == ["Data"]
    assert "本文に、ほかの資料の名前は見つかりませんでした。" in note.body


def test_index_link_refusal_and_dry_run(scenario, tmp_path, capsys):
    book, requests, renders, _ = scenario
    foreign = tmp_path / "other.md"
    foreign.write_text("private draft", encoding="utf-8")
    try:
        (book.parent / "excel-overview.md").symlink_to(foreign)
    except OSError:
        pytest.skip("Creating symbolic links is unavailable")
    code, result, _ = run(capsys, book.parent, "--dry-run")
    assert code == 1 and result["indexStatus"] == "error"
    assert not requests and not renders and foreign.read_text("utf-8") == "private draft"


def test_full_can_replace_overview_and_text_has_no_overview_fields(scenario, capsys, monkeypatch):
    from excel_catalog_pipeline import context
    from excel_catalog_pipeline.context_profiles import load_context_profile, render_context

    book, _, _, _ = scenario
    assert run(capsys, book)[0] == 0

    def generate(
        config, evidence, images, usage, logger, *, stage="sheet", on_output, on_usage, **kwargs
    ):
        answer = {"summary": "Full description.", "uncertainties": []}
        if stage == "sheet":
            answer.update(conclusion=None, key_points=[], sections=[])
        on_usage({"inputTokens": 4, "outputTokens": 3})
        on_output(answer)
        return render_context(load_context_profile(config, stage=stage), answer)

    def render(snapshot, evidence, output, config):
        output.mkdir(parents=True)
        (output / "001.png").write_bytes(b"synthetic image")
        return [{"image": "001.png", "range": "$A$1", "overview": False}]

    monkeypatch.setattr(context, "generate_markdown", generate)
    monkeypatch.setattr(context, "render_sheet", render)
    for mode in ("full", None):
        code, result, _ = run(capsys, book, "--force", mode=mode)
        assert code == 0, result
        note = read_note(book.with_suffix(".xlsx.md"))
        assert note.frontmatter["generationMethod"] == ("context" if mode else "text")
        assert not any(key.startswith("overview") for key in note.frontmatter)
        assert "## 概要" not in note.body and "Overview only:" not in note.body


def test_overview_retries_and_counts_invalid_answers(scenario, capsys, monkeypatch):
    book, _, _, _ = scenario
    answers = iter([{}, {**ANSWER, "summary": "![bad](file:///bad.png)"}, ANSWER])

    def run_process(command, *args, **kwargs):
        Path(command[command.index("--output-last-message") + 1]).write_text(
            json.dumps(next(answers))
        )
        return '{"type":"turn.completed","usage":{"input_tokens":10,"output_tokens":3}}'

    monkeypatch.setattr(bridge_cli, "run_process", run_process)
    code, result, _ = run(capsys, book, "--no-cache")
    assert code == 0, result
    assert result["usage"]["calls"] == result["results"][0]["overview"]["aiCalls"] == 3
    assert result["usage"]["inputTokens"] == 30
    journals = list((paths.state_root() / "export" / "usage").glob("*.json"))
    assert sorted(json.loads(p.read_text())["status"] for p in journals) == [
        "failed",
        "failed",
        "success",
    ]


def test_cache_handles_an_actually_blank_sheet(scenario, capsys, monkeypatch):
    book, requests, renders, _ = scenario
    original = overview.render_overviews
    monkeypatch.setattr(
        overview,
        "render_overviews",
        lambda *args: RenderedOverviews({"Data": original(*args).images["Data"]}),
    )
    assert run(capsys, book)[0] == 0
    assert requests[0]["imageSheets"] == ["Data"]
    for options, expected in [(["--dry-run"], "would-reuse"), ([], "cached")]:
        code, result, _ = run(capsys, book, "--force", *options)
        assert code == 0 and result["results"][0]["overview"]["status"] == expected
    assert len(requests) == len(renders) == 1


def test_oversize_book_never_starts_excel(scenario, capsys):
    book, requests, renders, settings = scenario
    settings[0] = replace(settings[0], context=ContextConfig(max_workbook_mb=1))
    with zipfile.ZipFile(book, "a") as archive:
        archive.writestr("customXml/example.xml", b"<item>" + b"x" * 1024**2 + b"</item>")
    code, result, log = run(capsys, book, "--no-cache")
    assert code == 0 and "max_workbook_mb" in log and not renders
    assert result["results"][0]["overview"]["textOnly"] and len(requests) == 1


def test_one_excel_session_and_deadline_for_all_sheets(tmp_path, monkeypatch):
    from contextlib import contextmanager
    from types import SimpleNamespace

    from PIL import Image, ImageDraw

    from excel_catalog_pipeline import overview_render

    pytest.importorskip("pypdfium2")
    book = two_sheets(tmp_path / "example.xlsx")
    original = book.read_bytes()
    sessions, limits, prints = [], [], []

    class Worksheet:
        def __init__(self, name):
            self.name = name
            self.PageSetup = SimpleNamespace()
            self.UsedRange = SimpleNamespace(
                Width=100,
                Height=50,
                Address="A1:B2",
                Row=1,
                Column=1,
                Rows=SimpleNamespace(Count=2),
                Columns=SimpleNamespace(Count=2),
            )
            self.Shapes = SimpleNamespace(Count=0)
            self.Cells = SimpleNamespace(Item=lambda row, column: (row, column))

        def Range(self, first, last=None):
            # The area starts at the content and ends where the used range ends.
            assert last in (None, (2, 2))
            return self.UsedRange

        def Select(self, *, Replace):
            assert Replace

        def ResetAllPageBreaks(self):
            pass

        def ExportAsFixedFormat(self, **options):
            if self.name == "Broken":
                raise OSError("Synthetic sheet failure")
            assert self.PageSetup.FitToPagesWide == self.PageSetup.FitToPagesTall == 1
            assert self.PageSetup.PrintArea == "A1:B2"
            with Image.new("RGB", (1500, 900), "white") as page:
                ImageDraw.Draw(page).rectangle((30, 50, 500, 400), fill="green")
                page.save(options["Filename"], format="PDF")
            prints.append(self.name)

    @contextmanager
    def session(snapshot):
        sessions.append(snapshot)
        assert snapshot != book and snapshot.read_bytes() != original
        yield SimpleNamespace(Worksheets=Worksheet)

    def supervise(function, args, seconds):
        limits.append(seconds)
        return function(*args)

    monkeypatch.setattr(overview_render, "workbook_snapshot", session)
    monkeypatch.setattr(overview_render, "run_with_time_limit", supervise)
    rendered = overview_render.render_overviews(
        original,
        ".xlsx",
        [("Data", "A1"), ("Broken", "B1"), ("Empty", ""), ("Notes", "A1")],
        tmp_path,
        ContextConfig(max_render_seconds=45),
    )
    images = rendered.images
    assert rendered.warnings["Broken"] == "Synthetic sheet failure"
    assert "Empty" in rendered.warnings
    assert list(images) == prints == ["Data", "Notes"] and len(sessions) == 1 and limits == [45]
    for path in images.values():
        with Image.open(path) as picture:
            assert 1199 <= max(picture.size) <= 1201
    assert book.read_bytes() == original


def test_references_use_original_cell_text_even_when_omitted(scenario, capsys, monkeypatch):
    book, requests, _, _ = scenario
    two_sheets(book, "x" * 5000 + " Example　Ｐｌａｎ.pdf")
    monkeypatch.setitem(
        ANSWER,
        "related_documents",
        [
            {"name": "Example Plan.PDF", "where": "Notes!A1"},
            {"name": book.name, "where": "Data!A1"},
        ],
    )
    code, result, _ = run(capsys, book)
    assert code == 0 and "Plan" not in str(requests[0]["sheets"])
    assert result["results"][0]["overview"]["truncatedSheets"] == ["Notes"]
    note = read_note(book.with_suffix(".xlsx.md"))
    assert (
        "- Example Plan.PDF（Notes!A1）" in note.body
        and result["results"][0]["overview"]["droppedDocuments"] == 1
    )


def test_index_path_length_failure_is_independent_of_the_notes(scenario, capsys, monkeypatch):
    from excel_catalog_pipeline import export

    book, _, _, _ = scenario
    length = export.windows_length
    monkeypatch.setattr(export, "long_paths_refused", lambda: True)
    monkeypatch.setattr(
        export, "windows_length", lambda p: 999 if p.name == "excel-overview.md" else length(p)
    )
    code, result, log = run(capsys, book.parent)
    assert code == 1 and result["exported"] == 1 and result["indexStatus"] == "error"
    assert "999 characters" in log and not (book.parent / "excel-overview.md").exists()


def test_readonly_preview_and_thirty_day_expiry(scenario, capsys):
    import os
    import time

    from excel_catalog_pipeline.description_cache import BOOK_BRIEFS, ENTRY, default_root

    book, requests, renders, _ = scenario
    assert run(capsys, book)[0] == 0
    entry = next((default_root() / BOOK_BRIEFS).glob("*/" + ENTRY))
    for age, status in [(10, "would-reuse"), (32, "would-generate")]:
        old = int(time.time() - age * 86400)
        os.utime(entry, (old, old))
        code, result, _ = run(capsys, book, "--force", "--dry-run")
        assert code == 0 and result["results"][0]["overview"]["status"] == status
        assert entry.stat().st_mtime == old
    assert len(requests) == len(renders) == 1
    assert run(capsys, book, "--force")[1]["results"][0]["overview"]["status"] == "written"
    assert len(requests) == len(renders) == 2


def test_overview_cache_io_failure_keeps_the_note(scenario, capsys, tmp_path):
    book, requests, _, _ = scenario
    blocked = tmp_path / "blocked"
    blocked.write_bytes(b"existing file")
    code, result, log = run(capsys, book, "--cache-dir", blocked)
    assert code == 0 and result["exported"] == len(requests) == 1
    assert "Could not save" in log and blocked.read_bytes() == b"existing file"


def test_only_visible_diagram_sheets_are_ranked_by_workbook_map_counts(tmp_path):
    counts = [
        SheetInventory(populated_cells=4058, shapes=0, images=0, charts=0),
        SheetInventory(populated_cells=0, shapes=4, images=0, charts=0),
        SheetInventory(images=0, charts=1),
        SheetInventory(images=4),
        SheetInventory(charts=100),
        SheetInventory(shapes=50),
        SheetInventory(),
    ]
    sheets = [
        {
            "id": str(i),
            "name": f"S{i}",
            "state": "hidden" if i == 4 else "visible",
            "part": f"xl/{'chartsheets' if i == 5 else 'worksheets'}/sheet{i}.xml",
        }
        for i in range(len(counts))
    ]
    info = WorkbookInfo(
        tmp_path / "example.xlsx",
        "example.xlsx",
        "test",
        ".xlsx",
        0,
        "",
        sheet_inventory={str(i): inv for i, inv in enumerate(counts)},
    )
    assert [n for n, _ in image_candidates(info, sheets, 10)] == ["S1", "S2", "S3"]
    assert [n for n, _ in image_candidates(info, sheets, 2)] == ["S1", "S3"]
    assert [n for n, _ in image_candidates(info, sheets, 1)] == ["S1"]


@pytest.mark.parametrize("has_diagram", [False, True])
def test_long_table_skips_rendering_and_reuses_the_other_sheets_image(
    scenario, capsys, has_diagram
):
    book, requests, renders, _ = scenario
    if not has_diagram:
        two_sheets(book)
    image_sheets = ["Data"] if has_diagram else []
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rows = "".join(f'<row r="{i}"><c r="A{i}"><v>{i}</v></c></row>' for i in range(2, 4060))
    changes = {
        "xl/worksheets/sheet2.xml": f'<worksheet xmlns="{ns}" xmlns:r="{rel}"><sheetData>{rows}</sheetData><tableParts><tablePart r:id="t"/></tableParts></worksheet>'.encode(),
        "xl/worksheets/_rels/sheet2.xml.rels": f'<Relationships><Relationship Id="t" Type="{rel}/table" Target="../tables/history.xml"/></Relationships>'.encode(),
        "xl/tables/history.xml": f'<table xmlns="{ns}" name="History" ref="A1:A4059"><tableColumns><tableColumn name="Revision"/></tableColumns></table>'.encode(),
    }
    book.write_bytes(rewrite_package(book.read_bytes(), changes))
    for args, status in [
        ((), "written"),
        (("--force", "--dry-run"), "would-reuse"),
        (("--force",), "cached"),
    ]:
        code, result, _ = run(capsys, book, *args)
        assert code == 0
        stats = result["results"][0]["overview"]
        assert stats["status"] == status and stats["images"] == len(image_sheets)
        assert stats["truncatedSheets"] == []
    assert [[name for name, _ in sheets] for sheets in renders] == (
        [image_sheets] if has_diagram else []
    )
    assert len(requests) == 1 and requests[0]["imageSheets"] == image_sheets
    table = requests[0]["sheets"][1]["text"]
    assert "4058 rows" in table and "[4050 rows omitted]" in table and "Row 4059" in table


@pytest.mark.parametrize("fail_second", [False, True])
def test_actual_crop_and_successful_subset_are_cached(scenario, capsys, monkeypatch, fail_second):
    book, requests, renders, _ = scenario
    original = overview.render_overviews

    def render(*args):
        result = original(*args)
        result.partial_ranges["Data"] = "$C$4:$Z$80"
        if fail_second:
            del result.images["Notes"]
            result.warnings["Notes"] = "Synthetic sheet failure"
        return result

    monkeypatch.setattr(overview, "render_overviews", render)
    code, result, log = run(capsys, book)
    assert code == 0 and result["usage"]["calls"] == 1
    assert result["results"][0]["overview"]["images"] == (1 if fail_second else 2)
    assert requests[0]["partialImageRanges"] == {"Data": "$C$4:$Z$80"}
    if fail_second:
        assert "Notes" in log and "Synthetic sheet failure" in log
        assert requests[0]["imageSheets"] == ["Data"]
        assert any(s["name"] == "Notes" and s["text"] for s in requests[0]["sheets"])
    # A cropped sheet stays cropped, so that choice of images is remembered. A sheet
    # that failed with an error is drawn again next time: Excel may be well again.
    planned = "would-generate" if fail_second else "would-reuse"
    for args, expected in [(["--dry-run"], planned), ([], "cached")]:
        code, result, _ = run(capsys, book, "--force", *args)
        assert code == 0 and result["results"][0]["overview"]["status"] == expected
        assert result["usage"]["calls"] == 0
    assert len(requests) == 1 and len(renders) == (2 if fail_second else 1)


def test_connectors_keep_original_overview_evidence_and_use_locations_in_notes(scenario, capsys):
    book, requests, _, _ = scenario
    for options in ([], ["--regenerate", "--force"]):
        assert run(capsys, book, *options)[0] == 0
    assert requests[0] == requests[1]
    assert "Connector: Over limit? → Hold" in requests[0]["sheets"][0]["text"]
    target = book.with_suffix(".xlsx.md")
    assert "Connector: Over limit? → [Shape]" in read_note(target).body
    assert run(capsys, book, "--force", mode="text")[0] == 0
    assert "Connector: Over limit? → [Shape]" in read_note(target).body


def test_connector_endpoints_and_arrow_direction():
    from xml.etree import ElementTree as ET

    from excel_catalog_pipeline.adapters.sheet_parts import A, X, _connector_lines

    root = ET.Element(X + "wsDr")
    for id_, name in [("1", "Check"), ("2", "Hold")]:
        shape = ET.SubElement(root, X + "sp")
        ET.SubElement(ET.SubElement(shape, X + "nvSpPr"), X + "cNvPr", id=id_, name=name)
    for endpoint, arrows in [
        ("2", ["headEnd"]),
        ("2", ["tailEnd"]),
        ("2", ["headEnd", "tailEnd"]),
        ("2", []),
        ("3", []),
        ("", []),
    ]:
        cxn = ET.SubElement(root, X + "cxnSp")
        props = ET.SubElement(ET.SubElement(cxn, X + "nvCxnSpPr"), X + "cNvCxnSpPr")
        ET.SubElement(props, A + "stCxn", id="1")
        if endpoint:
            ET.SubElement(props, A + "endCxn", id=endpoint)
        line = ET.SubElement(ET.SubElement(cxn, X + "spPr"), A + "ln")
        for tag in arrows:
            ET.SubElement(line, A + tag, type="triangle")
    assert _connector_lines(root) == [
        "Connector: Hold → Check",
        "Connector: Check → Hold",
        "Connector: Check ↔ Hold",
        "Connector: Check — Hold",
    ]


@pytest.mark.parametrize(
    ("profile_name", "heading"), [("default-ja", "不確実な点"), ("default-en", "Uncertainties")]
)
def test_answer_limits_keep_first_verified_items_and_one_blank_line(
    tmp_path, profile_name, heading
):
    from excel_catalog_pipeline.context_profiles import load_context_profile

    info = WorkbookInfo(
        tmp_path / "example.xlsx",
        "example.xlsx",
        "test",
        ".xlsx",
        0,
        "",
        core={"lastModifiedBy": "Example User", "modified": "2026-01-01"},
    )
    docs = [f"file-{i:02d}.pdf" for i in range(12)]
    answer = {
        **ANSWER,
        "related_documents": [
            {"name": name, "where": "Data!A1"} for name in ["unknown", docs[0], *docs]
        ],
        "version_clues": [{"clue": f"Version {i}", "where": "Data!A1"} for i in range(7)],
        "uncertainties": [f"Pending {i}" for i in range(5)],
    }
    profile = load_context_profile(ContextConfig(prompt_profile=profile_name), stage="overview")
    text, _, dropped = overview.format_overview(profile, answer, info, "\n".join(docs))
    assert dropped == 1
    assert [name for name in docs if name in text] == docs[:10]
    assert text.count("file-00.pdf") == 1
    assert "Example User" in text and "2026-01-01" in text
    assert text.count("- Version ") == 5 and "- Version 4" in text and "- Version 5" not in text
    assert text.count("- Pending ") == 3 and "- Pending 2" in text and "- Pending 3" not in text
    for core, clues in [({}, []), (info.core, answer["version_clues"])]:
        text, _, _ = overview.format_overview(
            profile, {**answer, "version_clues": clues}, replace(info, core=core), "\n".join(docs)
        )
        prefix = text.split(f"### {heading}")[0]
        assert prefix.endswith("\n\n") and not prefix.endswith("\n\n\n")


def test_multipage_diagram_renders_the_bounded_top_left_range(tmp_path, monkeypatch):
    from types import SimpleNamespace

    from PIL import Image

    from excel_catalog_pipeline import overview_render
    from excel_catalog_pipeline.adapters.sheet_parts import cell_ref

    pdfium = pytest.importorskip("pypdfium2")
    areas = []

    class Range:
        def __init__(self, first, last):
            self.Row, self.Column = first
            row, column = last
            self.Top = (self.Row - 1) * 20
            self.Left = (self.Column - 1) * 100
            self.Rows = SimpleNamespace(
                Count=row - self.Row + 1,
                Item=lambda i: SimpleNamespace(Top=self.Top + (i - 1) * 20, Height=20),
            )
            self.Columns = SimpleNamespace(
                Count=column - self.Column + 1,
                Item=lambda i: SimpleNamespace(Left=self.Left + (i - 1) * 100, Width=100),
            )
            self.Width = self.Columns.Count * 100
            self.Height = self.Rows.Count * 20
            self.Address = (
                f"{cell_ref(self.Column - 1, self.Row - 1)}:{cell_ref(column - 1, row - 1)}"
            )

    full = Range((5, 3), (4062, 62))
    setup = SimpleNamespace()

    def export(**options):
        areas.append(setup.PrintArea)
        with Image.new("RGB", (600, 360), "green") as page:
            extra_pages = [page] if setup.PrintArea == full.Address else []
            page.save(options["Filename"], "PDF", save_all=True, append_images=extra_pages)

    ws = SimpleNamespace(
        Range=Range,
        Cells=SimpleNamespace(Item=lambda row, col: (row, col)),
        Select=lambda **kwargs: None,
        ResetAllPageBreaks=lambda: None,
        PageSetup=setup,
        ExportAsFixedFormat=export,
    )
    monkeypatch.setattr(overview_render, "_print_area", lambda *_: full)
    pdf = tmp_path / "diagram.pdf"
    partial = overview_render._render_sheet(ws, full.Address, pdf, pdfium, 150)
    assert areas == ["C5:BJ4062", "C5:Z89"]
    assert partial == "C5:Z89"
    with Image.open(pdf.with_suffix(".png")) as image:
        assert 1199 <= max(image.size) <= 1201


def test_workbook_text_is_shown_literally_and_names_match_whole():
    from excel_catalog_pipeline.overview import _named, literal

    assert literal("[x](http://example.invalid) *a* `b`\n<i>") == (
        "\\[x\\](http://example.invalid) \\*a\\* \\`b\\` &lt;i&gt;"
    )
    assert _named("design.pdf", "see design.pdf.") and _named("設計書", "基本設計書を参照")
    assert not _named("design.pdf", "see pre-design.pdf") and not _named("spec", "specs")


def test_index_is_renewed_only_between_marker_lines_of_its_body(tmp_path):
    from excel_catalog_pipeline import export
    from excel_catalog_pipeline.context_source import ContextError

    target = tmp_path / "excel-overview.md"
    text = export._index_text(None, target, [["a", "1", "p", "", "", "exported"]]).decode()
    begin, end = export.INDEX_BEGIN, export.INDEX_END
    for other in (
        text.replace(begin, "```\n" + begin).replace(end, end + "\n```"),  # a code example
        text.replace(end, ""),
        text.replace("\n" + begin, "\nSee " + begin),  # mentioned inside a line
        text.replace("workbooks: 1", f"workbooks: 1\nmemo: '{begin}'"),
    ):
        with pytest.raises(ContextError):
            export._index_text(other.encode(), target, [])
    renewed = export._index_text(text.replace("\n", "\r\n").encode(), target, [])
    assert b"workbooks: 0" in renewed and b"| a |" not in renewed
    assert b"\n" not in renewed.replace(b"\r\n", b"")


def test_document_properties_give_way_before_a_workbook_is_refused(tmp_path):
    from excel_catalog_pipeline.context_source import InputLimitError
    from excel_catalog_pipeline.overview import _named

    book = two_sheets(tmp_path / "data.xlsx")
    sheets = sheet_list(book.read_bytes())
    info = WorkbookInfo(
        book, book.name, "test", ".xlsx", 0, "", core={"description": "c" * 1000, "title": "t"}
    )
    texts = {"Data": SheetText(), "Notes": SheetText()}
    fitted = build_input(info, sheets, texts, [], 450)
    assert fitted.chars <= 450 and fitted.evidence["comments"] == ""
    assert fitted.evidence["fileName"] == "data.xlsx" and len(fitted.evidence["sheets"]) == 2
    with pytest.raises(InputLimitError):
        build_input(info, sheets, texts, [], 100)
    assert not _named("design.pdf", "see design.pdf.bak") and _named("design.pdf", "design.pdf.")


def test_sheet_text_gets_the_room_long_document_properties_leave(tmp_path):
    from excel_catalog_pipeline.overview import _named

    book = two_sheets(tmp_path / "data.xlsx")
    sheets = sheet_list(book.read_bytes())
    info = WorkbookInfo(book, book.name, "test", ".xlsx", 0, "", core={"description": "c" * 1000})
    texts = {"Data": SheetText(["A1: short text"]), "Notes": SheetText()}
    fitted = build_input(info, sheets, texts, [], 500)
    assert fitted.evidence["comments"] == "" and fitted.truncated == []
    assert fitted.evidence["sheets"][0]["text"] == "A1: short text"
    assert not _named("design.pdf", "design.pdf.旧版") and not _named("design.pdf", "design.pdf._old")


def test_index_markers_inside_any_code_fence_are_not_the_table(tmp_path):
    from excel_catalog_pipeline import export
    from excel_catalog_pipeline.context_source import ContextError

    target = tmp_path / "excel-overview.md"
    text = export._index_text(None, target, [["a", "1", "p", "", "", "exported"]]).decode()
    begin, end = export.INDEX_BEGIN, export.INDEX_END
    example = text.replace(begin, "~~~~\n```\n" + begin).replace(end, end + "\n```\n~~~~")
    with pytest.raises(ContextError):
        export._index_text(example.encode(), target, [])
    # A code example before the table does not hide the table itself.
    earlier = text.replace("# Excel", "~~~~\n```\n" + "x\n" + "~~~~\n\n# Excel")
    assert b"workbooks: 0" in export._index_text(earlier.encode(), target, [])
