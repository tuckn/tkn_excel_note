"""Synthetic worksheet geometry, structured exports and unchanged evidence."""

from __future__ import annotations

import hashlib
import json
import zipfile

import pytest

from excel_catalog_pipeline import cli, export
from excel_catalog_pipeline.adapters.markdown import _render_map
from excel_catalog_pipeline.adapters.ooxml import inspect_workbook
from excel_catalog_pipeline.models import SourceConfig
from excel_catalog_pipeline.overview_input import build_input
from tests.helpers import create_review_workbook, create_workbook
from tests.test_context import rewrite_package
from tests.test_sheet_text import CHART, DML, DRAW, MAIN, REL, STYLES, styled_book

pytest_plugins = ("tests.test_export",)

SHEET = "xl/worksheets/sheet1.xml"
DRAWING = "xl/drawings/drawing1.xml"
GRID = '<sheetFormatPr defaultColWidth="10" defaultRowHeight="15"/>'
W, H = 70 * 9525, 15 * 12700


def marker(tag, col, row, dx=0, dy=0):
    return (
        f"<{tag}><col>{col}</col><colOff>{dx}</colOff><row>{row}</row><rowOff>{dy}</rowOff></{tag}>"
    )


def anchor(body, x, y, width=1, height=1):
    return (
        "<twoCellAnchor>"
        + marker("from", x, y)
        + marker("to", x + width, y + height)
        + body
        + "<clientData/></twoCellAnchor>"
    )


def picture(key, attrs="", transform=""):
    return (
        f'<pic><nvPicPr><cNvPr id="{key}" name="Picture" {attrs}/></nvPicPr>'
        f'<blipFill><a:blip r:embed="pic"/></blipFill><spPr>{transform}</spPr></pic>'
    )


def shape(key, text, transform="", attrs=""):
    return (
        f'<sp><nvSpPr><cNvPr id="{key}" name="Box" {attrs}/></nvSpPr>'
        f"<spPr>{transform}</spPr><txBody><a:p><a:r><a:t>{text}</a:t></a:r></a:p></txBody></sp>"
    )


def chart(key, target="chart", attrs=""):
    return (
        f'<graphicFrame><nvGraphicFramePr><cNvPr id="{key}" {attrs}/></nvGraphicFramePr>'
        f'<a:graphic><a:graphicData><c:chart r:id="{target}"/></a:graphicData></a:graphic></graphicFrame>'
    )


def edge(key, start, end, heads="tail", attrs=""):
    ends = "".join(f'<a:{side}End type="triangle"/>' for side in heads.split())
    return (
        f'<cxnSp><nvCxnSpPr><cNvPr id="{key}" {attrs}/><cNvCxnSpPr>'
        + (f'<a:stCxn id="{start}"/>' if start else "")
        + (f'<a:endCxn id="{end}"/>' if end else "")
        + f"</cNvCxnSpPr></nvCxnSpPr><spPr><a:ln>{ends}</a:ln></spPr></cxnSp>"
    )


def book_with(book, drawing="", *, grid=GRID, cells="", extra="", styles=STYLES):
    create_workbook(book)
    sheet = (
        f'<worksheet xmlns="{MAIN}" xmlns:r="{REL}">{grid}<sheetData>{cells}</sheetData>'
        f'{extra}<drawing r:id="draw"/></worksheet>'
    )
    xml = f'<wsDr xmlns="{DRAW}" xmlns:a="{DML}" xmlns:c="{CHART}" xmlns:r="{REL}">{drawing}</wsDr>'
    parts = {
        SHEET: sheet,
        DRAWING: xml,
        "xl/styles.xml": styles,
        "xl/worksheets/_rels/sheet1.xml.rels": f"""<Relationships>
<Relationship Id="draw" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/>
<Relationship Id="note" Type="{REL}/comments" Target="../comments.xml"/></Relationships>""",
        "xl/drawings/_rels/drawing1.xml.rels": """<Relationships>
<Relationship Id="pic" Target="../media/example.png"/>
<Relationship Id="chart" Target="../charts/chart.xml"/>
<Relationship Id="empty" Target="../charts/empty.xml"/></Relationships>""",
        "xl/media/example.png": "synthetic bytes",
        "xl/charts/chart.xml": f'<chartSpace xmlns="{CHART}"><chart><title><v>  A   title </v></title></chart></chartSpace>',
        "xl/charts/empty.xml": f'<chartSpace xmlns="{CHART}"><chart/></chartSpace>',
        "xl/comments.xml": f'<comments xmlns="{MAIN}"><commentList><comment ref="B2"><text><t> check   this </t></text></comment></commentList></comments>',
    }
    book.write_bytes(rewrite_package(book.read_bytes(), {k: v.encode() for k, v in parts.items()}))
    return book


def render(book, *, marks=True, overview=False, full=False, split=True, sheet_names=None):
    info = inspect_workbook(
        book, SourceConfig("books", book.parent, ("*.xlsx",), book.parent), max_text_chars=10000
    )
    return info, export._render_note(
        info,
        book.read_bytes(),
        full,
        split=split,
        marks=marks,
        overview=overview,
        sheet_names=sheet_names,
    )


def records(result):
    lines = result.plan.files["drawings.jsonl"].splitlines()
    assert lines[0] == '{"_file":"drawings","_schemaVersion":"1.0"}'
    rows = [json.loads(line) for line in lines[1:]]
    assert all(row["sheet"] == "Data" for row in rows)
    return {row["id"]: row for row in rows}


def test_merged_cells_marks_whitespace_and_unchanged_overview_and_pull(tmp_path):
    cells = """<row r="2"><c r="B2" s="4" t="inlineStr"><is><r><t>  A  </t></r><r><t>\t\tB  \n  \n　C　</t></r></is></c>
<c r="C2" s="4"><v>3</v></c><c r="D2" s="5" t="str"><v> R  </v></c>
<c r="E2" s="1"><v>46298</v></c><c r="F2"><f>2+3</f></c></row>
<row r="6"><c r="B6" s="4" t="inlineStr"><is><t>　 \t</t></is></c></row>"""
    extra = '<mergeCells><mergeCell ref="B2:B5"/><mergeCell ref="B6:B7"/><mergeCell ref="F2:G2"/></mergeCells>'
    styles = (
        STYLES.replace("<b/>", "<strike/>")
        .replace("</cellXfs>", '<xf><alignment indent="2" horizontal="right"/></xf></cellXfs>')
        .replace(
            '<xf numFmtId="14" fontId="0" fillId="0" borderId="0"/>',
            '<xf numFmtId="14"><alignment indent="3"/></xf>',
        )
    )
    book = book_with(
        tmp_path / "book.xlsx",
        anchor(picture(1), 3, 4, 5, 16),
        cells=cells,
        extra=extra,
        styles=styles,
    )
    info, result = render(book, overview=True)
    old = "B2: A B C | C2: 3 | D2: R | E2: 2026-10-03 | F2: (`=2+3`)"
    assert info.sheet_text["Data"] == [old, "Comment at B2: check this"]
    assert "Range with drawings" not in _render_map(info)
    assert "| B2:F6 | 6 | 0 | 0 | 1 | 0 |" in _render_map(info)
    evidence = build_input(info, result.sheets, result.overview_texts, [], None)
    expected = old.replace(
        "A B C", "==~~{color:FF0000}A B{/color}~~==<br>==~~{color:FF0000}C{/color}~~=="
    ).replace("C2: 3", "C2: ==~~{color:FF0000}3{/color}~~==")
    assert evidence.evidence["sheets"][0]["text"] == expected + "\nComment at B2: check this"
    assert result.source_text == "a b c\n3\nr\n2026-10-03\n2+3\ncheck this"
    marked = "      ==~~{color:FF0000}A  \t\tB{/color}~~==<br>    　==~~{color:FF0000}C{/color}~~=="
    assert result.texts["Data"].struck[0] == ("B2:B5", marked)
    for note in [result, render(book, full=True)[1], render(book, split=False)[1]]:
        assert "- B2:B5: " + marked + " | C2: ==~~" in note.text
        assert "D2:  R | E2: 2026-10-03 | F2:G2: (" in note.text
        assert "B6:B7" not in note.text and "Comment at B2: check this" in note.text
        assert "| B2:F6 | B2:H20 |" in note.text
        assert "- Image at D5:H20\n" in note.text
    unmarked = render(book, marks=False)[1]
    assert "B2:B5:       A  \t\tB<br>    　C | C2: 3" in unmarked.text


def test_original_overview_styled_book(tmp_path):
    info, result = render(styled_book(tmp_path / "sample.xlsx"), overview=True)
    evidence = build_input(info, result.sheets, result.overview_texts, [], None)
    assert evidence.chars == 705 and evidence.truncated == []
    expected = "\n".join(info.sheet_text["Data"]).replace(
        "Rich label", "=={color:FF0000}Rich label{/color}=="
    )
    assert evidence.evidence["sheets"][0]["text"] == expected
    assert "D2:     =={color:FF0000}Rich label{/color}==" in result.text


@pytest.mark.parametrize("rows", [30, 31])
def test_table_values_keep_indent_and_tabs_but_keys_do_not(tmp_path, rows):
    book = create_review_workbook(tmp_path / "table.xlsx", rows=rows)
    with zipfile.ZipFile(book) as archive:
        changes = {
            "xl/sharedStrings.xml": archive.read("xl/sharedStrings.xml")
            .replace(b">Item<", b">  Item  name <")
            .replace(b"line1\nline2", b"  line1  \n\tline\t\t2  "),
            "xl/styles.xml": archive.read("xl/styles.xml").replace(
                b'<xf numFmtId="0" fontId="0"/>',
                b'<xf numFmtId="0" fontId="0"><alignment indent="1"/></xf>',
            ),
        }
    book.write_bytes(rewrite_package(book.read_bytes(), changes))
    _, result = render(book, overview=True)
    assert result.overview_texts["Data"].lines[1].rows[0].cells[1] == "line1<br>line 2"
    if rows == 30:
        assert "tables/Items.jsonl" not in result.plan.files
        assert "| Item name (B) |" in result.text
        assert "| 4 | 1 |     line1<br>  \tline\t\t2 |" in result.text
    else:
        data = [json.loads(line) for line in result.plan.files["tables/Items.jsonl"].splitlines()]
        assert data[0]["_columns"]["Item name"] == "B"
        assert data[1]["Item name"] == "    line1\n  \tline\t\t2"


def test_group_placements_nested_transforms_and_connections(tmp_path):
    # Outer coordinates scale by 2. The inner group starts one column and row into it,
    # and measures each cell in 100 local units. Neither group's child origin is zero.
    child = '<a:xfrm rot="5400000"><a:off x="110" y="120"/><a:ext cx="100" cy="100"/></a:xfrm>'
    inner = f"""<grpSp><nvGrpSpPr><cNvPr id="2"/></nvGrpSpPr><grpSpPr><a:xfrm>
<a:off x="{W // 2 + 100}" y="{H // 2 + 200}"/><a:ext cx="{W}" cy="{H}"/>
<a:chOff x="10" y="20"/><a:chExt cx="200" cy="200"/></a:xfrm></grpSpPr>
{shape(3, "  Review  ", child)}{picture(4, transform=child)}</grpSp>"""
    first = f'<a:xfrm><a:off x="100" y="200"/><a:ext cx="{W // 2}" cy="{H // 2}"/></a:xfrm>'
    outer = f"""<grpSp><nvGrpSpPr><cNvPr id="1"/></nvGrpSpPr><grpSpPr><a:xfrm>
<a:off x="{W}" y="{H}"/><a:ext cx="{4 * W}" cy="{4 * H}"/>
<a:chOff x="100" y="200"/><a:chExt cx="{2 * W}" cy="{2 * H}"/></a:xfrm></grpSpPr>
{inner}{shape(5, "Review", first)}{picture(6)}{picture(7, 'descr="  One    photo "')}
{picture(8, 'hidden="1"')}{picture(9, 'hidden="1" descr="Hidden photo"')}</grpSp>"""
    drawing = anchor(outer, 1, 1, 4, 4) + anchor(chart(10, "empty"), 9, 1, 7, 17)
    drawing += anchor(shape(11, ""), 5, 8)
    drawing += "".join(
        anchor(item, 3, 3)
        for item in [
            edge(12, 3, 11, "head tail"),
            edge(13, 3, 5, "head"),
            edge(14, 4, 10, ""),
            edge(15, 1, 5),
            edge(16, 5, 11),
            edge(17, 5, None),
            edge(18, 3, 42),
            edge(19, 3, 5, attrs='hidden="1"'),
            edge(20, None, 4, "head"),
        ]
    )
    book = book_with(tmp_path / "flow.xlsx", drawing)
    _, result = render(book)
    assert "| — | B2:P18 |" in result.text
    assert "- Shape group at B2:   Review / Review\n" in result.text
    assert "- Image at B2:E5 (2 images)" in result.text
    assert "- Image at B2:E5: One photo\n" in result.text
    assert "- Image at B2:E5: Hidden photo\n" in result.text
    assert "- Chart at J2:P18\n" in result.text
    expected = [
        "Connector: [Shape group at B2] → Review (B2)",
        "Connector: Review (B2) → Review (D4)",
        "Connector: Review (B2) → [Shape at F9]",
        "Connector: [Image at D4] — [Chart at J2]",
        "Connector: Review (D4) ↔ [Shape at F9]",
    ]
    for note in (result, render(book, marks=False)[1]):
        assert note.texts["Data"].drawings[-5:] == expected
        assert note.text.count("- Connector:") == 5
        assert (
            note.text.index("- Chart at")
            < note.text.index("- Connector:")
            < note.text.index("- Comment at")
        )
    obj = records(result)
    assert len(obj) == 20
    assert obj["3"]["group"] == "2" and obj["2"]["group"] == "1"
    assert obj["3"]["rotation"] == 90 and obj["3"]["text"] == "Review"
    assert obj["4"]["range"] == "D4" and obj["4"]["width"] == 52.5 and obj["4"]["height"] == 15
    assert obj["4"]["part"] == "xl/media/example.png"
    assert obj["4"]["sha256"] == hashlib.sha256(b"synthetic bytes").hexdigest()
    assert obj["8"]["hidden"] and "hidden" not in obj["4"]
    assert obj["13"]["from"] == "5" and obj["13"]["to"] == "3" and obj["13"]["arrow"] == "→"
    assert obj["14"]["arrow"] == "—" and obj["12"]["arrow"] == "↔"
    assert obj["17"]["from"] == "5" and "to" not in obj["17"]
    assert obj["20"]["from"] == "4" and "to" not in obj["20"]
    assert obj["19"]["hidden"]


def test_group_members_turned_breaks_hidden_ends_and_charts(tmp_path):
    def box(x, y, cx, cy, rot=0):
        return f'<a:xfrm rot="{rot}"><a:off x="{x * W}" y="{y * H}"/><a:ext cx="{cx * W}" cy="{cy * H}"/></a:xfrm>'

    broken = shape(3, "Before", box(0, 0, 1, 1)).replace(
        "</a:t></a:r>", "</a:t></a:r><a:br/><a:r><a:t>  After</a:t></a:r>"
    )
    # A square cell grid is not assumed: four rows tall, one column wide, then turned.
    tall = picture(4, transform=box(2, 1, 1, 4, 5400000))
    inner_chart = chart(5).replace(
        "<a:graphic>",
        f'<xfrm><a:off x="{5 * W}" y="{2 * H}"/><a:ext cx="{W}" cy="{H}"/></xfrm><a:graphic>',
    )
    group = f"""<grpSp><nvGrpSpPr><cNvPr id="1"/></nvGrpSpPr><grpSpPr><a:xfrm>
<a:off x="0" y="0"/><a:ext cx="{8 * W}" cy="{8 * H}"/>
<a:chOff x="0" y="0"/><a:chExt cx="{8 * W}" cy="{8 * H}"/></a:xfrm></grpSpPr>
{broken}{tall}{inner_chart}</grpSp>"""
    drawing = anchor(group, 0, 0, 8, 8)
    drawing += anchor(shape(6, "Hidden end", attrs='hidden="1"'), 10, 2)
    drawing += anchor(edge(7, 3, 6), 9, 1)
    _, result = render(book_with(tmp_path / "turned.xlsx", drawing))
    assert "- Shape group at A1: Before   After\n" in result.text
    assert "- Connector: Before After → Hidden end\n" in result.text
    assert "- Chart at F3: A title\n" in result.text
    saved = records(result)
    assert saved["3"]["text"] == "Before After" and saved["5"]["range"] == "F3"
    # The box C2:C5 becomes 4 rows wide and 1 column tall about the same centre.
    centre = 2.5 * W, 3 * H
    left, right = centre[0] - 2 * H, centre[0] + 2 * H
    top, bottom = centre[1] - W / 2, centre[1] + W / 2
    first = f"{chr(65 + int(left // W))}{int(top // H) + 1}"
    last = f"{chr(65 + int((right - 1) // W))}{int((bottom - 1) // H) + 1}"
    assert saved["4"]["range"] == f"{first}:{last}" != "C2:C5"


def test_turned_group_keeps_its_centre_and_members_widen_the_range(tmp_path):
    # Excel saves the anchor of a group turned by 90 degrees as the turned box.
    wide, tall = 4 * W, 2 * H
    centre = 5 * W, 10 * H
    left, top = centre[0] - tall // 2, centre[1] - wide // 2
    x, dx = divmod(left, W)
    y, dy = divmod(top, H)
    end_x, end_dx = divmod(left + tall, W)
    end_y, end_dy = divmod(top + wide, H)
    member = f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{W}" cy="{tall}"/></a:xfrm>'
    outside = f'<a:xfrm><a:off x="{wide}" y="0"/><a:ext cx="{4 * W}" cy="{tall}"/></a:xfrm>'
    group = f"""<grpSp><nvGrpSpPr><cNvPr id="1"/></nvGrpSpPr><grpSpPr><a:xfrm rot="5400000">
<a:off x="0" y="0"/><a:ext cx="{wide}" cy="{tall}"/>
<a:chOff x="0" y="0"/><a:chExt cx="{wide}" cy="{tall}"/></a:xfrm></grpSpPr>
{shape(2, "First", member)}{shape(3, "Beyond", outside)}</grpSp>"""
    drawing = (
        f"<twoCellAnchor>{marker('from', x, y, dx, dy)}{marker('to', end_x, end_y, end_dx, end_dy)}"
        f"{group}<clientData/></twoCellAnchor>"
    )
    _, result = render(book_with(tmp_path / "turned-group.xlsx", drawing))
    saved = records(result)
    # The left end of the group turns to its top, and what is beyond its right end to below it.
    column = chr(65 + left // W)
    assert saved["2"]["range"].startswith(f"{column}{top // H + 1}:")
    last = (top + wide + 4 * W - 1) // H + 1
    assert saved["3"]["range"].endswith(str(last))
    assert f":{saved['3']['range'].split(':')[1]} |" in result.text


def test_hidden_bounds_arrow_escapes_truncation_and_duplicate_ids(tmp_path):
    long = "長" * 40
    drawing = "".join(
        anchor(obj, 0, i)
        for i, obj in enumerate(
            [
                shape(1, long + "1"),
                shape(2, long + "2"),
                shape(3, " #tag\t ==x==  "),
                shape(4, "A"),
                shape(4, "B"),
                edge(5, 1, 3),
                edge(6, 4, 3),
                edge(7, None, None),
                chart(8),
                picture(9),
            ]
        )
    )
    drawing += "".join(
        anchor(obj, 30, 30)
        for obj in [
            picture(10, 'hidden="1"'),
            chart(11, "empty", 'hidden="1"'),
            shape(12, "Hidden", attrs='hidden="1"'),
            chart(13, attrs='hidden="1"'),
            edge(14, 1, 2, attrs='hidden="1"'),
        ]
    )
    book = book_with(tmp_path / "hidden.xlsx", drawing)
    _, result = render(book)
    assert "| — | A1:A10 |" in result.text
    assert "- Chart at A9: A title\n- Image at A10\n" in result.text
    assert "- Chart at AE31: A title" in result.text and "- Shape at AE31: Hidden" in result.text
    assert "Image at AE31" not in result.text and "- Chart at AE31\n" not in result.text
    assert result.text.count("- Connector:") == 1
    assert f"- Connector: {long}… (A1) → \\#tag &#61;&#61;x&#61;&#61;" in result.text
    assert f"- Connector: {long}… (A1) → \\#tag ==x==" in render(book, marks=False)[1].text
    assert records(result)["1"]["text"] == long + "…"


@pytest.mark.parametrize(
    ("font", "end"), [("Calibri", "B2"), ("游ゴシック", "A2"), ("ＭＳ Ｐゴシック", "A2")]
)
def test_one_cell_font_metrics_and_exact_boundary(tmp_path, font, end):
    styles = STYLES.replace("<font>", f'<font><name val="{font}"/>', 1)
    drawing = (
        f"<oneCellAnchor>{marker('from', 0, 0, 1, 0)}"
        f'<ext cx="{W}" cy="{2 * H}"/>{picture(1)}</oneCellAnchor>'
    )
    book = book_with(tmp_path / "width.xlsx", drawing, styles=styles)
    _, result = render(book)
    assert f"- Image at A1:{end}\n" in result.text
    assert records(result)["1"]["width"] == 52.5


def test_absolute_and_one_cell_custom_dimensions_hidden_rows_columns(tmp_path):
    grid = GRID + '<cols><col min="1" max="1" width="20"/><col min="2" max="2" hidden="1"/></cols>'
    cells = '<row r="1" ht="30"/><row r="2" hidden="1"/>'
    drawing = (
        f'<absoluteAnchor><pos x="{2 * W}" y="{2 * H}"/><ext cx="{W}" cy="{H}"/>'
        f"{picture(1)}</absoluteAnchor>"
        f'<oneCellAnchor>{marker("from", 0, 0)}<ext cx="{2 * W}" cy="{2 * H}"/>'
        f"{picture(2)}</oneCellAnchor>"
        f"<twoCellAnchor>{marker('from', 0, 0)}{marker('to', 3, 3, 1, 0)}"
        f"{chart(3)}</twoCellAnchor>"
    )
    _, result = render(book_with(tmp_path / "size.xlsx", drawing, grid=grid, cells=cells))
    assert result.texts["Data"].drawings == [
        "Image at A1",
        "Chart at A1:D3: A title",
        "Image at C3",
    ]
    assert "| — | A1:D3 |" in result.text


@pytest.mark.parametrize(
    "drawing",
    [
        "<twoCellAnchor>"
        + marker("from", 2, 3)
        + marker("to", 1, 1)
        + picture(1)
        + "</twoCellAnchor>",
        "<oneCellAnchor>"
        + marker("from", 2, 3)
        + '<ext cx="bad" cy="0"/>'
        + picture(1)
        + "</oneCellAnchor>",
        "<oneCellAnchor>" + marker("from", 2, 3, "bad") + picture(1) + "</oneCellAnchor>",
        "<oneCellAnchor>"
        + marker("from", 2, 3)
        + picture(1)
        + "</oneCellAnchor><AlternateContent/>",
    ],
)
def test_incomplete_bounds_keep_start_and_other_objects(tmp_path, drawing):
    book = book_with(tmp_path / "incomplete.xlsx", drawing + anchor(shape(2, "valid"), 0, 1))
    _, result = render(book)
    assert "| — | unknown |" in result.text
    assert result.texts["Data"].drawings == ["Shape at A2: valid", "Image at C4"]


def test_unknown_empty_and_no_drawings(tmp_path):
    book = book_with(tmp_path / "partial.xlsx", "<AlternateContent/>" + anchor(picture(1), 0, 0))
    assert "| — | unknown |" in render(book)[1].text
    book.write_bytes(rewrite_package(book.read_bytes(), {DRAWING: b"<broken"}))
    _, result = render(book)
    assert "| — | unknown |" in result.text and "drawings.jsonl" not in result.plan.files
    book_with(book, "<oneCellAnchor>" + marker("from", -2, "bad") + picture(1) + "</oneCellAnchor>")
    assert "- Image\n" in render(book)[1].text
    assert "| — | — |" in render(book_with(book))[1].text
    assert "| A1:B1 | A1:B1 |" in render(create_workbook(book))[1].text


def test_split_manifest_protection_and_upgrade(environment, monkeypatch):
    _, book, _ = environment
    args = ["--json", "export", str(book), "--layout", "split"]
    index = book.with_name("book.xlsx.md")
    folder = book.with_name("book.xlsx.d")
    file = folder / "drawings.jsonl"
    assert cli.main(args) == 0
    assert not file.exists() and "drawings.jsonl" not in index.read_text(encoding="utf-8")
    # Old manifests don't list this file. Their version is independent of the note.
    index.write_text(index.read_text(encoding="utf-8").replace('"3.0"', '"2.2"'), encoding="utf-8")
    args.append("--force")
    planned = []
    original = export._check_lengths

    def check(target, folder, files, ids):
        planned.extend(files)
        return original(target, folder, files, ids)

    monkeypatch.setattr(export, "_check_lengths", check)
    book_with(book, anchor(picture(1), 1, 1))
    assert cli.main(args) == 0
    assert "drawings.jsonl" in planned
    assert "[drawings.jsonl](book.xlsx.d/drawings.jsonl)" in index.read_text(encoding="utf-8")
    assert '"range":"B2"' in file.read_text(encoding="utf-8")
    manifest = json.loads((folder / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["files"][file.name] == [hashlib.sha256(file.read_bytes()).hexdigest()]
    book_with(book, anchor(picture(2), 4, 4))
    assert cli.main(args) == 0 and '"range":"E5"' in file.read_text(encoding="utf-8")
    create_workbook(book)
    assert cli.main(args) == 0 and not file.exists()
    book_with(book, anchor(picture(3), 1, 1))
    assert cli.main(args) == 0
    file.write_bytes(b"manual")
    old_index = index.read_bytes()
    assert (
        cli.main(args) == 1 and index.read_bytes() == old_index and file.read_bytes() == b"manual"
    )
    create_workbook(book)
    assert cli.main(args) == 0 and file.read_bytes() == b"manual"


def test_changes_merged_and_comments_and_full_mode(environment):
    _, book, calls = environment
    styles = STYLES.replace("<b/>", "<strike/>")
    book_with(
        book,
        anchor(picture(1), 1, 1, 3, 3),
        styles=styles,
        cells='<row r="2"><c r="B2" s="4" t="str"><v>Text</v></c></row>',
        extra='<mergeCells><mergeCell ref="B2:B5"/></mergeCells>',
    )
    assert cli.main(["--json", "export", str(book), "--layout", "split", "--mode", "full"]) == 0
    assert calls
    folder = book.with_name("book.xlsx.d")
    changes = (folder / "changes.md").read_text(encoding="utf-8")
    assert changes.count("- B2:B5:     ==~~{color:FF0000}Text{/color}~~==") == 3
    assert "Comment at B2: check this" in changes
    sheet = (folder / "sheets/01_Data.md").read_text(encoding="utf-8")
    assert "B2:B5: " in sheet and "- Image at B2:D4" in sheet


def test_parent_rotation_and_flip_locate_nested_members(tmp_path):
    child = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm>'
    group = f"""<grpSp><nvGrpSpPr><cNvPr id="1"/></nvGrpSpPr>
<grpSpPr><a:xfrm flipH="1" rot="10800000">
<a:off x="0" y="0"/><a:ext cx="{3 * W}" cy="{3 * H}"/>
<a:chOff x="0" y="0"/><a:chExt cx="3" cy="3"/></a:xfrm></grpSpPr>
{picture(2, transform=child)}</grpSp>"""
    _, result = render(book_with(tmp_path / "rotate.xlsx", anchor(group, 0, 0, 3, 3)))
    assert records(result)["2"]["range"] == "A3"
    assert "- Image at A1:C3" in result.text


@pytest.mark.parametrize("state", ["hidden", "veryHidden"])
def test_drawings_of_hidden_sheets_only_when_selected_and_in_split_only(tmp_path, state):
    from tests.test_export_overview import diagram_book

    book = diagram_book(tmp_path / "multi.xlsx", "Example")
    with zipfile.ZipFile(book) as archive:
        workbook = archive.read("xl/workbook.xml").replace(
            b'<sheet name="Notes"', f'<sheet state="{state}" name="Notes"'.encode()
        )
    book.write_bytes(rewrite_package(book.read_bytes(), {"xl/workbook.xml": workbook}))
    connector = "- Connector: Over limit? → [Shape]"

    def drawn_sheets(result):
        lines = result.plan.files["drawings.jsonl"].splitlines()
        return [json.loads(line)["sheet"] for line in lines[1:]]

    for names in (None, ["Data"]):
        _, result = render(book, sheet_names=names)
        assert drawn_sheets(result) == ["Data"] * 3
        assert result.text.count(connector) == 1
        assert list(result.plan.sheets.values()) == ["sheets/01_Data.md"]
    _, selected = render(book, sheet_names=["Notes"])
    assert drawn_sheets(selected) == ["Data"] * 3 + ["Notes"] * 3
    assert selected.text.count(connector) == 2
    assert list(selected.plan.sheets.values()) == ["sheets/01_Data.md", "sheets/02_Notes.md"]
    _, single = render(book, split=False, sheet_names=["Notes"])
    assert single.plan is None and "drawings.jsonl" not in single.text
    assert not any(sheet.drawing_records for sheet in single.texts.values())


def test_rows_shown_on_a_sheet_whose_rows_are_hidden_by_default(tmp_path):
    grid = GRID.replace("<sheetFormatPr", '<sheetFormatPr zeroHeight="1"')
    drawing = (
        f'<absoluteAnchor><pos x="0" y="0"/><ext cx="{W}" cy="{2 * H}"/>{picture(1)}</absoluteAnchor>'
    )
    cells = '<row r="1"/><row r="2"/><row r="3" hidden="0"/>'
    _, result = render(book_with(tmp_path / "rows.xlsx", drawing, grid=grid, cells=cells))
    assert "- Image at A1:A2\n" in result.text


def test_member_that_begins_before_the_sheet_keeps_the_part_on_it(tmp_path):
    outside = f'<a:xfrm><a:off x="{-W}" y="{-H}"/><a:ext cx="{3 * W}" cy="{4 * H}"/></a:xfrm>'
    gone = f'<a:xfrm><a:off x="{-3 * W}" y="0"/><a:ext cx="{W}" cy="{H}"/></a:xfrm>'
    group = f"""<grpSp><nvGrpSpPr><cNvPr id="1"/></nvGrpSpPr><grpSpPr><a:xfrm>
<a:off x="0" y="0"/><a:ext cx="{W}" cy="{H}"/><a:chOff x="0" y="0"/><a:chExt cx="{W}" cy="{H}"/>
</a:xfrm></grpSpPr>{picture(2, transform=outside)}{picture(3, transform=gone)}</grpSp>"""
    _, result = render(book_with(tmp_path / "edge.xlsx", anchor(group, 0, 0)))
    saved = records(result)
    assert saved["2"]["range"] == "A1:B3" and "range" not in saved["3"]
    assert "| — | A1:B3 |" in result.text


def test_unreadable_picture_data_leaves_out_only_its_hash(tmp_path, monkeypatch):
    book = book_with(tmp_path / "picture.xlsx", anchor(picture(1), 0, 0))
    opened = zipfile.ZipFile.open

    def damaged(self, name, *args, **kwargs):
        if str(getattr(name, "filename", name)).startswith("xl/media/") and not kwargs and not args:
            raise zipfile.BadZipFile("Bad CRC-32")
        return opened(self, name, *args, **kwargs)

    info, normal = render(book)
    assert records(normal)["1"]["sha256"]
    data = book.read_bytes()
    monkeypatch.setattr("excel_catalog_pipeline.context_source.zipfile.ZipFile.testzip", lambda _: None)
    monkeypatch.setattr(zipfile.ZipFile, "open", damaged)
    from excel_catalog_pipeline.export import _render_note

    saved = records(_render_note(info, data, False, split=True))["1"]
    assert saved["range"] == "A1" and "sha256" not in saved


def test_drawings_of_a_chart_sheet_have_no_cells(tmp_path):
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, read_sheet_blocks

    drawing = (
        f'<absoluteAnchor><pos x="0" y="0"/><ext cx="{2 * W}" cy="{6 * H}"/>'
        f"{chart(1)}</absoluteAnchor>"
    )
    book = book_with(tmp_path / "chart.xlsx", drawing)
    options = TextOptions(structure=True, drawing_records=True)
    sheet = "worksheets/sheet1.xml", "worksheets/_rels/sheet1.xml.rels"
    with zipfile.ZipFile(book) as source, zipfile.ZipFile(tmp_path / "copy.xlsx", "w") as target:
        for name in source.namelist():
            target.writestr(name, source.read(name))
        for name in sheet:
            copied = "xl/" + name.replace("worksheets", "chartsheets")
            target.writestr(copied, source.read("xl/" + name))
    with zipfile.ZipFile(tmp_path / "copy.xlsx") as archive:
        sheets = [{"name": kind, "part": f"xl/{kind}/sheet1.xml"} for kind in ("worksheets", "chartsheets")]
        found = read_sheet_blocks(archive, sheets, options)
    (cells,), (none,) = (found[kind].drawing_records for kind in ("worksheets", "chartsheets"))
    assert cells["range"] == "A1:B6" and "range" not in none
    assert none["width"] == cells["width"] and found["chartsheets"].status == "unavailable"


def test_normal_style_font_and_legacy_spacing(tmp_path):
    styles = (
        STYLES.replace("<font><b/>", '<font><name val="Yu Gothic"/><b/>')
        .replace('<sz val="14"/>', '<sz val="11"/>')
        .replace(
            "</styleSheet>",
            '<cellStyles><cellStyle builtinId="0" xfId="1"/></cellStyles>'
            '<cellStyleXfs><xf fontId="0"/><xf fontId="1"/></cellStyleXfs></styleSheet>',
        )
    )
    drawing = (
        f"<oneCellAnchor>{marker('from', 0, 0)}"
        f'<ext cx="{W + 1}" cy="{H}"/>{picture(1)}</oneCellAnchor>'
    )
    _, result = render(book_with(tmp_path / "font.xlsx", drawing, styles=styles))
    assert "- Image at A1\n" in result.text
    book = styled_book(tmp_path / "legacy.xlsx")
    part = "xl/drawings/vmlDrawing1.vml"
    with zipfile.ZipFile(book) as archive:
        vml = archive.read(part).replace(b"Legacy", b"  Legacy\t\ttext")
    book.write_bytes(rewrite_package(book.read_bytes(), {part: vml}))
    info, result = render(book, overview=True)
    assert "Legacy Text at D7: Legacy text box" in info.sheet_text["Data"]
    assert "Legacy Text at D7: Legacy text box" in result.overview_texts["Data"].drawings
    assert "Legacy Text at D7:   Legacy\t\ttext box" in result.text


def test_unreadable_relationships_and_unsupported_wrappers_keep_other_text(tmp_path):
    drawing = anchor(
        "<AlternateContent>" + picture(1, 'descr="Existing"') + "</AlternateContent>", 0, 0
    )
    book = book_with(tmp_path / "wrapped.xlsx", drawing + anchor(shape(2, "Valid"), 0, 1))
    _, result = render(book)
    assert "- Image at A1: Existing" in result.text and "| — | A1:A2 |" in result.text
    book.write_bytes(
        rewrite_package(book.read_bytes(), {"xl/drawings/_rels/drawing1.xml.rels": b"<bad"})
    )
    assert "- Shape at A2: Valid" in render(book)[1].text


@pytest.mark.parametrize(
    ("font", "digit", "width", "pixels", "default"),
    [
        ("メイリオ", 9, "30.332", 273, 80),
        ("Meiryo", 9, "30.332", 273, 80),
        ("Meiryo UI", 9, "9", 81, 80),
        ("Century Gothic", 8, "10", 80, 72),
        ("ＭＳ ゴシック", 8, "10", 80, 72),
        ("BIZ UDPゴシック", 11, "10", 110, 96),
        ("游ゴシック", 8, "10", 80, 72),
        ("Yu Gothic", 8, "10", 80, 72),
        ("ＭＳ Ｐゴシック", 8, "10", 80, 72),
        ("MS PGothic", 8, "10", 80, 72),
        ("Noto Sans JP", 8, "48.125", 385, 72),
        ("Calibri", 7, "10", 70, 64),
        ("Other", 7, "10", 70, 64),
    ],
)
def test_measured_excel_column_widths(tmp_path, font, digit, width, pixels, default):
    from xml.etree import ElementTree as ET

    from excel_catalog_pipeline.adapters.cell_styles import StyleTable
    from excel_catalog_pipeline.adapters.drawing_grid import _digit_width

    styles = STYLES.replace("<font>", f'<font><name val="{font}"/>', 1)
    assert _digit_width(StyleTable(ET.fromstring(styles))) == digit
    grid = f'<cols><col min="1" max="1" width="{width}"/></cols>'
    # One custom column plus one default column, ending at the boundary or one EMU past it.
    drawing = "".join(
        f'<oneCellAnchor>{marker("from", 0, i)}<ext cx="{(pixels + default) * 9525 + i}" cy="{H}"/>'
        f"{picture(i + 1)}</oneCellAnchor>"
        for i in (0, 1)
    )
    _, result = render(book_with(tmp_path / "font.xlsx", drawing, styles=styles, grid=grid))
    assert result.texts["Data"].drawings == ["Image at A1:B1", "Image at A2:C2"]


@pytest.mark.parametrize(
    ("font", "size", "digit"),
    [
        ("メイリオ", 9, 7),
        ("メイリオ", 10, 8),
        ("Meiryo UI", 9, 7),
        ("Meiryo UI", 10, 8),
        ("ＭＳ Ｐゴシック", 9, 6),
        ("ＭＳ Ｐゴシック", 10, 7),
        ("ＭＳ Ｐゴシック", 12, 8),
        ("游ゴシック", 9, 7),
        ("游ゴシック", 10, 7),
        ("Arial", 10, 7),
    ],
)
def test_measured_digit_widths_at_other_sizes(font, size, digit):
    from xml.etree import ElementTree as ET

    from excel_catalog_pipeline.adapters.cell_styles import StyleTable
    from excel_catalog_pipeline.adapters.drawing_grid import _digit_width

    styles = STYLES.replace("<font>", f'<font><name val="{font}"/><sz val="{size}"/>', 1)
    assert _digit_width(StyleTable(ET.fromstring(styles))) == digit


@pytest.mark.parametrize(
    ("scheme", "fonts", "digit"),
    [
        # Excel in Japanese takes the East Asian font of the theme for a theme font.
        ('<scheme val="minor"/>', '<a:ea typeface=""/><a:font script="Jpan" typeface="メイリオ"/>', 9),
        ('<scheme val="minor"/>', '<a:ea typeface="メイリオ"/><a:font script="Jpan" typeface="游ゴシック"/>', 9),
        ('<scheme val="minor"/>', '<a:ea typeface=""/>', 7),
        ("", '<a:ea typeface="メイリオ"/>', 7),
    ],
)
def test_theme_fonts_are_measured_in_their_japanese_font(scheme, fonts, digit):
    from xml.etree import ElementTree as ET

    from excel_catalog_pipeline.adapters.cell_styles import StyleTable
    from excel_catalog_pipeline.adapters.drawing_grid import _digit_width

    styles = STYLES.replace("<font>", f'<font><name val="Calibri"/>{scheme}', 1)
    theme = (
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>'
        f'<a:fontScheme><a:minorFont><a:latin typeface="Calibri"/>{fonts}</a:minorFont>'
        "</a:fontScheme></a:themeElements></a:theme>"
    )
    assert _digit_width(StyleTable(ET.fromstring(styles), ET.fromstring(theme))) == digit


def test_minus_one_offsets_are_cell_boundaries(tmp_path):
    drawing = (
        f"<twoCellAnchor>{marker('from', 1, 1, -1, -1)}{marker('to', 4, 5, -1, -1)}"
        f"{picture(1)}</twoCellAnchor>"
        f'<oneCellAnchor>{marker("from", 3, 5, -1, -1)}<ext cx="{W}" cy="{H}"/>'
        f"{picture(2)}</oneCellAnchor>"
    )
    _, result = render(book_with(tmp_path / "boundary.xlsx", drawing))
    assert result.texts["Data"].drawings == ["Image at B2:D5", "Image at D6"]
    assert "| — | B2:D6 |" in result.text
    first = records(result)["1"]
    assert first["width"] == 157.5 and first["height"] == 60


@pytest.mark.parametrize(
    ("grid", "start", "end", "expected"),
    [
        (
            GRID + '<cols><col min="1" max="2" hidden="1"/></cols>',
            (0, 0, 1, 0),
            (2, 3, 0, 0),
            "A1:B3",
        ),
        (GRID, (1, 0, 100, 200), (1, 3, 1, 0), "B1:B3"),
        (GRID, (0, 0, 0, H + 1), (2, 1, 0, 0), "A1:B1"),
        ('<sheetFormatPr defaultColWidth="bad"/>', (0, 0, 0, 0), (2, 3, 0, 0), "A1:B3"),
    ],
)
def test_two_cell_uses_saved_cells_even_without_size(tmp_path, grid, start, end, expected):
    drawing = (
        f"<twoCellAnchor>{marker('from', *start)}{marker('to', *end)}{picture(1)}</twoCellAnchor>"
    )
    _, result = render(book_with(tmp_path / "markers.xlsx", drawing, grid=grid))
    assert f"- Image at {expected}\n" in result.text and f"| — | {expected} |" in result.text
    obj = records(result)["1"]
    assert obj["range"] == expected and "width" not in obj and "height" not in obj


def alternate(choice, fallback=""):
    branch = f"<mc:Choice>{choice}</mc:Choice>" if choice is not None else ""
    return (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        f"{branch}<mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"
    )


def test_mapped_alternate_content_adds_no_objects(tmp_path):
    drawing = (
        anchor(alternate("<ink/>"), 1, 1, 2, 3)
        + alternate(anchor(picture(3), 5, 6), anchor(picture(4), 50, 60))
        + alternate(None, anchor("<slicer/>", 2, 8))
        + alternate(anchor(picture(6, 'hidden="1"'), 70, 70))
        + anchor("<graphicFrame><a:graphic/></graphicFrame>", 8, 2)
    )
    _, result = render(book_with(tmp_path / "wrapper.xlsx", drawing))
    assert "| — | B2:I9 |" in result.text
    assert not result.texts["Data"].drawings
    assert "drawings.jsonl" not in result.plan.files
    bad = alternate("<twoCellAnchor><ink/></twoCellAnchor>", anchor(picture(1), 0, 0))
    assert "| — | unknown |" in render(book_with(tmp_path / "bad.xlsx", bad))[1].text


def worksheet_object(kind, key, x, y):
    tag = "controlPr" if kind == "control" else "objectPr"

    def endpoint(name, col, row):
        return (
            f"<{name}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>"
            f"<xdr:row>{row}</xdr:row><xdr:rowOff>-1</xdr:rowOff></{name}>"
        )

    return (
        f'<{kind} shapeId="{key}"><{tag}><anchor xmlns:xdr="{DRAW}">'
        + endpoint("from", x, y)
        + endpoint("to", x + 2, y + 3)
        + f"</anchor></{tag}></{kind}>"
    )


@pytest.mark.parametrize("wrapped", [False, True])
def test_worksheet_controls_and_ole_anchors_without_drawing_part(tmp_path, wrapped):
    controls = (
        "<controls>"
        + alternate(worksheet_object("control", 1, 2, 2), '<control shapeId="1"/>')
        + "</controls>"
    )
    extra = (
        (alternate(controls) if wrapped else controls)
        + "<oleObjects>"
        + worksheet_object("oleObject", 2, 7, 8)
        + "</oleObjects>"
    )
    book = book_with(
        tmp_path / "controls.xlsx", extra=extra, cells='<row r="1"><c r="A1"><v>1</v></c></row>'
    )
    with zipfile.ZipFile(book) as archive:
        sheet = archive.read(SHEET).replace(b'<drawing r:id="draw"/>', b"")
    book.write_bytes(rewrite_package(book.read_bytes(), {SHEET: sheet}))
    info, result = render(book)
    assert result.texts["Data"].range_with_drawings == "A1:I11"
    assert not result.texts["Data"].drawings and "drawings.jsonl" not in result.plan.files
    if wrapped:
        assert info.sheet_inventory["1"].content_range is None
        assert "| unknown | A1:I11 |" in result.text


@pytest.mark.parametrize(("key", "expected"), [("1025", "B2:H12"), ("999", "unknown")])
def test_vml_fills_only_matching_control_or_ole_position(tmp_path, key, expected):
    extra = (
        f'<controls><control shapeId="{key}"/></controls><oleObjects>'
        '<oleObject shapeId="1026"/>'
        + worksheet_object("oleObject", 1027, 1, 1)
        + '</oleObjects><legacyDrawing r:id="vml"/>'
    )
    book = book_with(tmp_path / "legacy.xlsx", extra=extra)
    rel = "xl/worksheets/_rels/sheet1.xml.rels"
    with zipfile.ZipFile(book) as archive:
        rels = archive.read(rel).replace(
            b"</Relationships>",
            b'<Relationship Id="vml" Target="../drawings/data.vml"/></Relationships>',
        )
    vml = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"
     xmlns:o="urn:schemas-microsoft-com:office:office">
     <v:shape id="Button" o:spid="_x0000_s1025"><x:ClientData><x:Anchor>4,0,4,0,8,0,6,0</x:Anchor></x:ClientData></v:shape>
     <v:shape id="_x0000_s1026"><x:ClientData><x:Anchor>3,0,5,0,5,0,12,0</x:Anchor></x:ClientData></v:shape>
     <v:shape id="_x0000_s1027"><x:ClientData/></v:shape>
    </xml>"""
    book.write_bytes(
        rewrite_package(book.read_bytes(), {rel: rels, "xl/drawings/data.vml": vml.encode()})
    )
    _, result = render(book)
    assert f"| — | {expected} |" in result.text
    assert not result.texts["Data"].drawings
    assert len(result.texts["Data"].drawing_records) == 3


def test_compact_numbers_in_drawings_jsonl(tmp_path):
    drawing = (
        f'<oneCellAnchor>{marker("from", 0, 0)}<ext cx="2407973" cy="127001"/>'
        + picture(1, transform='<a:xfrm rot="740740"/>')
        + "</oneCellAnchor>"
    )
    _, result = render(book_with(tmp_path / "rounded.xlsx", drawing))
    obj = records(result)["1"]
    assert (obj["width"], obj["height"], obj["rotation"]) == (189.6, 10, 12.35)
    assert '"height":10,' in result.plan.files["drawings.jsonl"]


@pytest.mark.parametrize(
    ("drawing", "with_merge", "expected"),
    [
        ("", False, set()),
        (anchor(picture(1), 2, 2), False, {"Image at"}),
        (anchor(chart(1), 2, 2), True, {"Chart at", "merged cells"}),
        (
            anchor(shape(1, "A"), 0, 0) + anchor(shape(2, "B"), 1, 1) + anchor(edge(3, 1, 2), 0, 0),
            False,
            {"Connector"},
        ),
        (
            anchor(picture(1, 'hidden="1"'), 2, 2) + anchor(edge(2, 1, None), 0, 0),
            True,
            {"merged cells"},
        ),
    ],
)
def test_sheet_legend_only_for_emitted_lines(tmp_path, drawing, with_merge, expected):
    from excel_catalog_pipeline.export_layout import EXTRACTION_LEGEND, MARKS_LEGEND
    from excel_catalog_pipeline.sheet_layout import BLOCK

    # A cell containing a label, or an empty merge, must not trigger a legend.
    cells = '<row r="1"><c r="A1" t="str"><v>Connector: Image at Chart at B2:B4</v></c><c r="B1"><v>1</v></c></row>'
    merge = "B1:B4" if with_merge else "B2:B4"
    book = book_with(
        tmp_path / "legend.xlsx",
        drawing,
        cells=cells,
        extra=f'<mergeCells><mergeCell ref="{merge}"/></mergeCells>',
    )
    for marks in (True, False):
        _, result = render(book, marks=marks)
        block = next(m.group() for m in BLOCK.finditer(result.text) if m["name"] == "sheet-text-1")
        legend = next(line for line in block.splitlines() if line.startswith(EXTRACTION_LEGEND))
        assert legend.endswith(MARKS_LEGEND) == marks
        assert {
            name for name in ("merged cells", "Image at", "Chart at", "Connector") if name in legend
        } == expected
        if not expected:
            assert legend == EXTRACTION_LEGEND + (" " + MARKS_LEGEND if marks else "")
