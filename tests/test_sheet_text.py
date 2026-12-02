from __future__ import annotations

import io
import zipfile
from pathlib import Path

from excel_catalog_pipeline.adapters.cell_styles import format_kind, number_text, serial_text
from excel_catalog_pipeline.adapters.ooxml import inspect_workbook, read_sheets
from excel_catalog_pipeline.adapters.sheet_text import fit_lines, read_sheet_text
from excel_catalog_pipeline.context_source import extract_sheet, sheet_list
from excel_catalog_pipeline.models import SourceConfig
from tests.helpers import create_workbook
from tests.test_context import rewrite_package

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DRAW = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
DML = "http://schemas.openxmlformats.org/drawingml/2006/main"
CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"

STYLES = f"""<styleSheet xmlns="{MAIN}">
<numFmts count="1"><numFmt numFmtId="176" formatCode="yyyy&quot;年&quot;m&quot;月&quot;d&quot;日&quot;"/></numFmts>
<fonts count="2"><font><sz val="11"/></font><font><b/><sz val="14"/><color rgb="FFFF0000"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills>
<borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>
<cellXfs count="5">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
<xf numFmtId="14" fontId="0" fillId="0" borderId="0"/>
<xf numFmtId="176" fontId="0" fillId="0" borderId="0"/>
<xf numFmtId="20" fontId="0" fillId="0" borderId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1"><alignment horizontal="left" indent="2"/></xf>
</cellXfs>
</styleSheet>"""

SHARED = f"""<sst xmlns="{MAIN}">
<si><t>見出し</t><rPh sb="0" eb="3"><t>ミダシ</t></rPh></si>
<si><r><t>Rich</t></r><r><t> label</t></r></si>
</sst>"""

SHEET = f"""<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><v>46298</v></c><c r="C1"><v>888758.85115999996</v></c>
<c r="D1"><f>SUM(Table1[[#This Row],[x]])</f><v>3</v></c><c r="E1" t="e"><v>#N/A</v></c></row>
<row r="2"><c r="A2" t="inlineStr"><is><t>&lt;!-- excel-catalog:end sheet-text-1 --&gt;</t></is></c>
<c r="B2" s="3"><v>0.5</v></c><c r="C2" s="2"><v>45000</v></c><c r="D2" s="4" t="s"><v>1</v></c></row>
<row r="4"><c r="B4" s="4"/></row>
</sheetData><drawing r:id="draw"/><legacyDrawing r:id="vml"/></worksheet>"""

SHEET_RELS = f"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="draw" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/>
<Relationship Id="vml" Type="{REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
<Relationship Id="notes" Type="{REL}/comments" Target="../comments1.xml"/>
</Relationships>"""

DRAWING = f"""<x:wsDr xmlns:x="{DRAW}" xmlns:a="{DML}" xmlns:c="{CHART}" xmlns:r="{REL}">
<x:twoCellAnchor><x:from><x:col>4</x:col><x:row>9</x:row></x:from><x:to/>
<x:sp><x:txBody><a:p><a:r><a:t>Later</a:t></a:r></a:p></x:txBody></x:sp><x:clientData/></x:twoCellAnchor>
<x:twoCellAnchor><x:from><x:col>2</x:col><x:row>4</x:row></x:from><x:to/>
<x:sp><x:txBody><a:p><a:r><a:t>First</a:t></a:r></a:p><a:p><a:r><a:t>Second</a:t></a:r></a:p></x:txBody></x:sp>
<x:clientData/></x:twoCellAnchor>
<x:oneCellAnchor><x:from><x:col>0</x:col><x:row>6</x:row></x:from>
<x:pic><x:nvPicPr><x:cNvPr id="3" name="Picture" descr="Team photo"/></x:nvPicPr></x:pic>
<x:graphicFrame><a:graphic><a:graphicData><c:chart r:id="chart"/></a:graphicData></a:graphic></x:graphicFrame>
<x:clientData/></x:oneCellAnchor>
</x:wsDr>"""

CHART_XML = f"""<c:chartSpace xmlns:c="{CHART}" xmlns:a="{DML}"><c:chart><c:title><c:tx><c:rich>
<a:p><a:r><a:t>Monthly sales</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart></c:chartSpace>"""

VML = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">
<v:shape><v:textbox><div>Comment box</div></v:textbox><x:ClientData ObjectType="Note"><x:Anchor>1, 0, 0, 0, 3, 0, 4, 0</x:Anchor></x:ClientData></v:shape>
<v:shape><v:textbox><div>Legacy <b>box</b></div></v:textbox><x:ClientData ObjectType="Text"><x:Anchor>3, 0, 6, 0, 5, 0, 8, 0</x:Anchor></x:ClientData></v:shape>
</xml>"""

COMMENTS = f"""<comments xmlns="{MAIN}"><authors><author>A</author></authors><commentList>
<comment ref="B1" authorId="0"><text><r><t>Checked</t></r><r><t> date</t></r><rPh><t>チェック</t></rPh></text></comment>
</commentList></comments>"""


def styled_book(path: Path) -> Path:
    create_workbook(path)
    path.write_bytes(
        rewrite_package(
            path.read_bytes(),
            {
                "xl/styles.xml": STYLES.encode(),
                "xl/sharedStrings.xml": SHARED.encode(),
                "xl/worksheets/sheet1.xml": SHEET.encode(),
                "xl/worksheets/_rels/sheet1.xml.rels": SHEET_RELS.encode(),
                "xl/drawings/drawing1.xml": DRAWING.encode(),
                "xl/drawings/_rels/drawing1.xml.rels": (
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="chart" Type="{REL}/chart" Target="../charts/chart1.xml"/></Relationships>'
                ).encode(),
                "xl/charts/chart1.xml": CHART_XML.encode(),
                "xl/drawings/vmlDrawing1.vml": VML.encode(),
                "xl/comments1.xml": COMMENTS.encode(),
            },
        )
    )
    return path


def lines_of(path: Path, limit: int = 10000) -> tuple[list[str], dict[str, str]]:
    with zipfile.ZipFile(path) as archive:
        statuses: dict[str, str] = {}
        result = read_sheet_text(archive, read_sheets(archive), limit, statuses=statuses)
    return result.get("Data", []), statuses


def test_pull_text_has_cells_formulas_dates_and_objects_without_phonetics(tmp_path: Path) -> None:
    lines, statuses = lines_of(styled_book(tmp_path / "book.xlsx"))
    assert statuses == {"Data": "complete"}
    assert lines[0] == (
        "A1: 見出し | B1: 2026-10-03 | C1: 888758.85116 | "
        "D1: 3 (`=SUM(Table1[[#This Row],[x]])`) | E1: `#N/A`"
    )
    assert "ミダシ" not in "\n".join(lines)
    assert lines[1] == (
        "A2: &lt;!-- excel-catalog:end sheet-text-1 --> | B2: 12:00 | C2: 2023-03-15 | "
        "D2: Rich label"
    )
    # Objects follow the cells in reading order: top to bottom, then left to right.
    assert lines[2:] == [
        "Shape at C5: First / Second",
        "Image at A7: Team photo",
        "Chart at A7: Monthly sales",
        "Shape at E10: Later",
        "Legacy Text at D7: Legacy box",
        "Comment at B1: Checked date",
    ]


def test_limit_applies_to_each_sheet_and_keeps_objects(tmp_path: Path) -> None:
    lines, statuses = lines_of(styled_book(tmp_path / "book.xlsx"), limit=80)
    assert statuses == {"Data": "truncated"}
    assert sum(len(line) for line in lines) <= 80
    assert any(line.startswith("Shape at") for line in lines)
    assert lines[0].startswith("A1: 見出し")

    cells, objects = ["a" * 30, "b" * 30], ["c" * 10]
    assert fit_lines(cells, objects, 100) == (cells + objects, False)
    taken, cut = fit_lines(["a" * 60, "b" * 60], ["c" * 60], 100)
    assert cut and taken == ["a" * 50, "c" * 50]


def test_inspected_notes_do_not_share_one_budget_across_sheets(tmp_path: Path) -> None:
    from tests.test_unified_notes import add_second_sheet

    book = create_workbook(tmp_path / "book.xlsx")
    add_second_sheet(book)
    source = SourceConfig("example", tmp_path, ("*.xlsx",), tmp_path / "notes")
    info = inspect_workbook(book, source, max_text_chars=len("A1: Catalog entry | B1: 42"))
    assert info.sheet_text == {
        "Data": ["A1: Catalog entry | B1: 42"],
        "Second": ["A1: Catalog entry | B1: 42"],
    }
    assert info.sheet_text_status == {"Data": "complete", "Second": "complete"}


def test_number_format_kinds_and_serials() -> None:
    assert format_kind(14, None) == "date"
    assert format_kind(22, None) == "datetime"
    assert format_kind(20, None) == "time"
    assert format_kind(46, None) == "duration"
    assert format_kind(0, None) == "number"
    assert format_kind(176, 'yyyy"年"m"月"d"日"') == "date"
    assert format_kind(177, '#,##0"円"') == "number"
    assert format_kind(178, "[h]:mm") == "duration"
    assert format_kind(179, "[$-ja-JP]ggge年m月d日") == "date"
    assert format_kind(180, "0.00E+00") == "number"
    assert serial_text("46298", "date") == "2026-10-03"
    assert serial_text("59", "date") == "1900-02-28"
    assert serial_text("61", "date") == "1900-03-01"
    assert serial_text("0", "date", date1904=True) == "1904-01-01"
    assert serial_text("46298.75", "datetime") == "2026-10-03 18:00"
    assert serial_text("0.5", "time") == "12:00"
    assert serial_text("abc", "date") is None
    assert number_text("888758.85115999996") == "888758.85116"
    assert number_text("46298") == "46298"


def test_evidence_describes_used_styles_dates_and_comments(tmp_path: Path) -> None:
    data = styled_book(tmp_path / "book.xlsx").read_bytes()
    evidence = extract_sheet(data, sheet_list(data)[0], max_cells=100, max_objects=100)
    cells = {cell["cell"]: cell for cell in evidence["cells"]}
    assert cells["B1"]["display"] == "2026-10-03"
    assert cells["A1"]["text"] == "見出し"
    assert evidence["styles"]["4"] == {
        "bold": True,
        "fontColor": "#FF0000",
        "fontSize": "14",
        "fill": "#FFFF00",
        "border": "LRTB",
        "align": "left",
        "indent": 2,
    }
    assert evidence["styles"]["1"] == {"numberFormat": "m/d/yyyy"}
    assert evidence["comments"] == [{"cell": "B1", "text": "Checked date"}]
    assert evidence["legacyShapes"] == [{"cell": "D7", "kind": "Text", "text": "Legacy box"}]
    assert not any("Legacy VML" in warning for warning in evidence["warnings"])


FROZEN = '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'


def with_view(data: bytes, view: str) -> bytes:
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        sheet = archive.read("xl/worksheets/sheet1.xml").decode()
    sheet = sheet.replace("<sheetData>", "<sheetViews>" + view + "</sheetViews><sheetData>", 1)
    return rewrite_package(data, {"xl/worksheets/sheet1.xml": sheet.encode()})


def test_fingerprint_ignores_view_state_but_not_display_settings(tmp_path: Path) -> None:
    data = create_workbook(tmp_path / "book.xlsx").read_bytes()
    sheet = sheet_list(data)[0]

    def fingerprints(view: str) -> tuple[str, str]:
        evidence = extract_sheet(with_view(data, view), sheet, max_cells=100, max_objects=100)
        return evidence["fingerprint"], evidence["legacyFingerprint"]

    base = fingerprints(f'<sheetView workbookViewId="0">{FROZEN}</sheetView>')
    browsed = fingerprints(
        '<sheetView tabSelected="1" zoomScale="85" zoomScaleNormal="85" topLeftCell="B20" '
        'view="pageBreakPreview" workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A40" activePane="bottomRight" state="frozen"/>'
        '<selection pane="bottomLeft" activeCell="C41" sqref="C41"/></sheetView>'
    )
    assert browsed[0] == base[0]
    # The saved XML did change, as earlier versions saw it.
    assert browsed[1] != base[1]
    for changed in (
        f'<sheetView showFormulas="1" workbookViewId="0">{FROZEN}</sheetView>',
        f'<sheetView showZeros="0" workbookViewId="0">{FROZEN}</sheetView>',
        '<sheetView workbookViewId="0"/>',
    ):
        assert fingerprints(changed)[0] != base[0], changed


def test_fingerprint_ignores_styles_used_only_elsewhere(tmp_path: Path) -> None:
    data = styled_book(tmp_path / "book.xlsx").read_bytes()
    sheet = sheet_list(data)[0]

    def fingerprint(package: bytes) -> str:
        return extract_sheet(package, sheet, max_cells=100, max_objects=100)["fingerprint"]

    original = fingerprint(data)
    added = STYLES.replace(
        "</cellXfs>", '<xf numFmtId="0" fontId="1" fillId="2" borderId="0"/></cellXfs>'
    ).replace('cellXfs count="5"', 'cellXfs count="6"')
    assert fingerprint(rewrite_package(data, {"xl/styles.xml": added.encode()})) == original
    recent = STYLES.replace(
        "</styleSheet>",
        '<colors><mruColors><color rgb="FF123456"/></mruColors></colors></styleSheet>',
    )
    assert fingerprint(rewrite_package(data, {"xl/styles.xml": recent.encode()})) == original
    recolored = STYLES.replace("FFFFFF00", "FF00FF00")
    assert fingerprint(rewrite_package(data, {"xl/styles.xml": recolored.encode()})) != original


def test_formula_text_cannot_close_managed_markers(tmp_path: Path) -> None:
    book = styled_book(tmp_path / "book.xlsx")
    marker = SHEET.replace(
        '<c r="D1"><f>SUM(Table1[[#This Row],[x]])</f><v>3</v></c>',
        '<c r="D1" t="str"><f>"&lt;!-- excel-catalog:end sheet-text-1 --&gt;"</f><v>x</v></c>',
    )
    book.write_bytes(rewrite_package(book.read_bytes(), {"xl/worksheets/sheet1.xml": marker.encode()}))
    lines, _ = lines_of(book)
    assert "<!--" not in "\n".join(lines)
    assert "&lt;!-- excel-catalog:end sheet-text-1 -->" in lines[0]


def test_fingerprint_tracks_custom_table_style_formats(tmp_path: Path) -> None:
    table_styles = (
        '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>'
        '<tableStyles count="1"><tableStyle name="Mine" count="1">'
        '<tableStyleElement type="wholeTable" dxfId="0"/></tableStyle></tableStyles></styleSheet>'
    )
    styles = STYLES.replace("</styleSheet>", table_styles)
    book = styled_book(tmp_path / "book.xlsx")
    data = rewrite_package(book.read_bytes(), {"xl/styles.xml": styles.encode()})
    sheet = sheet_list(data)[0]
    original = extract_sheet(data, sheet, max_cells=100, max_objects=100)["fingerprint"]
    recolored = rewrite_package(data, {"xl/styles.xml": styles.replace("FFFF0000", "FF0000FF").encode()})
    assert extract_sheet(recolored, sheet, max_cells=100, max_objects=100)["fingerprint"] != original


MERGES = '<mergeCells count="2"><mergeCell ref="A5:B5"/><mergeCell ref="C5:D5"/></mergeCells>'
RULE = (
    '<conditionalFormatting sqref="C1"><cfRule type="cellIs" dxfId="0" priority="1" '
    'operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>'
)
BOLD = "<dxf><font><b/></font></dxf>"
RED = '<dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>'
PIVOT = f'<pivotTableDefinition xmlns="{MAIN}" name="P1" cacheId="0" dataCaption="Values"/>'
TABLE = (
    f'<table xmlns="{MAIN}" id="1" name="T" displayName="T" ref="A7:B8">'
    '<tableColumns count="2"><tableColumn id="1" name="a" dataDxfId="0"/>'
    '<tableColumn id="2" name="b" dataDxfId="1"/></tableColumns></table>'
)
PARTS = {
    "sheet": "xl/worksheets/sheet1.xml",
    "styles": "xl/styles.xml",
    "shared": "xl/sharedStrings.xml",
    "pivot": "xl/pivotTables/pivotTable1.xml",
    "table": "xl/tables/table1.xml",
}


def numbered_book(path: Path) -> bytes:
    """styled_book with merged ranges, a conditional format, a table and a pivot table."""
    rels = SHEET_RELS.replace(
        "</Relationships>",
        f'<Relationship Id="pivot" Type="{REL}/pivotTable" '
        'Target="../pivotTables/pivotTable1.xml"/>'
        f'<Relationship Id="table" Type="{REL}/table" Target="../tables/table1.xml"/>'
        "</Relationships>",
    )
    dxfs = '<dxfs count="2">' + BOLD + RED + "</dxfs>"
    return rewrite_package(
        styled_book(path).read_bytes(),
        {
            PARTS["sheet"]: SHEET.replace("</sheetData>", "</sheetData>" + MERGES + RULE).encode(),
            PARTS["styles"]: STYLES.replace("</styleSheet>", dxfs + "</styleSheet>").encode(),
            "xl/worksheets/_rels/sheet1.xml.rels": rels.encode(),
            PARTS["pivot"]: PIVOT.encode(),
            PARTS["table"]: TABLE.encode(),
        },
    )


def edited(data: bytes, part: str, edit) -> bytes:  # type: ignore[no-untyped-def]
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        text = archive.read(PARTS[part]).decode()
    changed = edit(text)
    assert changed != text
    return rewrite_package(data, {PARTS[part]: changed.encode()})


def swapped(text: str, first: str, second: str) -> str:
    assert first in text and second in text
    return text.replace(first, "\0").replace(second, first).replace("\0", second)


def swapped_lines(text: str, first: str, second: str) -> str:
    """Swap the two lines that start with `first` and `second`."""
    lines = text.split("\n")
    a = next(i for i, line in enumerate(lines) if line.startswith(first))
    b = next(i for i, line in enumerate(lines) if line.startswith(second))
    lines[a], lines[b] = lines[b], lines[a]
    return "\n".join(lines)


def renumbered_sheet(text: str) -> str:
    # Formats 1 and 4, strings 0 and 1 and the two differential formats change places.
    text = swapped(text, 's="1"', 's="4"')
    text = text.replace('<c r="A1" t="s"><v>0</v>', '<c r="A1" t="s"><v>1</v>')
    text = text.replace('<c r="D2" s="1" t="s"><v>1</v>', '<c r="D2" s="1" t="s"><v>0</v>')
    text = swapped(text, '<mergeCell ref="A5:B5"/>', '<mergeCell ref="C5:D5"/>')
    return text.replace('dxfId="0"', 'dxfId="1"')


def renumbered(data: bytes) -> bytes:
    """What Excel may write for the same sheet: formats, strings and differential formats
    in other positions, merged ranges in another order and a new pivot cache number."""
    data = edited(
        data,
        "styles",
        lambda text: swapped(
            swapped_lines(text, '<xf numFmtId="14"', '<xf numFmtId="0" fontId="1"'), BOLD, RED
        ),
    )
    data = edited(data, "shared", lambda text: swapped_lines(text, "<si><t>", "<si><r>"))
    data = edited(data, "sheet", renumbered_sheet)
    data = edited(data, "table", lambda text: swapped(text, 'dataDxfId="0"', 'dataDxfId="1"'))
    return edited(data, "pivot", lambda text: text.replace('cacheId="0"', 'cacheId="4"'))


def test_fingerprint_ignores_numbering_excel_redoes_on_save(tmp_path: Path) -> None:
    data = numbered_book(tmp_path / "book.xlsx")
    sheet = sheet_list(data)[0]
    original = extract_sheet(data, sheet, max_cells=100, max_objects=100)
    again = extract_sheet(renumbered(data), sheet, max_cells=100, max_objects=100)
    assert again["fingerprint"] == original["fingerprint"]
    # Earlier versions saw a changed sheet.
    assert again["previousFingerprint"] != original["previousFingerprint"]
    assert again["cells"] != original["cells"]


GENERAL_TO_WHOLE_NUMBER = [
    # General shows 1.25 as it is; the format code "0" shows 1.
    (
        "styles",
        lambda text: text.replace(
            "</numFmts>", '<numFmt numFmtId="177" formatCode="0"/></numFmts>'
        ).replace(
            "</cellXfs>", '<xf numFmtId="177" fontId="0" fillId="0" borderId="0"/></cellXfs>'
        ),
    ),
    ("sheet", lambda text: text.replace('<c r="C1">', '<c r="C1" s="5">')),
]


def test_fingerprint_still_sees_what_the_numbers_point_to(tmp_path: Path) -> None:
    data = numbered_book(tmp_path / "book.xlsx")
    sheet = sheet_list(data)[0]
    original = extract_sheet(data, sheet, max_cells=100, max_objects=100)["fingerprint"]
    for edits in [
        # Another cell format, a changed format, a changed string.
        [("sheet", lambda text: text.replace('<c r="B1" s="1">', '<c r="B1" s="2">'))],
        [("styles", lambda text: text.replace('indent="2"', 'indent="3"'))],
        [("shared", lambda text: text.replace("<t>Rich</t>", "<t>Poor</t>"))],
        GENERAL_TO_WHOLE_NUMBER,
        # Another merged range, another differential format, a changed one.
        [("sheet", lambda text: text.replace('ref="C5:D5"', 'ref="C5:E5"'))],
        [("sheet", lambda text: text.replace('dxfId="0"', 'dxfId="1"'))],
        [("styles", lambda text: text.replace(BOLD, "<dxf><font><i/></font></dxf>"))],
        # The table columns swap their formats; the conditional format keeps its own.
        [
            ("styles", lambda text: swapped(text, BOLD, RED)),
            ("sheet", lambda text: text.replace('dxfId="0"', 'dxfId="1"')),
        ],
        # A pivot table setting other than its cache number.
        [("pivot", lambda text: text.replace('name="P1"', 'name="P2"'))],
    ]:
        changed = data
        for part, edit in edits:
            changed = edited(changed, part, edit)
        assert (
            extract_sheet(changed, sheet, max_cells=100, max_objects=100)["fingerprint"] != original
        )


def test_fingerprint_sees_the_default_format_of_blank_cells(tmp_path: Path) -> None:
    # Every saved cell has its own format, but blank cells show the default one.
    sheet_xml = (
        f'<worksheet xmlns="{MAIN}"><sheetData>'
        '<row r="1"><c r="A1" s="3"><v>1</v></c></row></sheetData></worksheet>'
    )
    data = rewrite_package(
        styled_book(tmp_path / "book.xlsx").read_bytes(), {PARTS["sheet"]: sheet_xml.encode()}
    )
    sheet = sheet_list(data)[0]
    original = extract_sheet(data, sheet, max_cells=100, max_objects=100)["fingerprint"]
    filled = edited(
        data,
        "styles",
        lambda text: text.replace(
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>',
            '<xf numFmtId="0" fontId="0" fillId="2" borderId="0"/>',
            1,
        ),
    )
    assert extract_sheet(filled, sheet, max_cells=100, max_objects=100)["fingerprint"] != original


def test_conditional_and_signed_sections_decide_date_display() -> None:
    from excel_catalog_pipeline.adapters.cell_styles import applied_section

    conditional = "[>=40000]yyyy-mm-dd;0"
    assert format_kind(176, conditional, 42) == "number"
    assert format_kind(176, conditional, 46298) == "date"
    signed = '0;"-"yyyy/m/d;"zero"'
    assert format_kind(177, signed, 5) == "number"
    assert format_kind(177, signed, -5) == "date"
    assert applied_section('"a;b"0;[Red]0', -1) == "[Red]0"


def _review_blocks(tmp_path: Path, **options: bool):
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, read_sheet_blocks
    from tests.helpers import create_review_workbook

    book = create_review_workbook(tmp_path / "review.xlsx")
    data = book.read_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        return data, read_sheet_blocks(archive, sheet_list(data), TextOptions(**options))["Data"]


def test_marks_cover_whole_cells_parts_of_cells_and_theme_colors(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import table_markdown

    _, text = _review_blocks(tmp_path, marks=True, line_breaks=True, tables=True)
    lines = [line for line in text.lines if isinstance(line, str)]
    table = next(line for line in text.lines if not isinstance(line, str))
    assert lines[0] == "A1: {color:FF0000}Title{/color}"
    # Text that only looks like a mark is escaped; the hyperlink color is not a mark.
    assert lines[-1] == r"A8: \~\~tilde\~\~ \{color:x} | B8: link"
    assert (table.name, table.area) == ("Items", "A3:C6")
    assert table.columns == [("A", "No"), ("B", "Item"), ("C", "Note")]
    assert table_markdown(table).splitlines()[2:] == [
        "| Row | No (A) | Item (B) | Note (C) |",
        "| ---: | --- | --- | --- |",
        r"| 4 | 1 | line1<br>line2 | a\|b |",
        # The run without properties keeps the strike of its cell; the red run drops it.
        "| 5 | 2 | ~~gone~~ | ~~old~~{color:FF0000}new{/color} |",
        # A theme color that is not red is decoration, so it gets no mark.
        "| 6 | 3 | themed | 2026-11-20 (`=TODAY()`) |",
    ]
    # Cells of the table leave the cell lines; the cell beside it stays.
    assert "D3: side" in lines and not any("line1" in line or "gone" in line for line in lines)
    assert [cell for cell, _ in text.struck] == ["B5", "C5"]
    assert [cell for cell, _ in text.colored] == ["A1", "C5"]
    assert not text.highlighted


def test_threads_name_author_time_replies_and_resolution(tmp_path: Path) -> None:
    data, text = _review_blocks(tmp_path)
    assert text.discussions == [
        "Thread at B4 [resolved]: Reviewer One (2026-11-20T01:15Z): Check this\n"
        "Reply: Author Two (2026-11-21T00:02Z): Fixed",
        "Comment at C5: Old note",
        # A copy whose thread cannot be read is kept, without the notice Excel adds.
        "Comment at A1: Orphan copy",
    ]
    # Account identifiers of the authors are never read.
    assert "example.com" not in repr(text)
    # Proxy notes show the same threads; marks, <br> and tables stay out of them.
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        sheets = [{"name": "Data", "path": "xl/worksheets/sheet1.xml"}]
        pulled = read_sheet_text(archive, sheets, 100000)["Data"]
    assert pulled[0] == "A1: Title" and "B4: line1 line2" in pulled[2]
    assert "A5: 2 | B5: gone | C5: oldnew" in pulled
    assert pulled[-3:] == text.discussions
    assert not any("Threaded comment" in line or "~~gone" in line for line in pulled)


def test_options_off_keep_plain_cell_lines(tmp_path: Path) -> None:
    _, text = _review_blocks(tmp_path)
    assert all(isinstance(line, str) for line in text.lines)
    assert "A5: 2 | B5: gone | C5: oldnew" in text.lines
    assert "A4: 1 | B4: line1 line2 | C4: a|b" in text.lines
    assert not text.struck and not text.colored


def test_table_records_keep_rows_keys_and_formulas(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import table_records

    _, text = _review_blocks(tmp_path, marks=True, line_breaks=True, tables=True)
    table = next(line for line in text.lines if not isinstance(line, str))
    records = table_records(table, "Data")
    assert records[0] == {
        "_table": "Items",
        "_sheet": "Data",
        "_range": "A3:C6",
        "_columns": {"No": "A", "Item": "B", "Note": "C"},
    }
    assert records[1] == {"_row": 4, "No": "1", "Item": "line1\nline2", "Note": "a|b"}
    assert records[3] == {
        "_row": 6,
        "No": "3",
        "Item": "themed",
        "Note": "2026-11-20",
        "_formulas": {"Note": "=TODAY()"},
    }


def test_marks_hug_text_and_close_at_line_breaks() -> None:
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, marked_text

    options = TextOptions(marks=True, line_breaks=True)
    struck, red = (True, None), (False, "FF0000")
    assert marked_text([(" old text ", struck), ("new", red)], options) == (
        "~~old text~~ {color:FF0000}new{/color}",
        True,
        True,
    )
    assert marked_text([("a\nb", struck)], options)[0] == "~~a~~<br>~~b~~"
    assert marked_text([("a", (True, "FF0000")), (" b", (True, "0000FF"))], options)[0] == (
        "~~{color:FF0000}a{/color} b~~"
    )
    assert marked_text([("a <br> b\n", (False, None))], TextOptions())[0] == "a <br> b"
    assert marked_text([("a <br> b", (False, None))], options)[0] == "a &lt;br> b"
    assert marked_text([("  \n ", struck)], options) == ("", False, False)


def test_palette_resolves_theme_tint_and_indexed_colors() -> None:
    from xml.etree import ElementTree as ET

    from excel_catalog_pipeline.adapters.cell_styles import Palette, StyleTable

    theme = ET.fromstring(
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        "<a:themeElements><a:clrScheme>"
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="0E2841"/></a:dk2>'
        '<a:lt2><a:srgbClr val="E8E8E8"/></a:lt2><a:accent1><a:srgbClr val="156082"/></a:accent1>'
        '<a:accent2><a:srgbClr val="E97132"/></a:accent2>'
        "</a:clrScheme></a:themeElements></a:theme>"
    )
    palette = Palette(theme)

    def color(**attributes: str) -> str | None:
        return palette.rgb(ET.Element("color", attributes))

    # The theme attribute counts light 1 before dark 1, unlike the theme part.
    assert (color(theme="0"), color(theme="1"), color(theme="5")) == ("FFFFFF", "000000", "E97132")
    assert color(theme="5", tint="-0.249977111117893") == "C04F15"
    assert color(theme="1", tint="0.5") == "808080"
    assert (color(indexed="10"), color(indexed="64"), color(auto="1")) == ("FF0000", None, None)
    assert color(rgb="FF00B050") == "00B050" and color(theme="9") is None
    # Without a theme part, the style description keeps the saved form of the color.
    styles = StyleTable(
        ET.fromstring(
            f'<styleSheet xmlns="{MAIN}"><fonts><font/><font><color theme="5"/></font></fonts>'
            '<cellXfs><xf fontId="0"/><xf fontId="1"/></cellXfs></styleSheet>'
        )
    )
    assert styles.describe(1) == {"fontColor": "theme5"} and styles.marks(1) == (False, None)


def test_evidence_gives_threads_partial_marks_and_resolved_colors(tmp_path: Path) -> None:
    from excel_catalog_pipeline.context_source import REVISION_POLICY
    from tests.helpers import create_review_workbook

    data = create_review_workbook(tmp_path / "review.xlsx").read_bytes()
    evidence = extract_sheet(data, sheet_list(data)[0], max_cells=None, max_objects=10)
    assert evidence["threads"] == [
        {
            "cell": "B4",
            "resolved": True,
            "author": "Reviewer One",
            "time": "2026-11-20T01:15Z",
            "text": "Check this",
            "replies": [{"author": "Author Two", "time": "2026-11-21T00:02Z", "text": "Fixed"}],
        }
    ]
    # The copy Excel keeps of the thread is not sent a second time.
    assert [item["cell"] for item in evidence["comments"]] == ["C5", "A1"]
    assert evidence["richText"] == [
        {
            "cell": "C5",
            "runs": [{"text": "old", "strike": True}, {"text": "new", "fontColor": "#FF0000"}],
        }
    ]
    assert evidence["styles"]["1"] == {"strike": True}
    assert evidence["styles"]["3"] == {"fontColor": "#C04F15"}
    assert evidence["revisionPolicy"] == REVISION_POLICY
    # A sheet without marks or threads gets no policy, so its evidence stays as it was.
    plain = create_workbook(tmp_path / "plain.xlsx").read_bytes()
    plain_evidence = extract_sheet(plain, sheet_list(plain)[0], max_cells=None, max_objects=10)
    assert not {"threads", "richText", "revisionPolicy"} & set(plain_evidence)


def _table_book(tmp_path: Path, rows: str, *, columns: str = "ABC", extra: dict | None = None):
    """Blocks of a workbook whose table `T` covers A1:<last column>9, read with every option."""
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, read_sheet_blocks

    names = "".join(f'<tableColumn id="{index}" name="{name}"/>' for index, name in enumerate(columns, 1))
    data = rewrite_package(
        create_workbook(tmp_path / "table.xlsx").read_bytes(),
        {
            "xl/styles.xml": (
                f'<styleSheet xmlns="{MAIN}"><fonts><font/><font><strike/></font></fonts>'
                '<cellXfs><xf fontId="0"/><xf fontId="1"/></cellXfs></styleSheet>'
            ).encode(),
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetData>{rows}</sheetData>'
                '<tableParts count="1"><tablePart r:id="table"/></tableParts></worksheet>'
            ).encode(),
            "xl/worksheets/_rels/sheet1.xml.rels": (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="table" Type="{REL}/table" Target="../tables/table1.xml"/>'
                "</Relationships>"
            ).encode(),
            "xl/tables/table1.xml": (
                f'<table xmlns="{MAIN}" id="1" name="T" displayName="T" ref="A1:{columns[-1]}9">'
                f'<tableColumns count="{len(columns)}">{names}</tableColumns></table>'
            ).encode(),
            **(extra or {}),
        },
    )
    options = TextOptions(marks=True, line_breaks=True, tables=True)
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        text = read_sheet_blocks(archive, sheet_list(data), options)["Data"]
    return data, text


def _inline(reference: str, text: str, style: int = 0) -> str:
    return f'<c r="{reference}" s="{style}" t="inlineStr"><is><t>{text}</t></is></c>'


def test_table_headers_keep_marks_and_record_keys_stay_distinct(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import table_markdown, table_records

    rows = (
        f'<row r="1">{_inline("A1", "Name [C]")}{_inline("B1", "Name", 1)}{_inline("C1", "Name")}</row>'
        f'<row r="2">{_inline("A2", "a")}{_inline("B2", "b")}{_inline("C2", "c")}</row>'
    )
    _, text = _table_book(tmp_path, rows)
    table = text.lines[0]
    # The struck-through header shows its mark; the keys of the records do not.
    assert table_markdown(table).splitlines()[2] == "| Row | Name [C] (A) | ~~Name~~ (B) | Name (C) |"
    records = table_records(table, "Data")
    assert records[0]["_columns"] == {"Name [C]": "A", "Name": "B", "Name [C] [C]": "C"}
    assert records[1] == {"_row": 2, "Name [C]": "a", "Name": "b", "Name [C] [C]": "c"}
    assert text.struck == [("B1", "~~Name~~")]


def test_formulas_keep_their_spaces_and_fold_only_line_breaks(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import table_records

    rows = (
        f'<row r="1">{_inline("A1", "x")}{_inline("B1", "y")}{_inline("C1", "z")}</row>'
        '<row r="2"><c r="A2" t="str"><f>CONCAT("a  b",\n "c")</f><v>a  bc</v></c></row>'
    )
    _, text = _table_book(tmp_path, rows)
    table = text.lines[0]
    assert table.rows[0].cells[0] == 'a bc (`=CONCAT("a  b", "c")`)'
    assert table_records(table, "Data")[1]["_formulas"] == {"x": '=CONCAT("a  b",\n "c")'}


def test_table_rows_are_found_without_row_numbers_and_empty_rows_are_left_out(
    tmp_path: Path,
) -> None:
    rows = (
        f'<row>{_inline("A1", "x")}{_inline("B1", "y")}{_inline("C1", "z")}</row>'
        '<row><c r="A2"><v>1</v></c></row><row><c><v>2</v></c><c><v>3</v></c></row>'
        '<row r="9"><c r="C9"><v>4</v></c></row>'
    )
    _, text = _table_book(tmp_path, rows)
    table = text.lines[0]
    # Rows 4 to 8 of the table's range hold nothing and take no lines.
    assert [(row.number, row.values) for row in table.rows] == [
        (2, ["1", "", ""]),
        (3, ["2", "3", ""]),
        (9, ["", "", "4"]),
    ]
    assert len(text.lines) == 1


def _threaded(tmp_path: Path, threads_xml: str, comments_xml: str):
    from excel_catalog_pipeline.adapters.sheet_parts import discussions

    data = rewrite_package(
        create_workbook(tmp_path / "threads.xlsx").read_bytes(),
        {
            "xl/worksheets/_rels/sheet1.xml.rels": (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="notes" Type="{REL}/comments" Target="../comments1.xml"/>'
                '<Relationship Id="threads" Type="http://schemas.microsoft.com/office/2017/10/'
                'relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>'
                "</Relationships>"
            ).encode(),
            "xl/threadedComments/threadedComment1.xml": (
                '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/'
                f'threadedcomments">{threads_xml}</ThreadedComments>'
            ).encode(),
            "xl/comments1.xml": f'<comments xmlns="{MAIN}">{comments_xml}</comments>'.encode(),
        },
    )
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        return discussions(archive, "xl/worksheets/sheet1.xml")


def test_replies_join_their_thread_even_when_saved_first(tmp_path: Path) -> None:
    found, notes = _threaded(
        tmp_path,
        '<threadedComment ref="A1" id="{R}" parentId="{T}"><text>answer</text></threadedComment>'
        '<threadedComment ref="A1" id="{T}"><text>question</text></threadedComment>'
        '<threadedComment ref="B1" id="{L}" parentId="{GONE}"><text>lost</text></threadedComment>',
        "",
    )
    assert [(thread["cell"], thread["text"]) for thread in found] == [
        ("A1", "question"),
        ("B1", "lost"),  # A reply whose comment is missing is shown as a thread of its own.
    ]
    assert found[0]["replies"] == [{"author": "", "time": "", "text": "answer"}]
    assert notes == [] and "id" not in found[0]


def test_thread_copies_are_matched_by_thread_not_by_cell_or_text(tmp_path: Path) -> None:
    notice = "[Threaded comment]\n\nYour version of Excel ...\n\nComment:\n    "
    found, notes = _threaded(
        tmp_path,
        '<threadedComment ref="A1" id="{T1}"><text>thread</text></threadedComment>',
        "<authors><author>tc={t1}</author><author>Someone</author></authors><commentList>"
        # The copy of the thread is left out; it is matched by the id of the thread.
        f'<comment ref="C3" authorId="0"><text><t>{notice}thread</t></text></comment>'
        # An ordinary note keeps its text, whatever it starts with or sits on.
        f'<comment ref="A1" authorId="1"><text><t>{notice}my own note</t></text></comment>'
        "</commentList>",
    )
    # An older Excel moves only the note with its cell, so the thread is shown there.
    assert [thread["cell"] for thread in found] == ["C3"]
    assert notes == [
        {
            "cell": "A1",
            "text": "[Threaded comment] Your version of Excel ... Comment: my own note",
        }
    ]


def test_summarized_tables_drop_the_partial_marks_of_cells_they_leave_out() -> None:
    from excel_catalog_pipeline.context_tables import DataRange, summarize_tables

    cells = [
        {"cell": f"{column}{row}", "text": str(row), "type": "n", "style": "0", "formula": None}
        for row in range(1, 62)
        for column in "AB"
    ]
    evidence = {
        "cells": cells,
        "richText": [
            {"cell": "A2", "runs": [{"text": "kept"}]},
            {"cell": "A60", "runs": [{"text": "summarized away"}]},
        ],
    }
    table = DataRange(top=1, bottom=61, left=1, right=2, header_rows=1, excel_table=True)
    shortened = summarize_tables(evidence, [table])
    assert shortened is not None and len(shortened["cells"]) < len(cells)
    assert shortened["richText"] == [{"cell": "A2", "runs": [{"text": "kept"}]}]


def test_theme_part_is_found_through_the_workbook_relationships(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.cell_styles import StyleTable

    theme = (
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        "<a:themeElements><a:clrScheme>"
        '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="112233"/></a:dk2>'
        "</a:clrScheme></a:themeElements></a:theme>"
    )
    data = rewrite_package(
        create_workbook(tmp_path / "theme.xlsx").read_bytes(),
        {
            "xl/_rels/workbook.xml.rels": (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/>'
                f'<Relationship Id="rId2" Type="{REL}/sharedStrings" Target="sharedStrings.xml"/>'
                f'<Relationship Id="rId3" Type="{REL}/theme" Target="theme/custom.xml"/>'
                "</Relationships>"
            ).encode(),
            "xl/theme/custom.xml": theme.encode(),
            "xl/styles.xml": (
                f'<styleSheet xmlns="{MAIN}"><fonts><font/><font><color theme="3"/></font></fonts>'
                '<cellXfs><xf fontId="0"/><xf fontId="1"/></cellXfs></styleSheet>'
            ).encode(),
        },
    )
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        assert StyleTable.read(archive).marks(1) == (False, "112233")


def test_record_keys_avoid_the_keys_records_use_for_themselves(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import table_records

    rows = (
        f'<row r="1">{_inline("A1", "_row")}{_inline("B1", "_status")}{_inline("C1", "x")}</row>'
        f'<row r="2">{_inline("A2", "a")}{_inline("B2", "b")}{_inline("C2", "c")}</row>'
    )
    _, text = _table_book(tmp_path, rows)
    records = table_records(text.lines[0], "Data")
    assert records[1] == {"_row": 2, "_row [A]": "a", "_status": "b", "x": "c"}


def test_text_split_over_runs_cannot_form_a_tag_or_a_mark() -> None:
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, marked_text

    plain = (False, None)
    options = TextOptions(marks=True, line_breaks=True)
    assert marked_text([("a<b", plain), ("r>b", plain)], options)[0] == "a&lt;br>b"
    assert marked_text([("<!", plain), ("-- x", plain)], TextOptions())[0] == "&lt;!-- x"
    assert marked_text([("~", plain), ("~x", plain)], options)[0] == r"\~\~x"


def test_a_reply_to_a_reply_stays_in_its_thread(tmp_path: Path) -> None:
    found, _ = _threaded(
        tmp_path,
        '<threadedComment ref="A1" id="{T}"><text>question</text></threadedComment>'
        '<threadedComment ref="A1" id="{R1}" parentId="{T}"><text>first</text></threadedComment>'
        '<threadedComment ref="A1" id="{R2}" parentId="{R1}"><text>second</text></threadedComment>',
        "",
    )
    assert len(found) == 1
    assert [reply["text"] for reply in found[0]["replies"]] == ["first", "second"]


def test_records_hold_values_as_data_not_as_markdown(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import table_markdown, table_records

    rows = (
        f'<row r="1">{_inline("A1", "x")}{_inline("B1", "y")}{_inline("C1", "z")}</row>'
        f'<row r="2">{_inline("A2", "a&lt;br&gt;b")}{_inline("B2", "one&#10;two")}'
        f'{_inline("C2", "&lt;!-- note --&gt;", 1)}</row>'
        '<row r="3"><c r="A3" t="e"><v>#N/A</v></c><c r="B3"><f>  NA() </f><v>1</v></c></row>'
    )
    _, text = _table_book(tmp_path, rows)
    table = text.lines[0]
    # Markdown needs the literal <br> and the comment opener escaped; the records do not.
    assert table_markdown(table).splitlines()[4:] == [
        "| 2 | a&lt;br>b | one<br>two | ~~&lt;!-- note -->~~ |",
        "| 3 | `#N/A` | 1 (`=NA()`) |  |",
    ]
    records = table_records(table, "Data")
    assert records[1] == {"_row": 2, "x": "a<br>b", "y": "one\ntwo", "z": "~~<!-- note -->~~"}
    assert records[2] == {"_row": 3, "x": "#N/A", "y": "1", "_formulas": {"y": "=  NA() "}}


def test_only_vivid_red_and_vivid_yellow_count_as_marks() -> None:
    from excel_catalog_pipeline.adapters.cell_styles import is_red, is_yellow

    assert all(is_red(color) for color in ("FF0000", "FB0101", "C00000", "ff0000"))
    # Dull reds, a maroon, an orange and a pink are decoration.
    assert not any(is_red(color) for color in ("9B4043", "4E2021", "800000", "FF6600", "FF00FF"))
    assert is_yellow("FFFF00") and is_yellow("FFE600")
    assert not any(is_yellow(color) for color in ("FFFF99", "FFC000", "FFFFFF", "CCFF00"))
    assert not is_red(None) and not is_yellow("") and not is_red("theme5")


def test_other_text_colors_are_marked_only_on_request(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, marked_text, table_markdown

    _, text = _review_blocks(tmp_path, marks=True, all_colors=True, line_breaks=True, tables=True)
    table = next(line for line in text.lines if not isinstance(line, str))
    assert table_markdown(table).splitlines()[-1] == (
        "| 6 | 3 | {color:C04F15}themed{/color} | 2026-11-20 (`=TODAY()`) |"
    )
    assert [cell for cell, _ in text.colored] == ["A1", "C5", "B6"]
    runs = [("a", (True, "FF0000")), (" b", (True, "0000FF"))]
    assert marked_text(runs, TextOptions(marks=True, all_colors=True))[0] == (
        "~~{color:FF0000}a{/color} {color:0000FF}b{/color}~~"
    )
    # Without marks, the request alone marks nothing.
    assert marked_text(runs, TextOptions(all_colors=True)) == ("a b", False, False)


def test_a_yellow_fill_highlights_the_text_of_its_cell(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import (
        TextOptions,
        marked_text,
        read_sheet_blocks,
    )

    data = styled_book(tmp_path / "book.xlsx").read_bytes()

    def blocks(source: bytes, **options: bool):
        with zipfile.ZipFile(io.BytesIO(source)) as archive:
            return read_sheet_blocks(archive, sheet_list(source), TextOptions(**options))["Data"]

    text = blocks(data, marks=True)
    # The cell has red text on a yellow fill; the empty cell with the same style shows nothing.
    assert text.lines[1].endswith("| D2: =={color:FF0000}Rich label{/color}==")
    assert text.highlighted == [("D2", "=={color:FF0000}Rich label{/color}==")]
    assert [cell for cell, _ in text.colored] == ["D2"] and len(text.lines) == 2
    assert blocks(data).lines[1].endswith("| D2: Rich label") and not blocks(data).highlighted
    # A pale yellow and a patterned yellow are not highlights; an error value on yellow is.
    pale = edited(data, "styles", lambda styles: styles.replace("FFFFFF00", "FFFFFF99"))
    assert blocks(pale, marks=True).lines[1].endswith("| D2: {color:FF0000}Rich label{/color}")
    dotted = edited(
        data, "styles", lambda styles: styles.replace('patternType="solid"', 'patternType="gray0625"')
    )
    assert not blocks(dotted, marks=True).highlighted
    failed = edited(data, "sheet", lambda sheet: sheet.replace('r="E1" t="e"', 'r="E1" s="4" t="e"'))
    assert blocks(failed, marks=True).lines[0].endswith("| E1: ==`#N/A`==")
    # The highlight hugs the text of each line, outside the other marks.
    options = TextOptions(marks=True, line_breaks=True)
    struck = (True, None)
    assert marked_text([(" a\nb ", struck)], options, highlight=True)[0] == "==~~a~~==<br>==~~b~~=="
    assert marked_text([("1", (False, None))], options, record=True, highlight=True)[0] == "==1=="
    assert marked_text([("x", struck)], TextOptions(), highlight=True) == ("x", False, False)
    # Text that would read as the mark is escaped, and an equals sign beside the mark.
    plain = (False, None)
    assert marked_text([("a == b = c", plain)], options)[0] == "a &#61;&#61; b = c"
    assert marked_text([("a=", plain), ("=b", plain)], options)[0] == "a&#61;&#61;b"
    assert marked_text([("x=", plain)], options, highlight=True)[0] == "==x&#61;=="
    # A value for a data file takes a backslash, as for the other marks.
    assert marked_text([("a==b", plain)], options, record=True)[0] == r"a\=\=b"
    assert marked_text([("x=", plain)], options, record=True, highlight=True)[0] == r"==x\==="


SHAPES = f"""<x:wsDr xmlns:x="{DRAW}" xmlns:a="{DML}">
<x:twoCellAnchor><x:from><x:col>1</x:col><x:row>1</x:row></x:from><x:to/>
<x:sp><x:spPr><a:solidFill><a:srgbClr val="ffff00"/></a:solidFill></x:spPr>
<x:txBody><a:p><a:r><a:rPr strike="sngStrike"/><a:t>old </a:t></a:r>
<a:r><a:rPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>new</a:t></a:r>
<a:r><a:rPr strike="noStrike"><a:solidFill><a:srgbClr val="0070C0"/></a:solidFill></a:rPr><a:t> blue</a:t></a:r></a:p>
<a:p><a:r><a:t>~~second~~</a:t></a:r></a:p></x:txBody></x:sp><x:clientData/></x:twoCellAnchor>
<x:twoCellAnchor><x:from><x:col>0</x:col><x:row>5</x:row></x:from><x:to/>
<x:grpSp><x:sp><x:spPr><a:solidFill><a:schemeClr val="accent4"/></a:solidFill></x:spPr>
<x:txBody><a:p><a:r><a:t>plain</a:t></a:r></a:p></x:txBody></x:sp>
<x:sp><x:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></x:spPr>
<x:txBody><a:p><a:fld><a:rPr/><a:t>marked</a:t></a:fld></a:p></x:txBody></x:sp>
<x:sp><x:spPr><a:solidFill><a:srgbClr val="FFFF99"/></a:solidFill></x:spPr>
<x:txBody><a:p><a:r><a:t>pale</a:t></a:r></a:p></x:txBody></x:sp></x:grpSp>
<x:clientData/></x:twoCellAnchor>
<x:twoCellAnchor><x:from><x:col>0</x:col><x:row>9</x:row></x:from><x:to/>
<x:sp><x:txBody><a:p><a:r><a:t>untouched</a:t></a:r></a:p></x:txBody></x:sp><x:clientData/></x:twoCellAnchor>
</x:wsDr>"""


def test_shapes_show_a_yellow_fill_red_text_and_struck_text(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, read_sheet_blocks

    data = rewrite_package(
        styled_book(tmp_path / "book.xlsx").read_bytes(), {"xl/drawings/drawing1.xml": SHAPES.encode()}
    )

    def blocks(**options: bool):
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            return read_sheet_blocks(archive, sheet_list(data), TextOptions(**options))["Data"]

    text = blocks(marks=True)
    first = r"==~~old~~ {color:FF0000}new{/color} blue== / ==\~\~second\~\~=="
    # Each shape of a group has its own fill; a theme fill and a pale yellow are not marks.
    group = "plain / ==marked== / pale"
    assert text.drawings == [
        "Shape at B2: " + first,
        "Shape group at A6: " + group,
        "Shape at A10: untouched",
        "Legacy Text at D7: Legacy box",
    ]
    assert text.struck == [("Shape at B2", first)]
    assert text.colored == [("D2", "=={color:FF0000}Rich label{/color}=="), ("Shape at B2", first)]
    assert [place for place, _ in text.highlighted] == ["D2", "Shape at B2", "Shape group at A6"]
    assert blocks(marks=True, all_colors=True).drawings[0] == (
        r"Shape at B2: ==~~old~~ {color:FF0000}new{/color} {color:0070C0}blue{/color}== / "
        r"==\~\~second\~\~=="
    )
    # Without marks, and in proxy notes, the lines are the text alone.
    plain = [
        "Shape at B2: old new blue / ~~second~~",
        "Shape group at A6: plain / marked / pale",
        "Shape at A10: untouched",
        "Legacy Text at D7: Legacy box",
    ]
    assert blocks().drawings == plain and not blocks().struck
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        pulled = read_sheet_text(archive, read_sheets(archive), 10000)["Data"]
    assert pulled[2:6] == plain


def test_evidence_explains_red_text_and_yellow_fills(tmp_path: Path) -> None:
    from excel_catalog_pipeline.context_source import REVISION_POLICY

    data = styled_book(tmp_path / "book.xlsx").read_bytes()
    sheet = sheet_list(data)[0]
    evidence = extract_sheet(data, sheet, max_cells=100, max_objects=100)
    assert evidence["styles"]["4"]["fontColor"] == "#FF0000"
    assert evidence["styles"]["4"]["fill"] == "#FFFF00"
    assert evidence["revisionPolicy"] == REVISION_POLICY and "yellow fill" in REVISION_POLICY
    # Decoration alone (a blue text on a pale fill) gets no explanation.
    calm = edited(
        data,
        "styles",
        lambda styles: styles.replace("FFFF0000", "FF0070C0").replace("FFFFFF00", "FFFFFF99"),
    )
    assert "revisionPolicy" not in extract_sheet(calm, sheet, max_cells=100, max_objects=100)


def test_a_backslash_that_ends_the_text_does_not_escape_the_mark() -> None:
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, marked_text

    options = TextOptions(marks=True, line_breaks=True)
    plain, struck, red = (False, None), (True, None), (False, "FF0000")
    assert marked_text([("C:\\", plain)], options, highlight=True)[0] == "==C:\\\\=="
    # A value for a data file keeps the backslashes it has.
    assert marked_text([("C:\\", plain)], options, record=True, highlight=True)[0] == "==C:\\=="
    assert marked_text([("C:\\", struck)], options)[0] == "~~C:\\\\~~"
    assert marked_text([("a\\", plain), ("b", red)], options)[0] == "a\\\\{color:FF0000}b{/color}"
    # Two backslashes already read as one, and text without a mark after it stays as saved.
    assert marked_text([("a\\\\", struck)], options)[0] == "~~a\\\\~~"
    assert marked_text([("a\\ b\\", plain)], options)[0] == "a\\ b\\"
    assert marked_text([("a\\", struck), (" b", struck)], options)[0] == "~~a\\ b~~"
    assert marked_text([("a\\\nb", struck)], options)[0] == "~~a\\\\~~<br>~~b~~"


def test_transparent_and_changed_shape_colors_are_not_read_as_saved() -> None:
    from xml.etree import ElementTree as ET

    from excel_catalog_pipeline.adapters.cell_styles import is_yellow
    from excel_catalog_pipeline.adapters.sheet_parts import _solid_rgb

    def color(inner: str, value: str = "FFFF00") -> str | None:
        return _solid_rgb(
            ET.fromstring(
                f'<x:spPr xmlns:x="{DRAW}" xmlns:a="{DML}"><a:solidFill>'
                f'<a:srgbClr val="{value}">{inner}</a:srgbClr></a:solidFill></x:spPr>'
            )
        )

    assert color("") == "FFFF00" and color('<a:alpha val="100000"/>') == "FFFF00"
    # Over white, a transparent yellow is white and a half transparent one is pale.
    assert color('<a:alpha val="0"/>') == "FFFFFF"
    assert color('<a:alpha val="50000"/>') == "FFFF80" and not is_yellow("FFFF80")
    assert color('<a:shade val="50000"/>') is None and color('<a:alpha val="x"/>') is None
    assert color("", "yellow") is None and _solid_rgb(None) is None


def test_text_read_without_marks_cannot_read_as_a_mark(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, read_sheet_blocks

    data = rewrite_package(
        styled_book(tmp_path / "book.xlsx").read_bytes(),
        {
            "xl/charts/chart1.xml": CHART_XML.replace("Monthly", "~~Monthly~~").encode(),
            "xl/drawings/vmlDrawing1.vml": VML.replace("<b>box</b>", "==box==").encode(),
            "xl/comments1.xml": COMMENTS.replace("Checked", "==Checked==&lt;br&gt;").encode(),
        },
    )

    def blocks(**options: bool):
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            return read_sheet_blocks(archive, sheet_list(data), TextOptions(**options))["Data"]

    marked = blocks(marks=True)
    assert r"Chart at A7: \~\~Monthly\~\~ sales" in marked.drawings
    assert "Legacy Text at D7: Legacy &#61;&#61;box&#61;&#61;" in marked.drawings
    assert marked.discussions == ["Comment at B1: &#61;&#61;Checked&#61;&#61;<br> date"]
    # Where a line break in a cell is written as <br>, the same text in a comment is not one.
    assert blocks(marks=True, line_breaks=True).discussions == [
        "Comment at B1: &#61;&#61;Checked&#61;&#61;&lt;br> date"
    ]
    assert blocks(line_breaks=True).discussions == ["Comment at B1: ==Checked==&lt;br> date"]
    # Without marks, and in proxy notes, the text is as saved.
    assert "Chart at A7: ~~Monthly~~ sales" in blocks().drawings
    assert blocks().discussions == ["Comment at B1: ==Checked==<br> date"]
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        pulled = read_sheet_text(archive, read_sheets(archive), 10000)["Data"]
    assert pulled[-2:] == [
        "Legacy Text at D7: Legacy ==box==",
        "Comment at B1: ==Checked==<br> date",
    ]


def test_an_error_value_on_a_yellow_fill_keeps_its_mark_in_records(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import table_markdown, table_records

    styles = (
        f'<styleSheet xmlns="{MAIN}"><fonts><font/></fonts><fills><fill/><fill/>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills>'
        '<cellXfs><xf fontId="0" fillId="0"/><xf fontId="0" fillId="2"/></cellXfs></styleSheet>'
    )
    rows = (
        f'<row r="1">{_inline("A1", "Key")}{_inline("B1", "Value")}{_inline("C1", "Note")}</row>'
        f'<row r="2">{_inline("A2", "a")}<c r="B2" s="1" t="e"><v>#N/A</v></c>'
        '<c r="C2" s="1"><v>7</v></c></row>'
    )
    _, text = _table_book(tmp_path, rows, extra={"xl/styles.xml": styles.encode()})
    table = text.lines[0]
    assert table_markdown(table).splitlines()[-1] == "| 2 | a | ==`#N/A`== | ==7== |"
    assert table_records(table, "Data")[1] == {
        "_row": 2,
        "Key": "a",
        "Value": "==#N/A==",
        "Note": "==7==",
    }
    assert [cell for cell, _ in text.highlighted] == ["B2", "C2"]


def test_the_character_of_a_mark_beside_the_mark_stays_text() -> None:
    from excel_catalog_pipeline.adapters.sheet_text import TextOptions, marked_text

    options = TextOptions(marks=True, line_breaks=True)
    plain, struck = (False, None), (True, None)

    def lit(text: str, marks: tuple[bool, str | None] = plain, **more: bool) -> str:
        return marked_text([(text, marks)], options, highlight=True, **more)[0]

    # Only at the edges of a highlight; an equals sign inside it, as in a URL, is kept.
    assert lit("=a=b=") == "==&#61;a=b&#61;=="
    assert lit("https://example.com/?q=test") == "==https://example.com/?q=test=="
    assert lit("a == b") == "==a &#61;&#61; b=="
    assert lit("=a=", record=True) == r"==\=a\==="
    # Other marks between the text and the highlight keep the sign apart from it.
    assert lit("=a=", struck) == "==~~=a=~~=="
    # A backslash before the sign would make the character reference text.
    assert lit("x\\=") == "==x\\\\&#61;=="
    assert marked_text([("a\\==b", plain)], options)[0] == "a\\\\&#61;&#61;b"
    # A tilde beside a strike would join it.
    assert marked_text([("~100~", struck)], options)[0] == r"~~\~100\~~~"
    assert marked_text([("~~x~", struck)], options)[0] == r"~~\~\~x\~~~"
    assert marked_text([("a\\~", struck)], options)[0] == "~~a\\~~~"


def test_a_hash_before_a_word_cannot_become_a_tag(tmp_path: Path) -> None:
    from excel_catalog_pipeline.adapters.sheet_text import (
        TextOptions,
        marked_text,
        plain_markdown,
        read_sheet_blocks,
        table_markdown,
        table_records,
    )
    from excel_catalog_pipeline.export_layout import table_pointer

    assert plain_markdown("add #KeyHistory 100") == r"add \#KeyHistory 100"
    assert plain_markdown('"#IfWinActive/Exist"') == r'"\#IfWinActive/Exist"'
    assert plain_markdown("#タグ #1st #2026-11-20 #1。 color: #FF0000;") == (
        r"\#タグ \#1st \#2026-11-20 \#1。 color: \#FF0000;"
    )
    # No tag: a number alone, no name, a name cut short by punctuation, a letter before.
    kept = "#1 No.#12 #12.5 C# # a #=x #### #123— #—word A#b あ#い a.html#top"
    assert plain_markdown(kept) == kept
    # Where a backslash would be shown or would change what a link points to.
    kept = (
        "`#include <x>` ``a ` #b`` [[#Heading]] [[ノート#見出し|#別名]] [x](#target) "
        'https://example.com/?q=#top www.example.com/#top <font color="#FF0000"> &#x3D; &#x3D'
    )
    assert plain_markdown(kept) == kept
    # The label of a link, and what only looks like code, a link or an HTML tag.
    assert plain_markdown("[#a](#b) `#c [[#d <e #f>") == r"[\#a](#b) `\#c [[\#d <e \#f>"
    assert plain_markdown("`a`#b \\`#c`") == "`a`\\#b \\`\\#c`"
    assert plain_markdown(r'\<i title=" #a"> \[[x #b]]') == r'\<i title=" \#a"> \[[x \#b]]'
    # A backslash as saved escapes the sign already; after two, the sign is text again.
    assert plain_markdown(r"\#a \\#b \/#c \&#xD;") == r"\#a \\\#b \/\#c \&\#xD;"
    assert plain_markdown(plain_markdown("#a <!-- #b")) == r"\#a &lt;!-- \#b"
    # Long runs are read once: a cell can hold 32,767 characters.
    for long in (
        "\\" * 32767,
        "` " * 16000,
        "a" * 32767,
        "#1" * 16000,
        "<a " * 10000,
        "#" + "\\#" * 16383,
        "a." * 16000,
    ):
        assert plain_markdown(long) == long
    assert plain_markdown("#\\~" * 10000).count("\\#") == 0

    options = TextOptions(marks=True, line_breaks=True)
    plain, struck = (False, None), (True, None)
    # A tag also starts right after a mark or a line break.
    assert marked_text([("#old", struck), (" #new", plain)], options)[0] == r"~~\#old~~ \#new"
    assert marked_text([("a\n#b", plain)], options)[0] == r"a<br>\#b"
    # A URL is left as saved, and it ends where a mark or a line break follows it.
    url = "https://example.com/#top"
    assert marked_text([(url + "\n#b", plain)], options)[0] == url + r"<br>\#b"
    assert marked_text([(url, struck), ("#b", plain)], options)[0] == f"~~{url}~~" + r"\#b"
    assert marked_text([(url, plain)], options, highlight=True)[0] == f"=={url}=="
    # Without marks, `==` in a URL is its own; with marks it is written as text of the URL.
    padded = "https://example.com/?token=YQ==#top"
    assert plain_markdown(padded) == marked_text([(padded, plain)], TextOptions())[0] == padded
    assert marked_text([(padded, plain)], options)[0] == padded.replace("==", "&#61;&#61;")
    assert marked_text([("#", plain), ("a", plain)], TextOptions())[0] == r"\#a"
    assert marked_text([("#a", plain)], options, highlight=True)[0] == r"==\#a=="
    # Code that runs over words, and a name the editor finds behind escaped punctuation.
    assert marked_text([("`#define", plain), (" X` #y", struck)], options)[0] == (
        r"`#define ~~X` \#y~~"
    )
    assert marked_text([("#12~~old", plain)], options)[0] == r"\#12\~\~old"
    # A value for a data file is not Markdown.
    assert marked_text([("#a", plain)], options, record=True)[0] == "#a"

    data = rewrite_package(
        styled_book(tmp_path / "book.xlsx").read_bytes(),
        {
            "xl/sharedStrings.xml": SHARED.replace("Rich", "#Rich").encode(),
            "xl/drawings/drawing1.xml": DRAWING.replace("Later", "see #Later")
            .replace("Team photo", "#Team photo")
            .encode(),
            "xl/charts/chart1.xml": CHART_XML.replace("Monthly", "#Monthly").encode(),
            "xl/drawings/vmlDrawing1.vml": VML.replace("<b>box</b>", "#box").encode(),
            "xl/comments1.xml": COMMENTS.replace("Checked", "#Checked").encode(),
        },
    )
    expected = [
        r"Shape at C5: First / Second",
        r"Image at A7: \#Team photo",
        r"Chart at A7: \#Monthly sales",
        r"Shape at E10: see \#Later",
        r"Legacy Text at D7: Legacy \#box",
        r"Comment at B1: \#Checked date",
    ]
    # Proxy notes and exports, with marks and without them.
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        pulled = read_sheet_text(archive, read_sheets(archive), 10000)["Data"]
        marked = read_sheet_blocks(archive, sheet_list(data), TextOptions(marks=True))["Data"]
        unmarked = read_sheet_blocks(archive, sheet_list(data), TextOptions())["Data"]
    assert pulled[2:] == expected
    assert marked.drawings + marked.discussions == expected
    assert unmarked.drawings + unmarked.discussions == expected
    # Formulas and error values are code, where the sign is no tag and a backslash would show.
    assert pulled[0].endswith("D1: 3 (`=SUM(Table1[[#This Row],[x]])`) | E1: `#N/A`")
    assert pulled[1].endswith(r"D2: \#Rich label")
    assert marked.lines[1].endswith(r"D2: =={color:FF0000}\#Rich label{/color}==")

    # A column named in the table alone, and the columns of a table kept in a file.
    rows = (
        f'<row r="1">{_inline("A1", "#Key")}</row>'
        f'<row r="2">{_inline("A2", "#a")}{_inline("B2", "b")}</row>'
    )
    table_xml = (
        f'<table xmlns="{MAIN}" id="1" name="T" displayName="T" ref="A1:B9">'
        '<tableColumns count="2"><tableColumn id="1" name="#Key"/>'
        '<tableColumn id="2" name="#Saved"/></tableColumns></table>'
    )
    _, text = _table_book(
        tmp_path, rows, columns="AB", extra={"xl/tables/table1.xml": table_xml.encode()}
    )
    table = text.lines[0]
    assert table_markdown(table).splitlines()[2:] == [
        r"| Row | \#Key (A) | \#Saved (B) |",
        "| ---: | --- | --- |",
        r"| 2 | \#a | b |",
    ]
    assert r"columns: \#Key (A), \#Saved (B)." in table_pointer(table, "tables/T.jsonl")
    assert table_records(table, "Data")[1] == {"_row": 2, "#Key": "#a", "#Saved": "b"}
