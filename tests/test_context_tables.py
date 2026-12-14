from __future__ import annotations

from pathlib import Path

import pytest

import excel_catalog_pipeline.context_tables as tables_module
from excel_catalog_pipeline.context_source import SheetSkipError, extract_sheet, sheet_list
from excel_catalog_pipeline.context_tables import (
    HEAD_ROWS,
    LONG_ROWS,
    TAIL_ROWS,
    DataRange,
    Looks,
    fit_evidence,
    read_looks,
    read_tables,
    shortened_evidence,
    summarize_tables,
)
from excel_catalog_pipeline.models import ContextConfig
from tests.helpers import create_workbook
from tests.test_context import rewrite_package

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def text(cell: str, value: str) -> dict:
    return {"cell": cell, "text": value, "type": "inlineStr", "style": "0", "formula": None}


def number(cell: str, value: str, *, display: str | None = None, formula: str | None = None) -> dict:
    item = {"cell": cell, "text": value, "type": "n", "style": "0", "formula": formula}
    if display is not None:
        item["display"] = display
    return item


def ledger(rows: int) -> dict:
    """A header row over `rows` rows of dates, amounts and shops."""
    cells = [text("A1", "Date"), text("B1", "Amount"), text("C1", "Shop")]
    for index in range(rows):
        row = index + 2
        cells += [
            number(f"A{row}", str(45000 + index), display=f"2023-{index // 28 + 1:02d}-{index % 28 + 1:02d}"),
            number(f"B{row}", str(100 + index), formula="C1*2" if index == 0 else ""),
            text(f"C{row}", "Store" if index % 3 else "Market"),
        ]
    return {"sheet": "Data", "sheetId": "1", "cells": cells, "objects": [], "styles": {"0": {}}}


def without_package(monkeypatch: pytest.MonkeyPatch) -> None:
    """Let the tests give cells alone, without a workbook to read tables and fills from."""
    monkeypatch.setattr(tables_module, "read_tables", lambda data, part: [])
    monkeypatch.setattr(tables_module, "read_looks", lambda data, part: Looks())


def test_long_range_keeps_header_and_first_rows_and_summarizes_columns() -> None:
    evidence = ledger(60)
    result = summarize_tables(evidence, [])
    assert result is not None
    kept = {cell["cell"] for cell in result["cells"]}
    assert {"A1", "C1", "A2", f"C{HEAD_ROWS + 1}"} <= kept
    assert f"A{HEAD_ROWS + 2}" not in kept and "B61" not in kept
    assert len(result["cells"]) == 3 * (HEAD_ROWS + 1)
    summary = result["dataSummaries"][0]
    assert summary["range"] == "A1:C61"
    assert summary["headerRows"] == "A1:C1"
    assert summary["dataRows"] == 60
    assert summary["keptRows"] == f"2-{HEAD_ROWS + 1}"
    assert summary["summarizedRows"] == f"{HEAD_ROWS + 2}-61"
    date, amount, shop = summary["columns"]
    assert date["header"] == "Date" and date["types"] == {"date": 60}
    assert date["earliest"] == "2023-01-01" and date["latest"] == "2023-03-04"
    assert amount["min"] == "100" and amount["max"] == "159" and amount["last"] == "159"
    assert amount["formulas"] == 60 and amount["formulaExample"] == {"cell": "B2", "formula": "C1*2"}
    assert shop["distinct"] == 2 and shop["mostCommon"] == [["Store", 40], ["Market", 20]]
    assert "dataSummaryPolicy" in result
    # The full evidence is left as it was.
    assert len(evidence["cells"]) == 183


def test_notes_beside_a_range_and_sparse_columns_keep_their_cells() -> None:
    evidence = ledger(60)
    evidence["cells"] += [text("E30", "first note"), text("E40", "second note")]
    for row in (5, 20, 30, 45):
        evidence["cells"] += [text(f"D{row}", f"memo {row}"), number(f"F{row}", "1")]
    for row in range(1, 62):
        evidence["cells"].append(number(f"G{row}", str(row)))
    result = summarize_tables(evidence, [])
    assert result is not None
    kept = {cell["cell"] for cell in result["cells"]}
    assert {"E30", "E40", "D20", "D30", "D45", "F30"} <= kept
    assert "G30" not in kept and "A30" not in kept
    summary = result["dataSummaries"][0]
    assert summary["range"] == "A1:G61"
    assert [column["column"] for column in summary["columns"]] == ["A", "B", "C", "G"]


def test_distinct_values_are_counted_before_values_are_shortened() -> None:
    cells = [text("A1", "Key")] + [
        text(f"A{row}", "x" * 100 + str(row)) for row in range(2, 42)
    ]
    cells += [text("B1", "Count")] + [number(f"B{row}", str(row)) for row in range(2, 42)]
    result = summarize_tables({"cells": cells, "objects": []}, [])
    assert result is not None
    key = result["dataSummaries"][0]["columns"][0]
    assert key["distinct"] == 40 and "mostCommon" not in key
    assert len(key["last"]) == 80 and key["last"].endswith("…")


def test_text_written_down_a_column_is_never_summarized() -> None:
    cells = [text(f"A{row}", f"Note {row}: something to remember") for row in range(1, 61)]
    assert summarize_tables({"cells": cells, "objects": []}, []) is None


def test_ranges_beside_an_excel_table_are_found_too() -> None:
    cells = [text("A1", "Id")] + [number(f"A{row}", str(row)) for row in range(2, 61)]
    cells += [text("D1", "Amount"), text("E1", "Rate")]
    cells += [number(f"{column}{row}", str(row)) for row in range(2, 61) for column in "DE"]
    table = DataRange(1, 60, 1, 1, header_rows=1, table="Ids", names=["Id"], excel_table=True)
    result = summarize_tables({"cells": cells, "objects": []}, [table])
    assert result is not None
    assert [item["range"] for item in result["dataSummaries"]] == ["A1:A60", "D1:E60"]
    assert [column["column"] for column in result["dataSummaries"][1]["columns"]] == ["D", "E"]
    assert len(result["cells"]) == 33


def test_iso_dates_are_included_in_the_date_range() -> None:
    cells = [text("A1", "Day"), text("B1", "Count")]
    for index in range(40):
        row = index + 2
        cells.append({"cell": f"A{row}", "text": f"2024-02-{index % 28 + 1:02d}", "type": "d", "style": "0", "formula": None})
        cells.append(number(f"B{row}", str(index)))
    result = summarize_tables({"cells": cells, "objects": []}, [])
    assert result is not None
    day = result["dataSummaries"][0]["columns"][0]
    assert day["types"] == {"date": 40}
    assert (day["earliest"], day["latest"]) == ("2024-02-01", "2024-02-28")


def test_short_ranges_and_varied_rows_stay_whole() -> None:
    assert summarize_tables(ledger(HEAD_ROWS + 19), []) is None
    cells = [text(f"{'ABCDEFGH'[row % 8]}{row + 1}", "note") for row in range(80)]
    assert summarize_tables({"cells": cells, "objects": []}, []) is None


def test_excel_table_names_its_columns_and_keeps_cells_beside_it(tmp_path: Path) -> None:
    rows = "".join(
        f'<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}" t="inlineStr"><is><t>x{row % 2}</t></is></c>'
        + (f'<c r="D{row}" t="inlineStr"><is><t>side note</t></is></c>' if row == 30 else "")
        + "</row>"
        for row in range(2, 42)
    )
    data = rewrite_package(
        create_workbook(tmp_path / "book.xlsx").read_bytes(),
        {
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{MAIN}" xmlns:r="{RELS}"><sheetData>'
                '<row r="1"><c r="A1" t="inlineStr"><is><t>Id</t></is></c>'
                '<c r="B1" t="inlineStr"><is><t>Kind</t></is></c></row>'
                f"{rows}</sheetData><tableParts count=\"1\"><tablePart r:id=\"t1\"/></tableParts></worksheet>"
            ).encode(),
            "xl/worksheets/_rels/sheet1.xml.rels": (
                f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="t1" Type="{RELS}/table" Target="../tables/table1.xml"/></Relationships>'
            ).encode(),
            "xl/tables/table1.xml": (
                f'<table xmlns="{MAIN}" id="1" name="Table1" displayName="Orders" ref="A1:B41">'
                '<tableColumns count="2"><tableColumn id="1" name="Order id"/>'
                '<tableColumn id="2" name="Kind"/></tableColumns></table>'
            ).encode(),
        },
    )
    sheet = sheet_list(data)[0]
    tables = read_tables(data, sheet["part"])
    assert [(table.table, table.top, table.bottom, table.names) for table in tables] == [
        ("Orders", 1, 41, ["Order id", "Kind"])
    ]
    evidence = extract_sheet(data, sheet, max_cells=None, max_objects=10)
    result = summarize_tables(evidence, tables)
    assert result is not None
    summary = result["dataSummaries"][0]
    assert summary["table"] == "Orders" and summary["range"] == "A1:B41"
    assert [column["header"] for column in summary["columns"]] == ["Order id", "Kind"]
    kept = {cell["cell"] for cell in result["cells"]}
    assert "D30" in kept and "A30" not in kept


def statements(months: int, *, blank_rows: int = 1) -> dict:
    """Monthly blocks of a title, a header, five rows, two totals rows, then blank rows."""
    cells = []
    row = 1
    for month in range(months):
        cells.append(text(f"A{row}", f"Statement {month + 1}"))
        cells += [
            text(f"A{row + 1}", "Date"),
            text(f"B{row + 1}", "Amount"),
            text(f"C{row + 1}", "Shop"),
        ]
        row += 2
        for day in range(5):
            cells += [
                number(
                    f"A{row}",
                    str(45000 + month * 31 + day),
                    display=f"2023-{month + 1:02d}-{day + 1:02d}",
                ),
                number(f"B{row}", str(100 * (month + 1) + day)),
                text(f"C{row}", "Store" if day % 2 else "Market"),
            ]
            row += 1
        # Totals use other columns, so they form small blocks of their own.
        cells += [text(f"E{row}", "Total"), number(f"F{row}", str(500 * (month + 1)))]
        cells += [text(f"E{row + 1}", "Paid"), number(f"F{row + 1}", str(500 * (month + 1)))]
        row += 2 + blank_rows
    return {"sheet": "Cards", "sheetId": "1", "cells": cells, "objects": [], "styles": {"0": {}}}


def test_repeated_blocks_are_summarized_as_one_range_only_when_asked() -> None:
    evidence = statements(12)
    # No block is long enough on its own.
    assert summarize_tables(evidence, []) is None
    result = summarize_tables(evidence, [], repeated=True)
    assert result is not None
    summary = result["dataSummaries"][0]
    assert summary["range"] == "A2:C117" and summary["repeatedBlocks"] == 12
    assert summary["headerRows"] == "A2:C2" and summary["dataRows"] == 60
    # The first ten data rows span two blocks; the totals between them are not data.
    assert summary["keptRows"] == "3-7, 13-17"
    assert summary["summarizedRows"] == ", ".join(
        f"{3 + 10 * m}-{7 + 10 * m}" for m in range(2, 12)
    )
    date, amount, shop = summary["columns"]
    assert date["header"] == "Date" and date["types"] == {"date": 60}
    assert (date["earliest"], date["latest"]) == ("2023-01-01", "2023-12-05")
    assert amount["max"] == "1204" and shop["mostCommon"] == [["Market", 36], ["Store", 24]]
    assert "repeatedBlocks" in result["dataSummaryPolicy"]
    kept = {cell["cell"]: cell for cell in result["cells"]}
    # Titles, later headers and totals stay; data rows after the first ten do not.
    assert {"A1", "A11", "A12", "C17", "E18", "F19", "A111", "C112", "F119"} <= set(kept)
    assert not {"A23", "B27", "C117"} & set(kept)
    assert len(kept) == 12 + 36 + 30 + 48
    # Below the kept rows, through the last block, cells are text only, so the images
    # cover the first blocks. The last totals lie below the range and are drawn.
    assert {name for name, cell in kept.items() if cell.get("inImages") is False} == {
        name for name in kept if 18 <= int(name[1:]) <= 117
    }
    assert all("inImages" not in cell for cell in evidence["cells"])


def test_blocks_too_far_apart_are_not_one_range() -> None:
    # Title, two totals rows and blank rows lie between blocks.
    assert summarize_tables(statements(12, blank_rows=7), [], repeated=True) is not None
    assert summarize_tables(statements(12, blank_rows=8), [], repeated=True) is None


def with_ledger_below(evidence: dict) -> dict:
    """Add ledger(60) at A131:C191, 13 rows below the last block of statements(12)."""
    evidence["cells"] += [
        {**cell, "cell": cell["cell"][0] + str(int(cell["cell"][1:]) + 130)}
        for cell in ledger(60)["cells"]
    ]
    return evidence


def test_long_ranges_below_repeated_blocks_stay_ranges_of_their_own() -> None:
    # The same columns, but too far below the last block to be another block.
    result = summarize_tables(with_ledger_below(statements(12)), [], repeated=True)
    assert result is not None
    assert [(item["range"], item.get("repeatedBlocks")) for item in result["dataSummaries"]] == [
        ("A2:C117", 12),
        ("A131:C191", None),
    ]
    assert result["dataSummaries"][1]["keptRows"] == "132-141"


def test_tables_with_other_headers_are_not_one_range() -> None:
    def tables(headers: list[tuple[str, str]]) -> dict:
        cells = []
        for index, (key, value) in enumerate(headers):
            top = 1 + index * 14
            cells += [text(f"A{top}", key), text(f"B{top}", value)]
            for row in range(top + 1, top + 13):
                cells += [text(f"A{row}", f"{key} {row}"), number(f"B{row}", str(row))]
        return {"cells": cells, "objects": []}

    same = tables([("Item", "Price")] * 3)
    assert summarize_tables(same, [], repeated=True)["dataSummaries"][0]["repeatedBlocks"] == 3
    other = tables([("Item", "Price"), ("Sensor", "Temperature"), ("Task", "Minutes")])
    assert summarize_tables(other, [], repeated=True) is None


def test_titles_just_above_headers_are_not_headers() -> None:
    cells = []
    row = 1
    for month in range(12):
        # The title shares half the columns of the two-column header.
        cells += [text(f"A{row}", f"Month {month + 1}"), text(f"A{row + 1}", "Item")]
        cells.append(text(f"B{row + 1}", "Price"))
        for item in range(5):
            cells += [text(f"A{row + 2 + item}", f"Item {item}"), number(f"B{row + 2 + item}", "9")]
        row += 8
    result = summarize_tables({"cells": cells, "objects": []}, [], repeated=True)
    assert result is not None
    summary = result["dataSummaries"][0]
    assert summary["repeatedBlocks"] == 12 and summary["dataRows"] == 60
    assert summary["range"] == "A2:B95" and summary["headerRows"] == "A2:B2"
    assert [column["header"] for column in summary["columns"]] == ["Item", "Price"]


def test_totals_between_many_blocks_stay_cells() -> None:
    # Sixteen pairs of totals rows repeat too, but lie between the statement blocks.
    result = summarize_tables(statements(16), [], repeated=True)
    assert result is not None
    assert [item["range"] for item in result["dataSummaries"]] == ["A2:C157"]
    kept = {cell["cell"] for cell in result["cells"]}
    assert {"E138", "F138", "F139"} <= kept


def test_tables_beside_repeated_blocks_keep_their_images() -> None:
    evidence = statements(12)
    evidence["cells"] += [text("H30", "Id"), text("I30", "Kind")]
    for row in range(31, 91):
        evidence["cells"] += [number(f"H{row}", str(row)), text(f"I{row}", "x")]
    side = DataRange(
        30, 90, 8, 9, header_rows=1, table="Side", names=["Id", "Kind"], excel_table=True
    )
    result = summarize_tables(evidence, [side], repeated=True)
    assert result is not None
    kept = {cell["cell"]: cell for cell in result["cells"]}
    assert {"H30", "H31", "I40"} <= set(kept) and "H41" not in kept
    assert all("inImages" not in kept[name] for name in ("H30", "H31", "I40"))
    assert kept["E28"]["inImages"] is False


def test_cells_beside_block_rows_keep_their_images_but_rows_between_do_not() -> None:
    evidence = statements(12)
    # K44:L45 sits beside the data rows of the fifth block; K49 between two blocks.
    evidence["cells"] += [text("K44", "Memo"), number("L44", "1"), number("K45", "2")]
    evidence["cells"].append(text("K49", "Between"))
    result = summarize_tables(evidence, [], repeated=True)
    assert result is not None
    kept = {cell["cell"]: cell for cell in result["cells"]}
    assert all("inImages" not in kept[name] for name in ("K44", "L44", "K45"))
    assert kept["K49"]["inImages"] is False and kept["A41"]["inImages"] is False


def test_fit_summarizes_repeated_blocks_only_when_long_ranges_are_not_enough(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    without_package(monkeypatch)
    fitted = fit_evidence(ledger(60), b"", {"part": ""}, ContextConfig(max_cells=50))
    assert "repeatedBlocks" not in fitted["dataSummaries"][0]
    fitted = fit_evidence(statements(12), b"", {"part": ""}, ContextConfig(max_cells=200))
    assert fitted["dataSummaries"][0]["repeatedBlocks"] == 12
    with pytest.raises(SheetSkipError, match="still does not fit"):
        fit_evidence(statements(12), b"", {"part": ""}, ContextConfig(max_cells=100))
    shorter = shortened_evidence(statements(12), b"", {"part": ""}, ContextConfig())
    assert shorter is not None and shorter["dataSummaries"][0]["repeatedBlocks"] == 12


def test_text_only_cells_are_not_measured_for_images() -> None:
    from types import SimpleNamespace

    from excel_catalog_pipeline.context_render import _cell_boxes

    def area(address: str) -> SimpleNamespace:
        hidden = SimpleNamespace(Hidden=False)
        return SimpleNamespace(
            EntireRow=hidden,
            EntireColumn=hidden,
            MergeCells=False,
            Left=0,
            Top=0,
            Width=10,
            Height=10,
            Text=address,
        )

    cells = [number("A1", "1"), {**number("A2", "2"), "inImages": False}]
    assert len(_cell_boxes(SimpleNamespace(Range=area), cells)) == 1
    assert cells[0]["displayText"] == "A1" and "boundsPoints" not in cells[1]


def test_fit_shortens_long_ranges_within_the_limits_and_more_over_them(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    without_package(monkeypatch)
    # Less than LONG_ROWS data rows: the full evidence, while it fits.
    evidence = ledger(LONG_ROWS - 1)
    assert fit_evidence(evidence, b"", {"part": ""}, ContextConfig()) is evidence
    fitted = fit_evidence(evidence, b"", {"part": ""}, ContextConfig(max_cells=50))
    assert fitted["dataSummaries"][0]["keptRows"] == f"2-{HEAD_ROWS + 1}"
    # A long range is shortened although the sheet fits, with its last rows kept.
    evidence = ledger(60)
    fitted = fit_evidence(evidence, b"", {"part": ""}, ContextConfig())
    assert fitted["dataSummaries"][0]["keptRows"] == "2-11, 59-61"
    assert len(fitted["cells"]) == 3 * (1 + HEAD_ROWS + TAIL_ROWS)
    # The last rows are given up when the sheet fits only without them.
    fitted = fit_evidence(evidence, b"", {"part": ""}, ContextConfig(max_cells=35))
    assert fitted["dataSummaries"][0]["keptRows"] == "2-11" and len(fitted["cells"]) == 33
    with pytest.raises(SheetSkipError, match="still does not fit"):
        fit_evidence(evidence, b"", {"part": ""}, ContextConfig(max_cells=10))
    with pytest.raises(SheetSkipError, match=r"max_cells \(10\); no content was truncated$"):
        fit_evidence(ledger(5), b"", {"part": ""}, ContextConfig(max_cells=10))


def test_each_stronger_summary_is_offered_once(monkeypatch: pytest.MonkeyPatch) -> None:
    without_package(monkeypatch)
    monkeypatch.setattr(tables_module, "extract_sheet", lambda *args, **kwargs: ledger(60))
    careful = shortened_evidence(ledger(60), b"", {"part": ""}, ContextConfig())
    assert careful is not None and careful["dataSummaries"][0]["keptRows"] == "2-11, 59-61"
    short = shortened_evidence(careful, b"", {"part": ""}, ContextConfig())
    assert short is not None and short["dataSummaries"][0]["keptRows"] == "2-11"
    # Read again, the sheet has no repeated blocks to summarize instead.
    assert shortened_evidence(short, b"", {"part": ""}, ContextConfig()) is None
    assert shortened_evidence(ledger(5), b"", {"part": ""}, ContextConfig()) is None


def test_rows_a_summary_would_lose_stay_as_text() -> None:
    evidence = ledger(100)
    cells = {cell["cell"]: cell for cell in evidence["cells"]}
    evidence["styles"] = {
        "0": {},
        "1": {"strike": True},
        "2": {"fontColor": "#FF0000"},
        "3": {"fill": "#FFFF00"},
        "4": {"fill": "#DDEBF7", "bold": True},
    }
    for name, style in {"C20": "1", "B30": "2", "A40": "3", "B45": "4"}.items():
        cells[name]["style"] = style
    evidence["richText"] = [
        {"cell": "C50", "runs": [{"text": "Sto"}, {"text": "re", "strike": True}]}
    ]
    evidence["comments"] = [{"cell": "B55", "text": "Check this amount"}]
    evidence["threads"] = [{"cell": "A60", "comments": []}]
    cells["C65"]["text"] = "この金額は、翌月の請求とまとめて処理する予定です"
    cells["C70"]["text"] = "Paid together with the order of next month"
    cells["C75"]["text"] = "https://example.com/a/rather/long/address/without/words"
    # A value in a column that has few, and a note to the side of the range.
    evidence["cells"] += [text("D80", "late"), text("F85", "side note")]
    evidence["cells"] += [number(f"E{row}", "1") for row in range(2, 102)]
    result = summarize_tables(evidence, [], careful=True)
    assert result is not None
    summary = result["dataSummaries"][0]
    assert summary["textRows"] == "20, 30, 40, 50, 55, 60, 65, 70, 80"
    assert summary["keptRows"] == "2-11, 99-101"
    assert summary["summarizedRows"].startswith("12-19, 21-29")
    assert "textRows" in result["dataSummaryPolicy"]
    marks = {item["column"]: item.get("marks") for item in summary["columns"]}
    assert marks["C"] == {"strike": {"cells": 2, "rows": "20, 50"}}
    assert marks["B"] == {"red": {"cells": 1, "rows": "30"}}
    assert marks["A"] == {"yellow": {"cells": 1, "rows": "40"}}
    kept = {cell["cell"]: cell for cell in result["cells"]}
    assert {"A20", "B20", "C20", "E20", "D80", "A80"} <= set(kept)
    assert not {"A45", "C75", "A85"} & set(kept)
    # Those rows are not drawn, so they cost no image; the side note still is.
    assert {name for name, cell in kept.items() if cell.get("inImages") is False} == {
        f"{column}{row}" for row in (20, 30, 40, 50, 55, 60, 65, 70, 80) for column in "ABCE"
    } | {"D80"}
    assert result["richText"] == evidence["richText"] and "1" in result["styles"]
    assert "textRows" not in summarize_tables(evidence, [])["dataSummaries"][0]


def test_a_rarely_filled_column_under_the_header_belongs_to_the_range() -> None:
    evidence = ledger(100)
    evidence["cells"] += [text("D1", "Remarks"), text("D60", "late"), text("F70", "side note")]
    result = summarize_tables(evidence, [], careful=True)
    assert result is not None
    summary = result["dataSummaries"][0]
    assert summary["range"] == "A1:D101" and summary["textRows"] == "60"
    kept = {cell["cell"]: cell for cell in result["cells"]}
    # The row of the remark stays with it, and neither costs an image; the side note does.
    assert all(kept[f"{column}60"]["inImages"] is False for column in "ABCD")
    assert "inImages" not in kept["F70"]


def test_a_look_most_of_a_column_shares_is_not_a_mark() -> None:
    evidence = ledger(100)
    evidence["styles"] = {"0": {}, "1": {"fontColor": "#FF0000"}}
    for cell in evidence["cells"]:
        if cell["cell"].startswith("B"):
            cell["style"] = "1"
    result = summarize_tables(evidence, [], careful=True)
    assert result is not None
    summary = result["dataSummaries"][0]
    assert "textRows" not in summary
    assert summary["columns"][1]["marks"] == {"red": {"cells": 100, "rows": "2-101"}}


def test_a_range_of_sentences_keeps_all_rows_and_saves_only_images() -> None:
    cells = [text("A1", "No"), text("B1", "Requirement")]
    for row in range(2, 82):
        cells += [number(f"A{row}", str(row - 1))]
        cells += [text(f"B{row}", f"利用者は、画面から{row}番目の条件を指定して受注を検索できること")]
    evidence = {"cells": cells, "objects": []}
    result = summarize_tables(evidence, [], careful=True)
    assert result is not None
    summary = result["dataSummaries"][0]
    assert summary["textRows"] == "12-78" and summary["columns"] == []
    assert "summarizedRows" not in summary
    assert [cell["cell"] for cell in result["cells"]] == [cell["cell"] for cell in cells]
    drawn = [cell["cell"] for cell in result["cells"] if "inImages" not in cell]
    assert len(drawn) == 2 * (1 + HEAD_ROWS + TAIL_ROWS) and "B81" in drawn


def test_a_range_painted_row_by_row_stays_whole() -> None:
    evidence = ledger(60)
    bars = {row: {5 + row % 7: "#5B9BD5"} for row in range(2, 62)}
    assert summarize_tables(evidence, [], careful=True, looks=lambda: Looks(bars)) is None
    # A column or a whole block in one color says nothing about single rows.
    shaded = {row: {5: "#DDDDDD", 6: "#DDDDDD"} for row in range(2, 62)}
    assert summarize_tables(evidence, [], careful=True, looks=lambda: Looks(shaded)) is not None
    # Colored blanks of a column that has values do not make a chart.
    blanks = {row: {3: "#FFFF00"} for row in range(20, 25)}
    assert summarize_tables(evidence, [], careful=True, looks=lambda: Looks(blanks)) is not None


def test_painted_cells_are_those_with_a_fill_and_no_value(tmp_path: Path) -> None:
    fill = '<fill><patternFill patternType="solid"><fgColor rgb="FF5B9BD5"/></patternFill></fill>'
    data = rewrite_package(
        create_workbook(tmp_path / "book.xlsx").read_bytes(),
        {
            "xl/styles.xml": (
                f'<styleSheet xmlns="{MAIN}"><fonts><font/></fonts>'
                f"<fills><fill/><fill/>{fill}</fills><borders><border/></borders>"
                '<cellXfs><xf/><xf fillId="2" applyFill="1"/></cellXfs></styleSheet>'
            ).encode(),
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{MAIN}"><sheetData>'
                '<row r="1"><c r="A1" s="1"><v>1</v></c><c r="B1" s="1"/><c r="C1"/></row>'
                '<row r="3" hidden="1"><c r="C3" s="1"/></row></sheetData></worksheet>'
            ).encode(),
        },
    )
    looks = read_looks(data, sheet_list(data)[0]["part"])
    assert looks.painted == {1: {2: "#5B9BD5"}, 3: {3: "#5B9BD5"}}
    assert looks.hidden_rows == {3}


def test_bars_count_with_milestones_but_not_beside_another_table() -> None:
    evidence = ledger(60)
    evidence["styles"] = {"0": {}, "1": {"fill": "#EEEEEE"}}
    # A milestone in the column of the bars.
    evidence["cells"].append(text("E30", "★"))
    bars = {row: {5: "#5B9BD5"} for row in range(10, 25)}
    assert summarize_tables(evidence, [], careful=True, looks=lambda: Looks(bars)) is None
    # One colored cell far to the side belongs to something else.
    aside = {25: {20: "#5B9BD5"}}
    assert summarize_tables(evidence, [], careful=True, looks=lambda: Looks(aside)) is not None
    # Banded rows color their blanks like their values.
    for cell in evidence["cells"]:
        if int(cell["cell"][1:]) % 2:
            cell["style"] = "1"
    bands = {row: {4: "#EEEEEE"} for row in range(3, 62, 2)}
    assert summarize_tables(evidence, [], careful=True, looks=lambda: Looks(bands)) is not None


def test_a_range_whose_kept_rows_are_hidden_stays_whole() -> None:
    hidden = {*range(1, 12), 59, 60, 61}
    evidence = ledger(60)
    shown = summarize_tables(evidence, [], careful=True, looks=lambda: Looks({}, hidden))
    assert shown is None
    hidden.remove(1)
    assert summarize_tables(evidence, [], careful=True, looks=lambda: Looks({}, hidden)) is not None


def test_sparse_values_of_a_very_long_range_stay_with_their_rows() -> None:
    evidence = ledger(1000)
    evidence["cells"] += [text("D1", "Code")] + [text(f"D{row}", "X1") for row in range(20, 520, 20)]
    result = summarize_tables(evidence, [], careful=True)
    assert result is not None
    assert {"A40", "D40"} <= {cell["cell"] for cell in result["cells"]}
    assert [item["column"] for item in result["dataSummaries"][0]["columns"]] == ["A", "B", "C"]


def test_struck_through_rows_stay_even_when_they_are_most() -> None:
    evidence = ledger(100)
    evidence["styles"] = {"0": {}, "1": {"strike": True}}
    for cell in evidence["cells"]:
        if 10 < int(cell["cell"][1:]) < 80:
            cell["style"] = "1"
    result = summarize_tables(evidence, [], careful=True)
    assert result is not None and len(result["cells"]) == len(evidence["cells"])


def test_parts_that_undo_the_strike_of_a_cell_are_not_marks() -> None:
    evidence = ledger(60)
    evidence["styles"] = {"0": {}, "1": {"strike": True, "fill": "#FFFF00"}}
    next(cell for cell in evidence["cells"] if cell["cell"] == "C30")["style"] = "1"
    evidence["richText"] = [{"cell": "C30", "runs": [{"text": "Store"}]}]
    result = summarize_tables(evidence, [], careful=True)
    assert result is not None
    assert result["dataSummaries"][0]["columns"][2]["marks"] == {"yellow": {"cells": 1, "rows": "30"}}


def test_a_header_does_not_widen_a_range_over_another_table() -> None:
    evidence = ledger(100)
    evidence["cells"] += [text("D1", "Remarks"), text("E1", "Other")]
    evidence["cells"] += [number(f"E{row}", str(row)) for row in range(40, 56)]
    side = DataRange(39, 55, 5, 5, header_rows=1, table="Side", names=["x"], excel_table=True)
    result = summarize_tables(evidence, [side], careful=True)
    assert result is not None
    assert [item["range"] for item in result["dataSummaries"]] == ["A1:D101"]
    assert all("inImages" not in c for c in result["cells"] if c["cell"].startswith("E"))


def test_evidence_that_summaries_would_lengthen_is_used_as_it_is(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    without_package(monkeypatch)
    table = DataRange(1, 51, 1, 9, header_rows=1, table="T", names=list("abcdefghi"), excel_table=True)
    monkeypatch.setattr(tables_module, "read_tables", lambda data, part: [table])
    evidence = {"cells": [text(f"{'ABCDEFGHI'[row % 9]}{row}", "x") for row in range(2, 52)]}
    size = len(tables_module.evidence_payload(evidence, None)[0])
    config = ContextConfig(max_input_chars=size + 10)
    assert fit_evidence(evidence, b"", {"part": ""}, config) is evidence


def test_rows_of_marks_are_left_out_as_a_step_of_their_own(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    without_package(monkeypatch)
    evidence = ledger(200)
    evidence["styles"] = {"0": {}, "1": {"fill": "#FFFF00"}}
    for cell in evidence["cells"]:
        if int(cell["cell"][1:]) % 2:
            cell["style"] = "1"
    short = summarize_tables(evidence, [])
    assert short is not None
    size = len(tables_module.evidence_payload(short, None)[0])
    fitted = fit_evidence(evidence, b"", {"part": ""}, ContextConfig(max_input_chars=size - 50))
    assert fitted["dataSummaries"][0]["columns"][0]["marks"] == {"yellow": {"cells": 100}}
    # The same step is offered once when only drawing shows that the evidence is too long.
    monkeypatch.setattr(tables_module, "extract_sheet", lambda *args, **kwargs: {**evidence})
    again = shortened_evidence(short, b"", {"part": ""}, ContextConfig())
    assert again is not None and again["dataSummaries"] == fitted["dataSummaries"]
    assert shortened_evidence(again, b"", {"part": ""}, ContextConfig()) is None
    # It changes no image, so it is passed over when there are too many of them.
    config = ContextConfig()
    assert shortened_evidence(short, b"", {"part": ""}, config, fewer_images=True) is None


def test_yellow_blanks_are_listed_with_their_rows() -> None:
    evidence = ledger(60)
    evidence["cells"] = [cell for cell in evidence["cells"] if cell["cell"] not in {"B30", "B31", "B40"}]
    blanks = {30: {2: "#FFFF00"}}
    result = summarize_tables(evidence, [], careful=True, looks=lambda: Looks(blanks))
    assert result is not None
    assert result["dataSummaries"][0]["yellowBlanks"] == ["B30"]
    assert "yellowBlanks" in result["dataSummaryPolicy"]
    # The only blank of a column counts too; a blank column in yellow does not.
    evidence = ledger(60)
    evidence["cells"] = [cell for cell in evidence["cells"] if cell["cell"] != "B30"]
    evidence["cells"].append(text("D1", "Remarks"))
    blanks = {row: {4: "#FFFF00"} for row in range(2, 62)}
    blanks[30][2] = "#FFFF00"
    result = summarize_tables(evidence, [], careful=True, looks=lambda: Looks(blanks))
    assert result is not None
    assert result["dataSummaries"][0]["yellowBlanks"] == ["B30"]


def test_bars_in_the_color_of_a_status_cell_are_kept() -> None:
    evidence = ledger(60)
    evidence["styles"] = {"0": {}, "1": {"fill": "#5B9BD5"}}
    for cell in evidence["cells"]:
        if cell["cell"].startswith("C"):
            cell["style"] = "1"
    bars = {row: {5 + row % 7: "#5B9BD5"} for row in range(2, 62)}
    assert summarize_tables(evidence, [], careful=True, looks=lambda: Looks(bars)) is None


def test_shares_count_all_data_rows() -> None:
    evidence = ledger(200)
    evidence["cells"] += [text("D1", "Remarks")] + [text(f"D{row}", "X1") for row in range(50, 70)]
    result = summarize_tables(evidence, [], careful=True)
    assert result is not None and result["dataSummaries"][0]["textRows"] == "50-69"


def test_a_range_around_an_excel_table_stays_whole() -> None:
    evidence = ledger(100)
    table = DataRange(30, 49, 3, 3, header_rows=1, table="T", names=["x"], excel_table=True)
    assert summarize_tables(evidence, [table], careful=True) is None


def test_fills_of_an_excel_table_beside_a_range_are_not_its_bars() -> None:
    evidence = ledger(100)
    for row in range(1, 102):
        evidence["cells"].append(text(f"D{row}", "x"))
    table = DataRange(1, 101, 4, 5, header_rows=1, table="T", names=["a", "b"], excel_table=True)
    looks = Looks({30: {5: "#5B9BD5"}})
    result = summarize_tables(evidence, [table], careful=True, looks=lambda: looks)
    assert result is not None
    # The Excel table itself is painted row by row, so it stays whole.
    assert [item["range"] for item in result["dataSummaries"]] == ["A1:C101"]
