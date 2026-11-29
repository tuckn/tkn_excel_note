from __future__ import annotations

import zipfile
from pathlib import Path


def create_workbook(
    path: Path,
    *,
    title: str = "Example title",
    subject: str = "Example subject",
    creator: str = "Example author",
    description: str = "Example description",
    category: str = "Engineer, Myself",
    keywords: str = "Excel; Catalog",
    created: str = "2025-12-01T00:00:00Z",
    modified: str = "2026-01-01T00:00:00+09:00",
    workbook_id: str = "",
    macro_enabled: bool = False,
    last_modified_by: str = "",
) -> Path:
    modifier = (
        f"<cp:lastModifiedBy>{last_modified_by}</cp:lastModifiedBy>" if last_modified_by else ""
    )
    core = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/"
 xmlns:dcterms="http://purl.org/dc/terms/"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
 <dc:title>{title}</dc:title><dc:subject>{subject}</dc:subject>
 <dc:creator>{creator}</dc:creator><dc:description>{description}</dc:description>
 <cp:category>{category}</cp:category><cp:keywords>{keywords}</cp:keywords>{modifier}
 <dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>
 <dcterms:modified xsi:type="dcterms:W3CDTF">{modified}</dcterms:modified>
</cp:coreProperties>"""
    content_type = (
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
        if macro_enabled
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
    )
    content_types = f'''<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
 <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
 <Default Extension="xml" ContentType="application/xml"/>
 <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
 <Override PartName="/xl/workbook.xml" ContentType="{content_type}"/>
 <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
 <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>'''
    root_rels = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
 <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
 <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>"""
    workbook = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
 <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
    workbook_rels = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
 <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
 <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"""
    shared = """<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
 <si><t>Catalog entry</t></si>
</sst>"""
    sheet = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
 <sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>42</v></c></row></sheetData>
</worksheet>"""
    custom = ""
    if workbook_id:
        custom = f"""<?xml version="1.0" encoding="UTF-8"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
 xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
 <property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="2" name="TknExcelCatalogId"><vt:lpwstr>{workbook_id}</vt:lpwstr></property>
</Properties>"""

    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("_rels/.rels", root_rels)
        archive.writestr("docProps/core.xml", core)
        if custom:
            archive.writestr("docProps/custom.xml", custom)
        archive.writestr("xl/workbook.xml", workbook)
        archive.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        archive.writestr("xl/sharedStrings.xml", shared)
        archive.writestr("xl/worksheets/sheet1.xml", sheet)
        archive.writestr("xl/styles.xml", b"styles-unchanged")
        if macro_enabled:
            archive.writestr("xl/vbaProject.bin", b"synthetic-vba-payload\x00\xff")
    return path


MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
THREADS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
THREAD_NOTICE = (
    "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; "
    "however, any edits to it will get removed if the file is opened in a newer version of "
    "Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    "
)


def create_review_workbook(path: Path, *, rows: int = 3) -> Path:
    """A workbook with revision marks, a table of `rows` rows, a thread and notes.

    Sheet `Data` holds a red title (A1), the table `Items` (A3:C<rows + 3>) with a cell
    of two lines, a `|`, a struck-through cell, a cell struck through in part and red in
    part, a theme-colored cell and a date with a formula, and below it a cell with
    characters that look like marks beside a cell in the hyperlink color.
    """
    create_workbook(path)
    last = rows + 3
    styles = f"""<styleSheet xmlns="{MAIN}">
<fonts count="5"><font><sz val="11"/><color theme="1"/></font>
<font><strike/><sz val="11"/><color theme="1"/></font>
<font><sz val="11"/><color rgb="FFFF0000"/></font>
<font><sz val="11"/><color theme="5" tint="-0.249977111117893"/></font>
<font><u/><sz val="11"/><color theme="10"/></font></fonts>
<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
<borders count="1"><border/></borders>
<cellXfs count="6"><xf numFmtId="0" fontId="0"/><xf numFmtId="0" fontId="1"/>
<xf numFmtId="0" fontId="2"/><xf numFmtId="0" fontId="3"/><xf numFmtId="0" fontId="4"/>
<xf numFmtId="14" fontId="0"/></cellXfs></styleSheet>"""
    theme = """<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<a:themeElements><a:clrScheme name="Office">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="0E2841"/></a:dk2><a:lt2><a:srgbClr val="E8E8E8"/></a:lt2>
<a:accent1><a:srgbClr val="156082"/></a:accent1><a:accent2><a:srgbClr val="E97132"/></a:accent2>
<a:accent3><a:srgbClr val="196B24"/></a:accent3><a:accent4><a:srgbClr val="0F9ED5"/></a:accent4>
<a:accent5><a:srgbClr val="A02B93"/></a:accent5><a:accent6><a:srgbClr val="4EA72E"/></a:accent6>
<a:hlink><a:srgbClr val="467886"/></a:hlink><a:folHlink><a:srgbClr val="96607D"/></a:folHlink>
</a:clrScheme></a:themeElements></a:theme>"""
    shared = f"""<sst xmlns="{MAIN}"><si><t>Title</t></si><si><t>No</t></si><si><t>Item</t></si>
<si><t>Note</t></si><si><t>line1
line2</t></si><si><t>a|b</t></si><si><t>gone</t></si>
<si><r><t>old</t></r><r><rPr><sz val="11"/><color rgb="FFFF0000"/></rPr><t>new</t></r></si>
<si><t>themed</t></si><si><t>~~tilde~~ {{color:x}}</t></si><si><t>link</t></si>
<si><t>side</t></si><si><t>filler</t></si></sst>"""
    extra = "".join(
        f'<row r="{number}"><c r="A{number}"><v>{number - 3}</v></c>'
        f'<c r="B{number}" t="s"><v>12</v></c></row>'
        for number in range(7, last + 1)
    )
    sheet = f"""<worksheet xmlns="{MAIN}" xmlns:r="{RELATIONSHIPS}"><sheetData>
<row r="1"><c r="A1" s="2" t="s"><v>0</v></c></row>
<row r="3"><c r="A3" t="s"><v>1</v></c><c r="B3" t="s"><v>2</v></c><c r="C3" t="s"><v>3</v></c>
<c r="D3" t="s"><v>11</v></c></row>
<row r="4"><c r="A4"><v>1</v></c><c r="B4" t="s"><v>4</v></c><c r="C4" t="s"><v>5</v></c></row>
<row r="5"><c r="A5"><v>2</v></c><c r="B5" s="1" t="s"><v>6</v></c><c r="C5" s="1" t="s"><v>7</v></c></row>
<row r="6"><c r="A6"><v>3</v></c><c r="B6" s="3" t="s"><v>8</v></c>
<c r="C6" s="5"><f>TODAY()</f><v>46346</v></c></row>{extra}
<row r="{last + 2}"><c r="A{last + 2}" t="s"><v>9</v></c><c r="B{last + 2}" s="4" t="s"><v>10</v></c></row>
</sheetData><tableParts count="1"><tablePart r:id="table"/></tableParts></worksheet>"""
    table = f"""<table xmlns="{MAIN}" id="1" name="Items" displayName="Items" ref="A3:C{last}">
<tableColumns count="3"><tableColumn id="1" name="No"/><tableColumn id="2" name="Item"/>
<tableColumn id="3" name="Note"/></tableColumns></table>"""
    relationships = f"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="table" Type="{RELATIONSHIPS}/table" Target="../tables/table1.xml"/>
<Relationship Id="notes" Type="{RELATIONSHIPS}/comments" Target="../comments1.xml"/>
<Relationship Id="threads" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>
</Relationships>"""
    threads = f"""<ThreadedComments xmlns="{THREADS}">
<threadedComment ref="B4" dT="2026-11-20T01:15:30.12" personId="{{P1}}" id="{{T1}}" done="1"><text>Check this</text></threadedComment>
<threadedComment ref="B4" dT="2026-11-21T00:02:00.00" personId="{{P2}}" id="{{T2}}" parentId="{{T1}}"><text>Fixed</text></threadedComment>
</ThreadedComments>"""
    persons = f"""<personList xmlns="{THREADS}">
<person displayName="Reviewer One" id="{{P1}}" userId="reviewer@example.com" providerId="AD"/>
<person displayName="Author Two" id="{{P2}}" userId="S::author@example.com" providerId="AD"/>
</personList>"""
    comments = f"""<comments xmlns="{MAIN}"><authors><author>tc={{T1}}</author><author>Someone</author>
<author>tc={{T9}}</author></authors><commentList>
<comment ref="B4" authorId="0"><text><t>{THREAD_NOTICE}Check this
Reply:
    Fixed</t></text></comment>
<comment ref="C5" authorId="1"><text><r><t>Old note</t></r></text></comment>
<comment ref="A1" authorId="2"><text><t>{THREAD_NOTICE}Orphan copy</t></text></comment>
</commentList></comments>"""
    changes = {
        "xl/styles.xml": styles,
        "xl/theme/theme1.xml": theme,
        "xl/sharedStrings.xml": shared,
        "xl/worksheets/sheet1.xml": sheet,
        "xl/worksheets/_rels/sheet1.xml.rels": relationships,
        "xl/tables/table1.xml": table,
        "xl/threadedComments/threadedComment1.xml": threads,
        "xl/persons/person.xml": persons,
        "xl/comments1.xml": comments,
    }
    with zipfile.ZipFile(path) as archive:
        entries = {name: archive.read(name) for name in archive.namelist()}
    entries.update({name: content.encode("utf-8") for name, content in changes.items()})
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in entries.items():
            archive.writestr(name, content)
    return path
