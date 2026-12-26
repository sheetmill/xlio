"""The sources of ``capture/binary_twins.py`` for filters, tables, notes, links, drawings, settings.

- ``filters``: filters of every kind, their buttons hidden or shown, and sorts by value, color, icon
  and list, in a filter and outside one.
- ``table_totals``, ``table_lines``, ``table_worked``: tables without a header, with totals of every
  kind, with names of several lines, with formats, a description, a filter, a sort and formulas in
  their columns.
- ``linked``: a workbook that refers to two others, with the values and names kept of them.
- ``drawn``: a chart, a picture, a text box, a shape with a link, a sparkline of every kind, a
  picture behind the cells and one in the header.
- ``settings_more``: calculation and workbook settings, names with comments, phonetic guides, errors
  ignored, watched cells, a file that asks to be opened for reading only.
- :data:`SAVED`: nine workbooks Excel saved, from ``tests/files/excel``, opened and saved again:
  notes and threaded comments, tables, drawings, shapes, form controls, slicer and timeline styles.
"""

from __future__ import annotations

import datetime
import io
import re
import shutil
import struct
import zipfile
import zlib
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any

from capture.probe import CAPTURES
from capture.twin_layouts import MAIN, RELATED, ROW, Sheet, rewrite, written

EXCEL = CAPTURES.parent / "files" / "excel"
SAVED = {"notes": "notes", "threads": "clear_thread_base", "excel_tables": "tables",
         "drawings": "drawings", "shapes": "shapes", "shape_text": "shape_text",
         "controls": "controls", "slicer_styles": "style_slicer_set",
         "timeline_styles": "style_timeline_set"}  # fmt: skip
"""A source's name -> the committed workbook it is."""


def _styled(path: Path) -> None:
    from capture.twin_rules import LOOKS

    def looks(text: str) -> str:
        return text.replace('<dxfs count="0"/>', LOOKS)

    rewrite(path, {"xl/styles.xml": looks})


def filters(path: Path) -> None:
    columns = "ABCDEFGHIJ"
    rows = (
        '<row r="1">'
        + "".join(f'<c r="{c}1" t="inlineStr"><is><t>h{c}</t></is></c>' for c in columns)
        + "</row>"
    )
    for r in range(2, 21):
        rows += f'<row r="{r}">' + "".join(
            f'<c r="{c}{r}"><v>{45000 + r * 40 if c == "C" else r * (k + 1) % 13}</v></c>'
            for k, c in enumerate(columns)) + "</row>"  # fmt: skip

    def on(*filtered: str, sort: str = "") -> str:
        held = "".join(f"<filterColumn {f}</filterColumn>" for f in filtered)
        return f'<autoFilter ref="A1:J20">{held}{sort}</autoFilter>'

    def dynamic(*kinds: str) -> str:
        return on(*(f'colId="{k}"><dynamicFilter type="{kind}"/>'
                    for k, kind in enumerate(kinds)))  # fmt: skip

    kinds = ("aboveAverage", "belowAverage", "tomorrow", "today", "yesterday", "nextWeek",
             "thisWeek", "lastWeek", "nextMonth", "thisMonth", "lastMonth", "nextQuarter",
             "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate",
             *(f"Q{k}" for k in range(1, 5)), *(f"M{k}" for k in range(1, 13)))  # fmt: skip
    values = on(
        'colId="0"><filters><filter val="3"/><filter val="5"/></filters>',
        'colId="1"><filters blank="1"/>',
        'colId="2"><filters><dateGroupItem year="2023" dateTimeGrouping="year"/><dateGroupItem '
        'year="2024" month="2" dateTimeGrouping="month"/><dateGroupItem year="2024" month="3" '
        'day="5" dateTimeGrouping="day"/><dateGroupItem year="2024" month="3" day="6" hour="7" '
        'minute="8" second="9" dateTimeGrouping="second"/></filters>',
        'colId="3" hiddenButton="1">',
        'colId="4" showButton="0">',
        'colId="5"><filters blank="1"><filter val="a &amp; b"/></filters>',
    )
    custom = on(
        'colId="0"><customFilters><customFilter val="3"/><customFilter operator="greaterThan" '
        'val="7.5"/></customFilters>',
        'colId="1"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="1"/>'
        '<customFilter operator="lessThanOrEqual" val="0.1"/></customFilters>',
        'colId="2"><customFilters><customFilter operator="notEqual" val="*a?b*"/></customFilters>',
        'colId="3"><customFilters><customFilter operator="notEqual" val=" "/></customFilters>',
        'colId="4"><customFilters><customFilter operator="lessThan" val="1E-10"/></customFilters>',
        'colId="5"><customFilters><customFilter val="TRUE"/></customFilters>',
    )
    ranked = on(
        'colId="0"><top10 val="5" filterVal="8"/>',
        'colId="1"><top10 percent="1" val="25" filterVal="9"/>',
        'colId="2"><top10 top="0" val="3" filterVal="45120"/>',
        'colId="3"><top10 top="0" percent="1" val="12.5" filterVal="1"/>',
        'colId="4"><top10 val="10"/>',
        'colId="5"><colorFilter dxfId="0"/>',
        'colId="6"><colorFilter dxfId="1" cellColor="0"/>',
        'colId="7"><iconFilter iconSet="3Arrows" iconId="1"/>',
        'colId="8"><iconFilter iconSet="5Quarters"/>',
    )
    keys = (
        '<sortCondition ref="A2:A20"/><sortCondition descending="1" ref="B2:B20"/><sortCondition '
        'ref="C2:C20" customList="Mon,Tue,Wed"/><sortCondition sortBy="cellColor" ref="D2:D20" '
        'dxfId="0"/><sortCondition descending="1" sortBy="fontColor" ref="E2:E20" dxfId="1"/>'
        '<sortCondition sortBy="icon" ref="F2:F20" iconSet="3Arrows" iconId="2"/>'
    )
    written(path, [
        ("Values", "", rows, values), ("Custom", "", rows, custom), ("Ranked", "", rows, ranked),
        *((f"Dynamic {k}", "", rows, dynamic(*kinds[10 * k : 10 * k + 10])) for k in range(4)),
        ("Numbers", "", rows, on(*(
            f'colId="{k}"><customFilters><customFilter operator="lessThan" val="{a}"/>'
            f'<customFilter operator="greaterThan" val="{b}"/></customFilters>'
            for k, (a, b) in enumerate((
                ("0.0001", "0.00001"), ("0.00012345", "0.1234567890123"),
                ("1234567890", "12345678901"),
                ("123456789012", "1E+15"), ("1E+20", "1.5E+22"), ("0.333333333333333", "-0.00002"),
                ("99999999999.5", "-1234567.891"), ("1E+100", "0.000000123"),
            ))))),
        ("Bare", "", rows, on()),
        ("Sorted in", "", rows, on(sort=f'<sortState ref="A2:J20">{keys}</sortState>')),
        ("Sorted", "", rows, f'<sortState caseSensitive="1" ref="A2:J20">{keys}</sortState>'),
        ("Sorted across", "", rows, '<sortState columnSort="1" sortMethod="stroke" ref="A1:J20">'
         '<sortCondition ref="A2:J2"/></sortState>'),
    ])  # fmt: skip
    _styled(path)


def _tables(path: Path) -> tuple[Any, Any]:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({"created": datetime.datetime(2026, 1, 1)})
    ws = wb.add_worksheet("Data")
    for r in range(1, 5):
        ws.write_row(r, 0, [r * (c + 1) for c in range(9)])
    return wb, ws


def table_totals(path: Path) -> None:
    wb, ws = _tables(path)
    totals = ("average", "count", "count_nums", "max", "min", "sum", "std_dev", "var")
    ws.add_table(0, 0, 5, 8, {"name": "Every", "total_row": True, "columns": [
        {"header": "Label", "total_string": "All <of> it"},
        *({"header": t, "total_function": t} for t in totals)]})  # fmt: skip
    for r in range(10, 14):
        ws.write_row(r, 0, [r, r + 1, r + 2])
    ws.add_table(10, 0, 13, 2, {"name": "NoHeader", "header_row": False, "banded_rows": False,
                                "banded_columns": True, "first_column": True, "last_column": True,
                                "style": None})  # fmt: skip
    wb.close()


def table_lines(path: Path) -> None:
    wb, ws = _tables(path)
    ws.add_table(0, 0, 4, 2, {"name": "Named", "autofilter": False, "columns": [
        {"header": "Two\nlines"}, {"header": "It's [#1]"}, {"header": "a & <b>"}]})  # fmt: skip
    wb.close()


WORKED = {
    "formats": lambda text: text.replace(' displayName="Worked"', ' displayName="Worked" '
                                         'headerRowDxfId="1" dataDxfId="0"'),
    "column formats": lambda text: text.replace(
        '<tableColumn id="1" name="First"',
        '<tableColumn id="1" name="First" dataDxfId="2" headerRowDxfId="0"'),
    "comment": lambda text: text.replace(' displayName="Worked"', ' displayName="Worked" '
                                         'comment="A &lt;note&gt;"'),
    "filter": lambda text: text.replace(
        '<autoFilter ref="A1:D5"/>', '<autoFilter ref="A1:D5"><filterColumn colId="1"><filters>'
        '<filter val="4"/></filters></filterColumn></autoFilter>'),
    "sort": lambda text: text.replace(
        "<tableColumns ", '<sortState ref="A2:D5"><sortCondition descending="1" ref="A2:A5"/>'
        "</sortState><tableColumns "),
    "description": lambda text: text.replace(
        "</table>", '<extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}" xmlns:x14="http://'
        'schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:table altText="Alt" '
        'altTextSummary="What it shows"/></ext></extLst></table>'),
}  # fmt: skip
"""What ``table_worked`` adds to its table, each by itself where Excel refuses them together."""


def table_worked(path: Path, only: Sequence[str] = tuple(WORKED)) -> None:
    wb, ws = _tables(path)
    ws.add_table(0, 0, 4, 3, {"name": "Worked", "style": "Table Style Dark 3", "columns": [
        {"header": "First"}, {"header": "Second"},
        {"header": "Of the row", "formula": "=[@[First]]*2+$A$2"},
        {"header": "Beside", "formula": "=B2+SUM(Worked[Second])"}]})  # fmt: skip
    wb.close()

    def worked(text: str) -> str:
        for name in only:
            text = WORKED[name](text)
        return text

    rewrite(path, {"xl/tables/table1.xml": worked})
    _styled(path)


def linked(path: Path) -> None:
    rows = "".join(
        f'<row r="{k}"><c r="A{k}"><f>{f}</f><v>{v}</v></c></row>'
        for k, (f, v) in enumerate((
            ("[1]Prices!$A$1", 1.5), ("SUM([1]Prices!$A$1:$B$3)", 6), ("[1]!Rate*2", 5),
            ("'[1]Two words'!B2", 7), ("[2]Other!$C$4", 8), ("[1]Prices!A:A", 0),
        ), 1)
    )  # fmt: skip
    written(path, [("Data", "", rows, "")])

    def link(sheets: list[str], names: str, data: str) -> str:
        listed = "".join(f'<sheetName val="{s}"/>' for s in sheets)
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="{MAIN}"'
            f' xmlns:r="{RELATED}"><externalBook r:id="rId1"><sheetNames>{listed}</sheetNames>'
            f"{names}<sheetDataSet>{data}</sheetDataSet></externalBook></externalLink>"
        )

    def target(name: str) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://'
            'schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="'
            f'{RELATED}/externalLinkPath" Target="{name}" TargetMode="External"/></Relationships>'
        )

    first = link(
        ["Prices", "Two words", "Not used"],
        '<definedNames><definedName name="Rate" refersTo="=Prices!$B$1"/><definedName name="Area" '
        'refersTo="=\'Two words\'!$A$1:$C$9"/><definedName name="Local" refersTo="=Prices!$A$2" '
        'sheetId="0"/><definedName name="Gone" refersTo="=#REF!"/></definedNames>',
        '<sheetData sheetId="0"><row r="1"><cell r="A1"><v>1.5</v></cell><cell r="B1"><v>2.5</v>'
        '</cell></row><row r="2"><cell r="A2" t="str"><v> a &amp; b</v></cell><cell r="B2" t="b">'
        '<v>1</v></cell></row><row r="3"><cell r="A3" t="e"><v>#N/A</v></cell></row></sheetData>'
        '<sheetData sheetId="1"><row r="2"><cell r="B2"><v>7</v></cell></row></sheetData>'
        '<sheetData sheetId="2" refreshError="1"/>',
    )
    second = link(["Other"], "", '<sheetData sheetId="0"><row r="4"><cell r="C4"><v>8</v></cell>'
                  "</row></sheetData>")  # fmt: skip
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"

    def types(text: str) -> str:
        added = "".join(
            f'<Override PartName="/xl/externalLinks/externalLink{k}.xml" ContentType="{kind}"/>'
            for k in (1, 2)
        )
        return text.replace("</Types>", added + "</Types>")

    def related(text: str) -> str:
        added = "".join(
            f'<Relationship Id="rId9{k}" Type="{RELATED}/externalLink" '
            f'Target="externalLinks/externalLink{k}.xml"/>'
            for k in (1, 2)
        )
        return text.replace("</Relationships>", added + "</Relationships>")

    def book(text: str) -> str:
        said = '<externalReference r:id="rId91"/><externalReference r:id="rId92"/>'
        return text.replace("</sheets>", f"</sheets><externalReferences>{said}"
                            "</externalReferences>")  # fmt: skip

    rewrite(path, {
        "xl/workbook.xml": book, "xl/_rels/workbook.xml.rels": related,
        "[Content_Types].xml": types,
        "xl/externalLinks/externalLink1.xml": first, "xl/externalLinks/externalLink2.xml": second,
        "xl/externalLinks/_rels/externalLink1.xml.rels": target("https://example.com/prices.xlsx"),
        "xl/externalLinks/_rels/externalLink2.xml.rels": target("b%20c.xlsx"),
    })  # fmt: skip


def _picture(size: int, shade: int) -> io.BytesIO:
    """A square picture in one gray (PNG)."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        return (
            struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
        )

    rows = (b"\0" + bytes([shade]) * size) * size
    head = struct.pack(">IIBBBBB", size, size, 8, 0, 0, 0, 0)
    return io.BytesIO(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", head)
                      + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))  # fmt: skip


def drawn(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({"created": datetime.datetime(2026, 1, 1)})
    ws = wb.add_worksheet("Data")
    for r in range(8):
        ws.write_row(r, 0, [r, r * r % 7 - 2, 10 - r, 46000 + r])
    for k, kind in enumerate(("column", "line", "pie")):
        chart = wb.add_chart({"type": kind})
        chart.add_series({"values": "=Data!$B$1:$B$8", "categories": "=Data!$A$1:$A$8",
                          "name": "Series & one"})  # fmt: skip
        chart.set_title({"name": f"A {kind} chart"})
        ws.insert_chart(10 + 15 * k, 5, chart)
    ws.insert_image(1, 6, "square.png", {"image_data": _picture(40, 90), "description": "A square",
                                         "url": "https://example.com/"})  # fmt: skip
    ws.insert_textbox(1, 9, "A text\nbox", {"font": {"bold": True}, "fill": {"color": "#FFCC00"}})
    lines = wb.add_worksheet("Lines")
    lines.add_sparkline(0, 0, {"range": "Data!A1:A8"})
    lines.add_sparkline(1, 0, {
        "location": ["A2", "A3"], "range": ["Data!A1:A8", "Data!B1:B8"], "type": "column",
        "markers": True, "high_point": True, "low_point": True, "first_point": True,
        "last_point": True, "negative_points": True, "axis": True, "show_hidden": True,
        "reverse": True, "max": "group", "min": -5, "style": 12})  # fmt: skip
    lines.add_sparkline(4, 0, {"range": "Data!B1:B8", "type": "win_loss", "empty_cells": "zero",
                               "negative_points": True, "series_color": "#00B050"})  # fmt: skip
    lines.add_sparkline(5, 0, {"range": "Data!B1:B8", "empty_cells": "connect", "weight": 2.25,
                               "date_axis": "Data!D1:D8", "max": 100, "min": "group",
                               "markers": True, "markers_color": "#FF0000"})  # fmt: skip
    lines.set_background(_picture(16, 230))
    lines.set_header("&C&G", {"image_center": "header.png",
                              "image_data_center": _picture(24, 150)})  # fmt: skip
    wb.close()


def settings_more(path: Path) -> None:
    guided = (
        '<row r="1" ph="1"><c r="A1" t="inlineStr"><is><t>東京</t></is></c></row>'
        '<row r="2"><c r="A2" t="inlineStr"><is><t>12</t></is></c><c r="B2"><f>SUM(A1:A2)</f></c>'
        "</row>"
    )
    ignored = "".join(
        f'<ignoredError sqref="{where}" {name}="1"/>'
        for where, name in zip(
            ("A1", "A2", "A3:B4 D1", "A5", "A6", "A7", "A8", "A9", "A10"),
            ("evalError", "emptyCellReference", "numberStoredAsText", "formulaRange", "formula",
             "twoDigitTextYear", "unlockedFormula", "listDataValidation", "calculatedColumn"),
            strict=True,
        )
    )  # fmt: skip
    sheets: list[Sheet] = [
        ("Data", "", guided, '<phoneticPr fontId="1" type="Hiragana" alignment="center"/>'
         '<cellWatches><cellWatch r="B2"/></cellWatches>'
         f"<ignoredErrors>{ignored}</ignoredErrors>"),
        ("Recalculated", "", ROW, '<sheetCalcPr fullCalcOnLoad="1"/>'),
        ("Phonetic", "", ROW, '<phoneticPr fontId="0" type="noConversion"/>'),
    ]  # fmt: skip
    written(path, sheets)

    def book(text: str) -> str:
        text = re.sub("<workbookPr[^>]*/>", '<workbookPr showObjects="placeholders" '
                      'filterPrivacy="1" backupFile="1" updateLinks="never" '
                      'defaultThemeVersion="124226"/>', text)  # fmt: skip
        names = (
            '<definedNames><definedName name="Noted" comment="Why &amp; how">'
            "Data!$A$1</definedName>"
            '<definedName name="Unseen" hidden="1">Data!$A$2</definedName></definedNames>'
        )
        return re.sub(
            "<calcPr[^>]*/>", names + '<calcPr calcId="191029" calcMode="autoNoTable" '
            'refMode="R1C1" iterate="1" iterateCount="50" iterateDelta="0.01" fullPrecision="0" '
            'calcOnSave="0" forceFullCalc="1"/>', text)  # fmt: skip

    guides = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="{MAIN}" count="2" '
        'uniqueCount="2"><si><t>東京 大阪</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><rPh sb="3" '
        'eb="5"><t>オオサカ</t></rPh><phoneticPr fontId="1" type="fullwidthKatakana" '
        'alignment="distributed"/></si><si><t>日本</t><rPh sb="0" eb="2"><t>にほん</t></rPh>'
        '<phoneticPr fontId="1" type="Hiragana"/></si></sst>'
    )

    def strings(text: str) -> str:
        return text.replace(' t="inlineStr"><is><t>東京</t></is></c>', ' t="s"><v>0</v></c>'
                            '<c r="B1" t="s" ph="1"><v>1</v></c>')  # fmt: skip

    change: dict[str, Any] = {"xl/workbook.xml": book, "xl/worksheets/sheet1.xml": strings}
    with zipfile.ZipFile(path) as z:
        if "xl/sharedStrings.xml" not in z.namelist():
            kind = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
            change["[Content_Types].xml"] = lambda text: text.replace(
                "</Types>", f'<Override PartName="/xl/sharedStrings.xml" ContentType="{kind}"/>'
                "</Types>")  # fmt: skip
            change["xl/_rels/workbook.xml.rels"] = lambda text: text.replace(
                "</Relationships>", f'<Relationship Id="rId99" Type="{RELATED}/sharedStrings" '
                'Target="sharedStrings.xml"/></Relationships>')  # fmt: skip
    rewrite(path, {**change, "xl/sharedStrings.xml": guides})


def _saved(name: str) -> Callable[[Path], None]:
    def copy(path: Path) -> None:
        shutil.copyfile(EXCEL / f"{name}.xlsx", path)

    return copy


SOURCES: dict[str, Callable[[Path], None]] = {
    "filters": filters, "table_totals": table_totals, "table_lines": table_lines,
    "table_worked": table_worked, "drawn": drawn,
    **{case: _saved(name) for case, name in SAVED.items()}, "linked": linked,
    "settings_more": settings_more,
}  # fmt: skip
