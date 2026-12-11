"""Elements an edit adds children to, empty and closed at once (``<sst/>``), prefixed or not.

Other programs write them so, and Excel opens them.
"""

from __future__ import annotations

import collections
import dataclasses
import io
import re
import struct
import xml.etree.ElementTree as ET
import zipfile
import zlib

import pytest

import xlio
import xlio.edit
from tests.test_pivot_refresh import _refresh
from xlio import ns

EDIT = xlio.edit
_OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PACKAGE = "http://schemas.openxmlformats.org/package/2006"
_SHEETS = "application/vnd.openxmlformats-officedocument.spreadsheetml"
_TYPES = {
    "xl/workbook.xml": f"{_SHEETS}.sheet.main+xml",
    "xl/worksheets/sheet1.xml": f"{_SHEETS}.worksheet+xml",
    "xl/worksheets/sheet2.xml": f"{_SHEETS}.worksheet+xml",
    "xl/styles.xml": f"{_SHEETS}.styles+xml",
    "xl/sharedStrings.xml": f"{_SHEETS}.sharedStrings+xml",
    "xl/comments1.xml": f"{_SHEETS}.comments+xml",
    "xl/drawings/drawing1.xml": "application/vnd.openxmlformats-officedocument.drawing+xml",
}


def _related(*targets: tuple[str, str]) -> str:
    entries = "".join(f'<Relationship Id="rId{k}" Type="{_OFFICE}/{kind}" Target="{target}"/>'
                      for k, (kind, target) in enumerate(targets, start=1))  # fmt: skip
    return f'<Relationships xmlns="{_PACKAGE}/relationships">{entries}</Relationships>'


def _workbook(prefix: str, strings: str = "") -> bytes:
    """Two sheets, every list an edit may add to there and empty, but the styles' first records."""
    p = f"{prefix}:" if prefix else ""

    def part(text: str) -> str:  # ``~`` marks the elements of the main namespace
        declared = f'xmlns{":" * bool(prefix)}{prefix}="{ns.MAIN}" xmlns:r="{_OFFICE}"'
        return text.replace("~~", declared).replace("~", p)

    xf = 'numFmtId="0" fontId="0" fillId="0" borderId="0"'
    zero = 'count="0"'
    types = "".join(f'<Override PartName="/{n}" ContentType="{t}"/>' for n, t in _TYPES.items())
    parts = {
        "[Content_Types].xml": f'<Types xmlns="{_PACKAGE}/content-types">'
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        f"{types}</Types>",
        "_rels/.rels": _related(("officeDocument", "xl/workbook.xml")),
        "xl/workbook.xml": '<~workbook ~~><~sheets><~sheet name="S" sheetId="1" r:id="rId1"/>'
        '<~sheet name="T" sheetId="2" r:id="rId2"/></~sheets><~definedNames/><~pivotCaches/>'
        "<~extLst/></~workbook>",
        "xl/_rels/workbook.xml.rels": _related(
            ("worksheet", "worksheets/sheet1.xml"), ("worksheet", "worksheets/sheet2.xml"),
            ("styles", "styles.xml"), ("sharedStrings", "sharedStrings.xml"),
        ),
        "xl/sharedStrings.xml": f"<~sst ~~>{strings}</~sst>" if strings else "<~sst ~~/>",
        "xl/styles.xml": f'<~styleSheet ~~><~numFmts {zero}/><~fonts count="1"><~font>'
        '<~sz val="11"/><~name val="Calibri"/></~font></~fonts><~fills count="2"><~fill>'
        '<~patternFill patternType="none"/></~fill><~fill><~patternFill patternType="gray125"/>'
        '</~fill></~fills><~borders count="1"><~border/></~borders><~cellStyleXfs count="1">'
        f'<~xf {xf}/></~cellStyleXfs><~cellXfs count="1"><~xf {xf} xfId="0"/></~cellXfs>'
        f"<~cellStyles {zero}/><~dxfs {zero}/><~tableStyles {zero}/><~extLst/></~styleSheet>",
        "xl/worksheets/sheet1.xml": "<~worksheet ~~><~sheetPr/><~sheetViews/><~cols/><~sheetData/>"
        f"<~mergeCells {zero}/><~dataValidations {zero}/><~hyperlinks/><~rowBreaks/>"
        f'<~drawing r:id="rId1"/><~tableParts {zero}/><~extLst/></~worksheet>',
        "xl/worksheets/_rels/sheet1.xml.rels": _related(
            ("drawing", "../drawings/drawing1.xml"), ("comments", "../comments1.xml")),
        "xl/worksheets/sheet2.xml": '<~worksheet ~~><~sheetData><~row r="1"/></~sheetData>'
        "</~worksheet>",
        "xl/worksheets/_rels/sheet2.xml.rels": f'<Relationships xmlns="{_PACKAGE}/relationships"/>',
        "xl/drawings/drawing1.xml": f'<xdr:wsDr xmlns:xdr="{ns.SPREADSHEET_DRAWING}" '
        f'xmlns:a="{ns.DRAWING_MAIN}"/>',
        "xl/comments1.xml": "<~comments ~~><~authors/><~commentList/></~comments>",
    }  # fmt: skip
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        for name, text in parts.items():
            z.writestr(name, part(text) if name.startswith("xl/") else text)
    return out.getvalue()


def _png() -> bytes:
    def chunk(kind: bytes, data: bytes) -> bytes:
        size, check = struct.pack(">I", len(data)), struct.pack(">I", zlib.crc32(kind + data))
        return size + kind + data + check

    head = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    body = zlib.compress(b"\0\0\0\0")
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", head) + chunk(b"IDAT", body)
            + chunk(b"IEND", b""))  # fmt: skip


BOX = EDIT.DrawingBox(
    xlio.Anchor("twoCell", xlio.Marker(1, 0, 1, 0), xlio.Marker(3, 0, 3, 0)), 100, 100, 200, 200
)
NOTE = EDIT.NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25)
LINK = xlio.Hyperlink("A1", target="https://example.com/")
AREA = [(1, 1, 5, 1)]


def _bold(package, sheet):
    change = EDIT.Change(bold=True, number_format="0.000")
    sheet.set_style(1, 1, package.styles.cell_format(0, change))


def _table(package, sheet):
    sheet.set(1, 1, "Head")
    sheet.set(2, 1, 1.0)
    sheet.add_table(1, 1, 2, 1, columns=[xlio.TableColumn(1, "Head")], name="Made")


EDITS = {
    "text": lambda p, s: s.set(1, 1, "new"),
    "number": lambda p, s: s.set(2, 2, 5.0),
    "spill error": lambda p, s: s.set(1, 1, xlio.ErrorCode("#SPILL!")),
    "dynamic array": lambda p, s: s.set_formula(
        1, 1, "_xlfn.SEQUENCE(2)", value=1.0, array_ref="A1:A2", dynamic=True),
    "merge": lambda p, s: s.merge(1, 1, 2, 2),
    "columns": lambda p, s: s.set_columns(1, 2, EDIT.ColumnChange(width=20.0)),
    "rows": lambda p, s: s.set_rows(1, 1, EDIT.RowChange(height=30.0)),
    "format": _bold,
    "named style": lambda p, s: s.set_style(1, 1, p.styles.style_format(0, "Good")),
    "name": lambda p, s: p.book.set_name("Made", "S!$A$1"),
    "link": lambda p, s: s.set_hyperlink(1, 1, 1, 1, LINK),
    "validation": lambda p, s: s.add_data_validation(
        AREA, xlio.DataValidation(type="whole", formula1="1", formula2="2")),
    "rule": lambda p, s: s.add_conditional_format(AREA, xlio.Rule(
        type="cellIs", operator="greaterThan", formulas=("1",), dxf=xlio.DifferentialFormat())),
    "note": lambda p, s: s.set_note(1, 1, "new", author="Me", box=NOTE),
    "comment": lambda p, s: s.add_comment(1, 1, "new", author="Me", box=NOTE),
    "picture": lambda p, s: s.add_picture(_png(), box=BOX),
    "table": _table,
    "tab color": lambda p, s: s.set_tab_color(xlio.Color(rgb="FFFF0000")),
    "panes": lambda p, s: s.freeze(1, 1),
    "selection": lambda p, s: s.set_selection([(2, 2, 2, 2)]),
    "page": lambda p, s: s.set_page_setup(
        EDIT.PageSetupChange(orientation="landscape", fit_to_width=1)),
    "sheet": lambda p, s: p.book.create_sheet("Made"),
}  # fmt: skip
ONCE = {
    "extLst", "mergeCells", "cols", "hyperlinks", "dataValidations", "tableParts", "sheetViews",
    "definedNames", "pivotCaches", "dxfs", "numFmts", "cellStyles", "sheetPr", "commentList",
    "authors", "sheetData",
}  # fmt: skip


def _check(element: ET.Element) -> None:
    """Every element in a namespace, and no list twice."""
    children = collections.Counter(c.tag for c in element)
    assert not [t for t, n in children.items() if n > 1 and t.rpartition("}")[2] in ONCE]
    for child in element:
        assert "}" in child.tag
        _check(child)


@pytest.mark.parametrize("prefix", ["", "x"])
@pytest.mark.parametrize("sheet", ["S", "T"])
@pytest.mark.parametrize("edit", list(EDITS))
def test_an_edit_of_empty_lists(edit, sheet, prefix):
    out = io.BytesIO()
    with EDIT.open(io.BytesIO(_workbook(prefix))) as package:
        EDITS[edit](package, package.sheet(sheet))
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        for name in z.namelist():
            if name.endswith((".xml", ".rels")):
                _check(ET.fromstring(z.read(name)))
    with xlio.open(out) as book:
        s = book[sheet]
        cells = {(c.row, c.column): c for c in s.cells()}
        if edit == "text":
            assert cells[1, 1].value == "new"
        elif edit == "format":
            style = book.styles.cell_formats[cells[1, 1].style]
            assert book.styles.fonts[style.font_id].bold
            assert book.styles.number_formats[style.number_format_id] == "0.000"
        assert len(s.merges) == (edit == "merge")
        assert len(s.hyperlinks) == (edit == "link")
        assert len(s.data_validations) == (edit == "validation")
        assert len(s.conditional_formats) == (edit == "rule")
        assert len(s.tables) == (edit == "table")
        assert len(book.defined_names) == (edit == "name")


@pytest.mark.parametrize("prefix", ["", "x"])
def test_texts_beside_held_ones(prefix):
    """The entries added are the part's own, under its prefix."""
    out = io.BytesIO()
    with EDIT.open(io.BytesIO(_workbook(prefix, "<~si><~t>old</~t></~si>"))) as package:
        for column, text in enumerate(("new", "old", " spaced"), start=1):
            package.sheet("S").set(1, column, text)
        package.save_to(out)
    with xlio.open(out) as book:
        assert [c.value for c in book["S"].cells()] == ["new", "old", " spaced"]
        _check(ET.fromstring(book.parts.read("xl/sharedStrings.xml")))


def test_a_pivot_table_among_empty_lists():
    """``<pivotCaches/>`` and ``<extLst/>`` in the workbook, the cache and the table."""
    from capture import pivot_options

    base = pivot_options.FILES / "r1.xlsx"
    data = io.BytesIO()
    with zipfile.ZipFile(base) as old, zipfile.ZipFile(data, "w") as new:
        for info in old.infolist():
            part = old.read(info)
            if info.filename == "xl/workbook.xml":
                part = part.replace(b"</workbook>", b"<extLst/></workbook>")
            elif re.search(r"pivot(Table|CacheDefinition)\d+\.xml$", info.filename):
                part = re.sub(rb"<extLst>(?:(?!<extLst).)*</extLst>(?=</pivot\w+Definition>)",
                              b"", part, flags=re.S)  # fmt: skip
                part = re.sub(rb"(</pivot(?:Table|Cache)Definition>)", rb"<extLst/>\1", part)
            new.writestr(info, part)
    key, out = ("Pivot", "PT"), io.BytesIO()
    with EDIT.open(data) as package:
        refresh = _refresh(base)
        (held,) = xlio.open(data)["Pivot"].pivot_tables
        wanted = dataclasses.replace(
            held, alt_text="Sales", cache=dataclasses.replace(held.cache, auto_refresh=True)
        )
        package.book.set_pivot_table(key, wanted, {key: refresh})
        package.save_to(out)
    with xlio.open(out) as book:
        (got,) = book["Pivot"].pivot_tables
        assert (got.alt_text, got.cache.auto_refresh) == ("Sales", True)
        for part in (got.part, got.cache.part):
            _check(ET.fromstring(book.parts.read(part)))
    made = io.BytesIO()
    with EDIT.open(out) as package:
        package.sheet("Pivot").add_slicer("Region", [key], {key: refresh}, box=BOX)
        package.save_to(made)
    with xlio.open(made) as book:
        assert [s.caption for s in book["Pivot"].slicers] == ["Region"]
        _check(ET.fromstring(book.parts.read("xl/workbook.xml")))


def test_a_first_pivot_table_where_the_caches_are_an_empty_list():
    from capture import pivot_options

    base = pivot_options.FILES / "r1.xlsx"
    refresh = _refresh(base)
    with EDIT.open(io.BytesIO(_workbook("x"))) as package:
        sheet = package.sheet("S")
        for column, (name, values) in enumerate(refresh.source.items(), start=1):
            sheet.set(1, column, name)
            for row, value in enumerate(values, start=2):
                sheet.set(row, column, value)
        package.sheet("T").add_pivot_table(
            f"S!A1:D{len(refresh.source['Region']) + 1}", refresh, row=3, column=1,
            rows=["Region", "Product"], columns=["Year"], values=[("Amount", "sum")],
        )  # fmt: skip
        out = io.BytesIO()
        package.save_to(out)
    with xlio.open(out) as book:
        assert len(book["T"].pivot_tables) == 1
        _check(ET.fromstring(book.parts.read("xl/workbook.xml")))
