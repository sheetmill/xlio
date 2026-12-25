"""A row or a cell is what stands in the sheet's ``<sheetData>``, whatever else has its name.

A form control's place is written ``<xdr:row>`` and ``<xdr:col>`` after the cells, and an extension
may name its elements as it likes. Every reader and the writer tell them apart, so a sheet's
answers do not depend on what was read of it before.
"""

from __future__ import annotations

import dataclasses
import functools
import io
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Mapping
from pathlib import Path

import pytest

import xlio
import xlio.edit
from tests.test_read import MAIN, REL, package

FILES = Path(__file__).with_name("files")
CONTROLS = FILES / "excel" / "controls.xlsx"
PART = "xl/worksheets/sheet1.xml"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
BOOKS = sorted(p for x in ("*.xlsx", "*.xlsm") for p in Path(__file__).parent.rglob(x))
PROPERTIES = sorted(
    name
    for name, member in vars(xlio.Sheet).items()
    if isinstance(member, (property, functools.cached_property)) and not name.startswith("_")
)
ANCHOR = (
    f'<controls><anchor xmlns:xdr="{XDR}"><from><xdr:col>7</xdr:col><xdr:row>5</xdr:row></from>'
    "<to><xdr:col>9</xdr:col><xdr:row>8</xdr:row></to></anchor></controls>"
)
EXTENSION = (
    '<extLst><ext uri="{0}" xmlns:o="urn:other"><o:row r="40" hidden="1"><o:c r="Z40"><o:f>1</o:f>'
    '<o:v>7</o:v></o:c></o:row><o:sheetData><o:row r="41" ht="3"/></o:sheetData></ext></extLst>'
)
HELD = f'<row r="1"><c r="A1"><v>1</v>{EXTENSION}</c>{EXTENSION}</row><row r="2" ht="30"/>'


def plain(value: object) -> object:
    """A value as comparable data, elements and what a record leaves out of ``==`` included."""
    if isinstance(value, ET.Element):
        return ET.tostring(value)
    if dataclasses.is_dataclass(value) and not isinstance(value, type):
        return type(value), [plain(getattr(value, f.name)) for f in dataclasses.fields(value)]
    if isinstance(value, Mapping):
        return {k: plain(v) for k, v in value.items()}
    if isinstance(value, (tuple, list)):
        return [plain(v) for v in value]
    if type(value).__eq__ is object.__eq__:  # what reads a cache's records, one per workbook
        return type(value)
    return value


def answers(sheet: xlio.Sheet) -> dict[str, object]:
    out: dict[str, object] = {}
    for name in PROPERTIES:
        try:
            out[name] = plain(getattr(sheet, name))
        except (xlio.PackageError, ValueError) as exc:
            out[name] = (type(exc), str(exc))
    return out


def whole_pass(sheet: xlio.Sheet) -> list[xlio.Cell]:
    return list(sheet.cells()) if sheet.kind in ("worksheet", "macrosheet") else []


@pytest.mark.parametrize("path", BOOKS, ids=lambda p: str(p.relative_to(FILES.parent)))
def test_a_sheet_answers_the_same_before_and_after_its_cells(path):
    try:
        first, second = xlio.open(path), xlio.open(path)
    except xlio.PackageError:
        pytest.skip("not a workbook xlio opens")
    with first, second:
        assert len(first.sheets) == len(second.sheets)
        for one, other in zip(first.sheets, second.sheets, strict=True):
            before = answers(one)
            try:
                cells = whole_pass(one)
            except xlio.PackageError:
                continue
            assert answers(one) == before
            assert whole_pass(other) == cells  # with the rows gathered on the way
            assert answers(other) == before


def test_the_properties_asked_are_the_sheets():
    assert {"rows", "columns", "controls", "drawing", "unparsed"} <= set(PROPERTIES)


def test_a_controls_place_is_no_row():
    with xlio.open(CONTROLS) as wb:
        sheet = wb.sheets[0]
        assert len(list(sheet.cells())) == 10
        assert dict(sheet.rows) == {}


def with_sheet(change) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(CONTROLS) as z, zipfile.ZipFile(out, "w") as made:
        for name in z.namelist():
            made.writestr(name, change(z.read(name)) if name == PART else z.read(name))
    return out.getvalue()


def test_a_cell_in_the_last_row_beside_controls_is_read():
    last = b'<row r="1048576"><c r="A1048576"><v>5</v></c></row></sheetData>'
    data = with_sheet(lambda xml: xml.replace(b"</sheetData>", last))
    with xlio.open(io.BytesIO(data)) as wb:
        *_, cell = wb.sheets[0].cells()
        assert (cell.row, cell.value) == (1_048_576, 5.0)
    xlio.check(io.BytesIO(data))


def body(data: str) -> bytes:
    xml = f'<worksheet xmlns="{MAIN}" xmlns:r="{REL}">{data}</worksheet>'
    return package(sheet_xml=xml)


@pytest.mark.parametrize("cells_first", [False, True])
@pytest.mark.parametrize(
    "data",
    [f"<sheetData>{HELD}</sheetData>{ANCHOR}", f"{ANCHOR}<sheetData>{HELD}</sheetData>"],
    ids=["after", "before"],
)
def test_an_extension_among_the_cells_holds_no_row(data, cells_first):
    with xlio.open(io.BytesIO(body(data))) as wb:
        sheet = wb["Data"]
        if cells_first:
            assert [(c.row, c.column, c.value, c.formula) for c in sheet.cells()] == [
                (1, 1, 1.0, None)
            ]
        assert list(sheet.rows) == [2]
        assert sheet.rows[2].height == 30
        assert list(sheet.formulas()) == []


def test_an_empty_sheet_data_ends_the_rows():
    with xlio.open(io.BytesIO(body(f"<sheetData/>{ANCHOR}"))) as wb:
        assert list(wb["Data"].cells()) == []
        assert dict(wb["Data"].rows) == {}


def tail(path: Path) -> bytes:
    """What follows the cells of the sheet, as written."""
    with zipfile.ZipFile(path) as z:
        xml = z.read(PART)
    return xml[xml.index(b"</sheetData>") :]


@pytest.mark.parametrize("row", [3, 6, 7, 12, 25, 26])
@pytest.mark.parametrize(
    "edit",
    [
        lambda sheet, row: sheet.reset_rows(row, row),
        lambda sheet, row: sheet.set_rows(row, row, xlio.edit.RowChange(hidden=False)),
        lambda sheet, row: sheet.set_rows(row, row, xlio.edit.RowChange(height=30.0)),
        lambda sheet, row: sheet.set(row, 1, 5),
        lambda sheet, row: sheet.clear(row, 1),
    ],
    ids=["reset", "unhide", "height", "set", "clear"],
)
def test_editing_a_row_leaves_the_controls_places(tmp_path, row, edit):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(CONTROLS) as wb, xlio.open(CONTROLS) as source:
        edit(wb.sheet(source.sheets[0].name), row)
        wb.save(out)
    assert tail(out) == tail(CONTROLS)


def test_a_row_that_holds_an_extension_is_not_dropped(tmp_path):
    source, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    row = f'<row r="30"><c r="A30"><v>1</v>{EXTENSION}</c>{EXTENSION}</row></sheetData>'
    source.write_bytes(with_sheet(lambda xml: xml.replace(b"</sheetData>", row.encode())))
    with xlio.edit.open(source) as wb, xlio.open(source) as book:
        sheet = wb.sheet(book.sheets[0].name)
        sheet.clear(30, 1)
        sheet.reset_rows(1, 50)
        wb.save(out)
    with zipfile.ZipFile(out) as z:
        xml = z.read(PART).decode()
    assert '<row r="30"><extLst>' in xml
    assert xml.count("urn:other") == 1  # the cell's own went with the cell
    assert tail(out) == tail(source)
