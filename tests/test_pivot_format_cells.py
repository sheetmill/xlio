"""A pivot table's own formats as read (``PivotTable.formats``) and the cells each covers.

``tests/files/pivot_formats``: workbooks in which Excel for Windows formatted part of a pivot table
(``base.xlsx`` unformatted), and tables Excel refreshed with formats of every shape
(``pivot_formats_rows``, ``pivot_formats_columns``, ``pivot_calc``), as ``test_pivot_formats``
describes them.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest
from capture.pivot_formats import FORMATTED

import xlio
from xlio._clear import parse_box
from xlio._pivot_formats import Layout, _cells, _Grid, normal_lines

FILES = Path(__file__).parent / "files"
FORMATS = FILES / "pivot_formats"


def _looks(path: Path) -> tuple[dict[tuple[int, int], tuple[object, ...]], xlio.PivotTable]:
    book = xlio.open(path)
    xfs = book.styles.cell_formats

    def look(i: int) -> tuple[object, ...]:
        x = xfs[i]
        return x.number_format_id, x.number_format, x.font, x.fill, x.border, x.alignment

    sheet = book["Pivot"]
    return {(c.row, c.column): look(c.style) for c in sheet.cells()}, sheet.pivot_tables[0]


def test_a_format_is_read_as_stored_with_its_differential_format():
    book = xlio.open(FORMATS / "lab_east.xlsx")
    (table,) = book["Pivot"].pivot_tables
    (record,) = table.formats
    assert record.dxf_id is not None
    assert record.dxf == book.styles.differential_formats[record.dxf_id]
    assert (record.type, record.label_only, record.data_only) == ("normal", True, False)
    assert record.references == (xlio.PivotAreaReference(0, items=(0,)),)
    assert not [u for u in table.unparsed if "formats" in u.path]


def test_a_record_of_a_shape_not_modeled_is_kept_whole():
    data = (FORMATS / "lab_east.xlsx").read_bytes()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/pivotTables/pivotTable"):
                body = body.replace(b"<reference ", b'<reference byPosition="1" ', 1)
            dst.writestr(info, body)
    (table,) = xlio.open(io.BytesIO(out.getvalue()))["Pivot"].pivot_tables
    assert table.formats == ()
    assert [u.path for u in table.unparsed if "format" in u.path] == ["formats/format"]


@pytest.mark.parametrize("case", FORMATTED["compact"])
def test_the_cells_a_format_covers_are_those_excel_formatted(case):
    """Every cell whose format Excel changed from the unformatted table's, and no other."""
    base, _ = _looks(FORMATS / "base.xlsx")
    looks, table = _looks(FORMATS / f"{case}.xlsx")
    changed = {k for k in base.keys() | looks.keys() if looks.get(k) != base.get(k)}
    covered: set[tuple[int, int]] = set()
    for record in table.formats:
        covered |= table.format_cells(record)
    assert covered == changed


REFRESHED = sorted(
    p
    for folder in ("pivot_formats_rows", "pivot_formats_columns", "pivot_formats", "pivot_calc")
    for p in (FILES / folder).glob("*.xlsx")
)


@pytest.mark.parametrize("path", REFRESHED, ids=lambda p: f"{p.parent.name}/{p.stem}")
def test_the_stored_lines_cover_what_a_refresh_of_the_same_table_covers(path):
    """The table as Excel saved it covers, record by record, the cells its refresh from its own
    cells covers (the refresh ``test_pivot_formats`` holds to Excel's)."""
    from tests.test_pivot_refresh import _refresh_of

    sheet = xlio.open(path)["Pivot"]
    (table,) = sheet.pivot_tables
    if not table.formats:
        pytest.skip("no formats")
    cells = {(c.row, c.column): c.value for c in sheet.cells()}
    refresh = normal_lines(table, _refresh_of(table, list(table.cache.records()), cells))
    box = parse_box(table.location.ref)
    assert box is not None
    loc = table.location
    at = Layout(*box, loc.first_header_row, loc.first_data_row, loc.first_data_column, {},
                len(table.page_fields))  # fmt: skip
    for record in table.formats:
        assert table.format_cells(record) == frozenset(_cells(_Grid(table, refresh, at), record))


def test_a_table_with_blank_lines_is_refused():
    (table,) = xlio.open(FILES / "pivot_regions" / "blank_compact.xlsx")["Pivot"].pivot_tables
    with pytest.raises(ValueError, match="blank lines"):
        table.format_cells(xlio.PivotFormat(None, None, type="all"))
