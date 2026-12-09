"""``set_table_sort_state``: a table's own sort state in its part, as Excel writes it.

When a person sorts a table (Data > Sort, or the table's filter button), Excel for Windows writes
the sort in the table's part, after its ``autoFilter``, with the ``xlrd2`` namespace declared on
it (``<sortState ref="A2:C7" xmlns:xlrd2="..."><sortCondition ref="B1:B7"/></sortState>``), and
leaves the sheet's own ``sortState`` alone.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

import xlio
import xlio.edit

BOOK = Path(__file__).parent / "files" / "excel" / "tables.xlsx"
XLRD2 = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"


def _part(data: bytes, name: str) -> str:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return z.read(name).decode()


def _sorted(table: str, state: xlio.SortState | None, data: bytes | None = None) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data) if data else BOOK) as package:
        package.sheet("Filters").set_table_sort_state(table, state)
        package.save_to(out)
    return out.getvalue()


STATE = xlio.SortState("E2:F4", (xlio.SortCondition("F1:F4", descending=True),))


def test_after_the_autofilter_as_excel_writes_it():
    data = _sorted("sales", STATE)
    part = _part(data, "xl/tables/table1.xml")
    assert re.search(
        r'<autoFilter ref="E1:F4" xr:uid="[^"]*"/>'
        rf'<sortState ref="E2:F4" xmlns:xlrd2="{XLRD2}">'
        r'<sortCondition descending="1" ref="F1:F4"/></sortState><tableColumns ',
        part,
    )
    (table,) = [
        t for t in xlio.open(io.BytesIO(data))["Filters"].tables if t.display_name == "Sales"
    ]
    assert table.sort_state == STATE
    assert "<sortState" not in _part(data, "xl/worksheets/sheet1.xml")


def test_replaced_then_removed():
    once = _sorted("Sales", STATE)
    again = xlio.SortState("E2:F4", (xlio.SortCondition("E2:E4"),))
    twice = _sorted("Sales", again, once)
    assert _part(twice, "xl/tables/table1.xml").count("<sortState") == 1
    (table,) = [
        t for t in xlio.open(io.BytesIO(twice))["Filters"].tables if t.display_name == "Sales"
    ]
    assert table.sort_state == again
    gone = _sorted("Sales", None, twice)
    assert "<sortState" not in _part(gone, "xl/tables/table1.xml")
    assert _part(gone, "xl/tables/table1.xml") == _part(BOOK.read_bytes(), "xl/tables/table1.xml")


def test_a_table_without_a_filter_takes_it_first():
    data = _sorted("Plain", xlio.SortState("H2:I4", (xlio.SortCondition("H2:H4"),)))
    part = _part(data, "xl/tables/table2.xml")
    assert re.search(r'<sortState ref="H2:I4" [^>]*><sortCondition ref="H2:H4"/></sortState>'
                     r"<tableColumns ", part)  # fmt: skip


def test_refusals():
    with pytest.raises(KeyError, match="no table"):
        _sorted("Nothing", STATE)
    with pytest.raises(ValueError, match="not within"):
        _sorted("Sales", xlio.SortState("E2:G4", (xlio.SortCondition("G2:G4"),)))
