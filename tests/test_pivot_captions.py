"""A pivot table's header and grand total captions, against Excel's saves (pivot_captions)."""

from __future__ import annotations

import dataclasses
from pathlib import Path

import pytest
from capture.pivot_captions import BASE, COLUMNS, records

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _refresh_of, _rows

FILES = Path(__file__).parent / "files" / "pivot_captions"
CHANGES = {
    "column_property": {"column_header_caption": "Quarters"},
    "row_property": {"row_header_caption": "Regions"},
    "grand_property": {"grand_total_caption": "All quarters"},
    "column_typed": {"column_header_caption": "Quarters"},
    "column_typed_default": {"column_header_caption": "Column Labels"},
}


def _captured(case: str) -> list[str]:
    (row,) = _rows(CAPTURES / "pivot_captions.tsv", case)
    assert row[0] == "saved"
    return row[1:]


@pytest.mark.parametrize("case", list(CHANGES))
def test_excel_saves_and_xlio_reads_the_caption(case):
    saved = xlio.open(FILES / f"{case}.xlsx")["P1"]
    (table,) = [t for t in saved.pivot_tables if t.name == "Grid"]
    wanted = CHANGES[case]
    for name in ("row_header_caption", "column_header_caption", "grand_total_caption"):
        assert getattr(table, name) == wanted.get(name)
    assert records((FILES / f"{case}.xlsx").read_bytes()) == _captured(case)


@pytest.mark.parametrize("case", list(CHANGES))
def test_set_pivot_table_writes_the_caption_as_excel_does(case, tmp_path):
    book = xlio.open(BASE)
    sheet = book["P1"]
    (table,) = [t for t in sheet.pivot_tables if t.name == "Grid"]
    cells = {(c.row, c.column): c.value for c in sheet.cells()}
    refresh = _refresh_of(table, list(table.cache.records()), cells)
    key = ("P1", "Grid")
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        package.book.set_pivot_table(
            key, dataclasses.replace(table, **CHANGES[case]), {key: refresh}
        )
        package.save(out)
    assert records(out.read_bytes()) == _captured(case)
    assert COLUMNS[2:5] == ["rowHeaderCaption", "colHeaderCaption", "grandTotalCaption"]
