"""Fields of existing pivot tables grouped and ungrouped (capture ``pivot_regroup``)."""

from __future__ import annotations

import dataclasses
import io
import xml.etree.ElementTree as ET
from collections.abc import Collection

import pytest
from capture import pivot_regroup as suite

import xlio
import xlio.edit
from tests.test_pivot_field_moves import _compared, _excel, _texts
from tests.test_pivot_refresh import _refresh_of
from tests.test_pivot_slicers import _value
from xlio._pivot import read_cache, read_pivot_table, read_records


def _regrouped(
    data: bytes, rows: list[list[str]], target: str, driven: Collection[str] = ()
) -> bytes:
    """``data`` after a step: every table on the cache as Excel's records say.

    ``driven``: the fields slicers and timelines filter.
    """
    parts = {r[1]: r[2][r[2].index("<", 1) :].encode() for r in rows if r[0] == "part"}
    (cache,) = [read_cache(ET.fromstring(x), "", None) for n, x in parts.items() if "Defin" in n]
    (records,) = [x for n, x in parts.items() if "Records" in n]
    held = list(read_records(io.BytesIO(records), "", cache.fields, 1 << 20))
    cells = {}
    for kind, at, *rest in rows:
        if kind == "cell":
            column, row = map(int, at.split("!")[1].split(","))
            cells[row, column] = _value(rest[0])
    tables = [read_pivot_table(ET.fromstring(x), "", cache)
              for n, x in parts.items() if "/pivotTable" in n]  # fmt: skip
    (wanted,) = [t for t in tables if (t.name == "PT") == (target == "PT")]
    with xlio.open(io.BytesIO(data)) as book:
        held_tables = {t.name: t for t in book["Pivot"].pivot_tables}
    own = held_tables[wanted.name]
    wanted = dataclasses.replace(
        wanted, unparsed=own.unparsed, formats=own.formats, filters=own.filters
    )
    refreshes = {("Pivot", t.name): _texts(_refresh_of(t, held, cells, driven)) for t in tables}
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        given = package.book.set_pivot_table(("Pivot", wanted.name), wanted, refreshes)
        assert given.keys() == refreshes.keys()
        package.save_to(out)
    return out.getvalue()


@pytest.mark.parametrize("case", list(suite.CASES))
def test_fields_grouped_as_excel_groups_them(case):
    _, target, steps = suite.CASES[case]
    data = (suite.FILES / f"{case}.xlsx").read_bytes()
    for n in range(1, len(steps) + 1):
        rows = _excel(case, suite.SUITE)[n]
        data = _regrouped(data, rows, target)
        ours, excel = (_compared(r) for r in (suite.records(data), rows))
        assert (n, ours) == (n, excel)
