"""Pivot tables with page fields or a column field alone, or nothing (capture ``pivot_bare``)."""

from __future__ import annotations

import functools
import io

import pytest
from capture import pivot_bare as suite

import xlio
import xlio.edit
from tests.test_pivot_field_moves import _compared, _excel, _refresh, _texts, stepped
from tests.test_pivot_moved import _given
from tests.test_pivot_refresh import CAPTURES, _rows


@functools.cache
def _base(case: str) -> bytes:
    return suite._written(case) if case in suite.WRITTEN else (
        (suite.FILES / f"{case}.xlsx").read_bytes())  # fmt: skip


def _split(data: bytes) -> list[list[str]]:
    return ["\t".join(r).split("\t") for r in suite.moves.records(data)]


@pytest.mark.parametrize("case", list(suite.BUILT))
def test_tables_with_little_on_them_as_excel_lays_them_out(case):
    data = _base(case)
    for n, step in enumerate(suite.CASES[case], 1):
        rows = _excel(case, suite.SUITE)[n]
        if step["op"] == "cut_range":
            table, refresh = _given(data)
            out, key = io.BytesIO(), ("Pivot", "PT")
            with xlio.edit.open(io.BytesIO(data)) as package:
                package.book.set_pivot_table(key, table, {key: refresh}, cell=("Pivot", 5, 6))
                package.save_to(out)
            data = out.getvalue()
        else:
            data = stepped(data, rows, step["op"] == "refresh_pivot")
        assert (n, _compared(_split(data))) == (n, _compared(rows))


@pytest.mark.parametrize("case", list(suite.WRITTEN))
def test_a_table_a_library_wrote_laid_out_as_excel_does(case):
    rows = _excel(case, f"{suite.SUITE}_written")[1]
    data = stepped(_base(case), rows, True)
    ours = _split(data)
    cells, place = ([r for r in found if r[0] == "cell"] for found in (ours, rows))
    assert _compared(cells) == _compared(place)
    at = [r[2].split("<location ")[1].split("/>")[0] for found in (ours, rows) for r in found
          if "pivotTables/" in r[1]]  # fmt: skip
    assert at[0] == at[1]


@pytest.mark.parametrize("case", [c for c, s in suite.CASES.items() if s[0] == suite._REFRESH])
def test_tables_with_little_on_them_on_the_mac(case):
    rows = _rows(CAPTURES / f"{suite.SUITE}.tsv", case)
    refresh, out = _texts(_refresh(_base(case), rows)), io.BytesIO()
    with xlio.edit.open(io.BytesIO(_base(case)), platform="mac") as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    ours, excel = ([r for r in found if r[0] == "cell"] for found in (_split(out.getvalue()), rows))
    assert _compared(ours) == _compared(excel)


def test_a_table_built_with_page_fields_alone():
    """As Excel leaves one whose other fields went: one cell, its page fields above."""
    rows = _excel("page", suite.SUITE)[0]
    out = io.BytesIO()
    with xlio.open(io.BytesIO(_base("page"))) as book:
        (held,) = book["Pivot"].pivot_tables
        refresh = _given(_base("page"))[1]
    with xlio.edit.open(io.BytesIO(_base("page"))) as package:
        package.sheet("Pivot").remove_pivot_table("PT")
        package.save_to(out)
    built = io.BytesIO()
    with xlio.edit.open(io.BytesIO(out.getvalue())) as package:
        package.sheet("Pivot").add_pivot_table(
            f"Data!{held.cache.source.ref}", refresh, row=3, column=1, name="PT",
            pages=["Year"], values=[],
        )  # fmt: skip
        package.save_to(built)
    cells = [[r for r in found if r[0] == "cell"] for found in (_split(built.getvalue()), rows)]
    assert _compared(cells[0]) == _compared(cells[1])
