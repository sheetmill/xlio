"""Sources that end below their data (capture ``pivot_open_ranges``)."""

from __future__ import annotations

import dataclasses
import io

import pytest
from capture import pivot_open_ranges as suite

import xlio
import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_refresh import CAPTURES, _rows
from tests.test_pivot_table_options import _given


def _captured(case: str, platform: str = "windows") -> list:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    return _rows(folder / f"{suite.SUITE}.tsv", case)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_refreshed(case, platform):
    """The table as Excel leaves it, and a cache that then holds what its source does."""
    rows = _captured(case, platform)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", _given(rows))
        package.save_to(out)
    assert _plain(suite.records(out.getvalue())) == _plain(rows)
    with xlio.edit.open(out) as package:
        assert package.book.stale_pivot_caches() == {}


@pytest.mark.parametrize("case", list(suite.CASES))
def test_resized_where_excel_reads_other_records(case):
    """Before the refresh: the cache has the 15 records of the source as it was."""
    count = len(next(iter(_given(_captured(case)).source.values())))
    emptied = case.startswith("emptied")
    with xlio.edit.open(io.BytesIO(suite._base(case))) as package:
        found = [s.resized for s in package.book.stale_pivot_caches().values()]
    # blank records more are not told: every value is as it was
    assert found == ([count != 15] if emptied else [])


SOURCES = {"whole": "Data!A:D", "below": "Data!A1:D25", "named": "Both", "formatted": "Data!$A:$D"}


@pytest.mark.parametrize("case", list(SOURCES))
def test_built_over(case):
    refresh = _given(_captured(case))
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case))) as package:
        sheet = package.sheet("Pivot")

        def add(given):
            return sheet.add_pivot_table(
                SOURCES[case], given, row=40, column=1, rows=["Region", "Product"],
                columns=["Year"], values=[("Amount", "sum")], name="New",
            )  # fmt: skip

        def cut(count):
            source = {n: values[:count] for n, values in refresh.source.items()}
            return dataclasses.replace(refresh, source=source)

        with pytest.raises(ValueError, match="no blank one last"):
            add(cut(15))
        with pytest.raises(ValueError, match="no blank one last"):
            add(cut(0))
        package.sheet("Data").set(20, 2, "more")
        if len(refresh.source["Region"]) < 20:
            with pytest.raises(ValueError, match="B20 holds a value"):
                add(refresh)
        package.sheet("Data").clear(20, 2)
        add(refresh)
        package.save_to(out)
    with xlio.edit.open(out) as package:
        assert package.book.stale_pivot_caches() == {}
    with xlio.open(out) as book:
        (new,) = [t for t in book["Pivot"].pivot_tables if t.name == "New"]
        assert new.cache.record_count == len(refresh.source["Region"])
        source = new.cache.source
        whole = case in ("whole", "formatted")
        assert (source.ref, source.name) == (
            (None, "Both") if case == "named" else ("A1:D1048576" if whole else "A1:D25", None)
        )
