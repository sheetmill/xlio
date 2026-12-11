"""Shared strings under a prefix, and empty ones, written to (capture ``strings_prefix``)."""

from __future__ import annotations

import io

import pytest
from capture import strings_prefix as suite

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _rows

pytest.importorskip("xlsxwriter")


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_excel_refuses_an_entry_without_the_prefix(case, platform):
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    assert (rows[0][0] == "refused") is case.endswith("_bare")


@pytest.mark.parametrize("case", ["prefixed", "empty", "empty_prefixed"])
def test_the_part_stays_in_one_form(case):
    """A text added is as the part's own entries are, which Excel opens."""
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case))) as package:
        package.sheet("Data").set(1, 1, "new")
        package.sheet("Data").set(3, 1, "more")
        package.save_to(out)
    with xlio.open(out) as book:
        values = [c.value for c in book["Data"].cells()]
        assert [values[0], values[-1]] == ["new", "more"]
        part = book.parts.read("xl/sharedStrings.xml")
    p = b"" if case == "empty" else b"x:"
    assert part.count(b"<" + p + b"si>") == part.count(b"si>") / 2
    assert part.rstrip().endswith(b"</" + p + b"sst>")
