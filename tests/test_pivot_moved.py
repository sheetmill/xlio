"""Pivot tables moved and renamed by ``set_pivot_table`` (capture ``pivot_moved``)."""

from __future__ import annotations

import dataclasses
import io
import re

import pytest
from capture import pivot_moved as suite

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _refresh_of, _rows
from xlio._clear import parse_box
from xlio.edit import PivotRefresh

PLATFORMS = [  # a capture's Windows half may follow the Mac's
    p for p, folder in (("windows", CAPTURES / "windows"), ("mac", CAPTURES))
    if (folder / "pivot_moved.tsv").exists()
]  # fmt: skip
_CASES = [(p, c) for p in PLATFORMS for c in suite.CASES if p == "mac" or c in suite.MOVES]


def _given(data: bytes) -> tuple[xlio.PivotTable, PivotRefresh]:
    """The table PT of sheet Pivot, and its refresh as it stands."""
    with xlio.open(io.BytesIO(data)) as book:
        table = next(t for t in book["Pivot"].pivot_tables if t.name == "PT")
        cells = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
        driven = {c.source_name for c in book.slicer_caches if ("Pivot", "PT") in c.tables}
        refresh = _refresh_of(table, list(table.cache.records()), cells, driven)
    return table, refresh


def _cell(case: str) -> tuple[str, int, int]:
    """Where the case puts the table's top left, below its page fields."""
    base, _, to = suite.MOVES[case]
    sheet, place = to.split("!")
    box = parse_box(place)
    assert box is not None
    return sheet, box[0] + (2 if base == "page" else 0), box[1]


def _moved(case: str, data: bytes, platform: str, refresh: PivotRefresh | None = None) -> bytes:
    table, read = _given(data)
    refresh = refresh or read
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:  # type: ignore[arg-type]
        name = "PT" if case in suite.MOVES else "Renamed"
        wanted = dataclasses.replace(table, name=name)
        cell = _cell(case) if case in suite.MOVES else None
        package.book.set_pivot_table(
            ("Pivot", "PT"), wanted, {("Pivot", "PT"): refresh}, cell=cell)  # fmt: skip
        package.save_to(out)
    return out.getvalue()


def _compared(rows: list, bare: bool) -> list[str]:
    """The parts, by what they say, and the cells and merges.

    Not the columns' widths, which the Mac's save rounds, a relationship's id, nor the
    ``applyNumberFormat`` of a General cell, which Excel's save leaves out of a table it does not
    refresh, an empty cell then too. ``bare``: without the cells' formats.
    """

    def ordered(m: re.Match[str]) -> str:
        return f"<{m[1]} " + " ".join(sorted(re.findall(r'[\w:]+="[^"]*"', m[2]))) + ">"

    out = []
    for row in rows:
        if row[0] == "column":
            continue
        if row[0] == "cell":
            look = row[3] if 'numFmtId="0"' not in row[3] else (
                row[3].replace(' applyNumberFormat="1"', ""))  # fmt: skip
            row = [*row[:3]] if bare else [*row[:3], look, row[4]]
            if row[2] == "None" and (bare or row[3:] in (["", ""], ['<xf numFmtId="0"/>', ""])):
                continue
        text = "\t".join(row)
        if "_rels/" in text:
            found = re.findall(r'Target="([^"]*)"', text)
            text = f"rels {row[1]} " + " ".join(sorted(found)) if found else ""
        text = re.sub(r' (?:xr|xr10):uid="[^"]*"| cacheId="[^"]*"| dxfId="\d+"', "", text)
        text = re.sub(r'(<reference\b[^>]*?) count="\d+"', r"\1", text.replace("&gt;", ">"))
        text = re.sub(r"<([\w:]+)((?:\s[\w:]+=\"[^\"]*\")+)\s*/?>", ordered, text)
        text = re.sub(r"</[\w:]+>", "", text).replace("/>", ">")
        if text:
            out.append(text)
    return sorted(out)


@pytest.mark.parametrize(("platform", "case"), _CASES, ids=[f"{c}-{p}" for p, c in _CASES])
def test_a_table_moved_or_renamed_as_excel_does(platform, case):
    if case == "merged":
        pytest.skip("its base is refreshed first, which merges its labels: the test below")
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_moved.tsv", case)
    ours = suite.records(_moved(case, suite._base(case), platform))
    bare = case in ("formats", "no_style")  # the base's cells as before the definition's change
    assert _compared(ours, bare) == _compared(rows, bare)


def test_merged_labels_move_with_their_table():
    """Each merge by the table's shift, as Excel moves them (case ``merged``)."""
    _, refresh = _given(suite._base("right"))  # the same table, in the form its cells have
    data = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base("merged"))) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(data)
    with xlio.open(data) as book:
        before = [parse_box(m) for m in book["Pivot"].merges]
    with xlio.open(io.BytesIO(_moved("merged", data.getvalue(), "windows", refresh))) as book:
        after = {parse_box(m) for m in book["Pivot"].merges}
    assert before
    assert after == {(a + 2, b + 7, c + 2, d + 7) for a, b, c, d in filter(None, before)}


@pytest.mark.parametrize(
    ("case", "cell", "name", "match"),
    [
        ("page", ("Pivot", 2, 8), "PT", "need 2 rows above"),
        ("right", ("Data", 5, 3), "PT", "over a value"),
        ("right", ("Pivot", 0, 3), "PT", "at row 0"),
        ("right", None, "", "without a name"),
        ("name_shared", ("Pivot (2)", 30, 8), "PT", "named 'PT' on sheet 'Pivot \\(2\\)' already"),
        ("name_shared", ("Pivot (2)", 4, 1), "Other", "would cover"),
    ],
)
def test_a_place_or_a_name_refused(case, cell, name, match):
    data = suite._base(case)
    table, refresh = _given(data)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        wanted = dataclasses.replace(table, name=name)
        with pytest.raises(ValueError, match=match):
            package.book.set_pivot_table(
                ("Pivot", "PT"), wanted, {("Pivot", "PT"): refresh}, cell=cell)  # fmt: skip
        package.save_to(out)
    with xlio.open(out) as after, xlio.open(io.BytesIO(data)) as before:
        assert all(after.parts.read(n) == before.parts.read(n) for n in before.parts)


def test_no_such_sheet():
    table, refresh = _given(suite._base("right"))
    with (xlio.edit.open(io.BytesIO(suite._base("right"))) as package,
          pytest.raises(KeyError, match="Elsewhere")):  # fmt: skip
        package.book.set_pivot_table(("Pivot", "PT"), table, {("Pivot", "PT"): refresh},
                                     cell=("Elsewhere", 3, 1))  # fmt: skip
