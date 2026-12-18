"""A pivot chart whose table is renamed or moved follows it (capture ``pivot_chart_moved``, both
platforms)."""

from __future__ import annotations

import dataclasses
import io
import re

import pytest
from capture import pivot_chart_moved as suite
from capture import pivot_chart_unlink
from capture.pivot_load import _one_line

import xlio
import xlio.edit
from tests.test_pivot_chart_unlink import _parts
from tests.test_pivot_moved import _given
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio._clear import parse_box

# the cases that are one change of the table, or a move and a name in one edit
_OURS = [c for c in suite.CASES
         if c.startswith(("rename", "move")) and not c.endswith("refresh")]  # fmt: skip


def _changed(case: str, data: bytes) -> bytes:
    """The case's base with its table renamed and moved by one ``set_pivot_table``."""
    table, refresh = _given(data)
    name, cell = "PT", None
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        for what, _, to in suite.CASES[case][2]:
            if what == "rename":
                name = to
            elif what == "cut":
                sheet, _, place = to.rpartition("!")
                box = parse_box(place)
                assert box is not None
                cell = (sheet, box[0], box[1])
        package.book.set_pivot_table(("Pivot", "PT"), dataclasses.replace(table, name=name),
                                     {("Pivot", "PT"): refresh}, cell=cell)  # fmt: skip
        package.save_to(out)
    return out.getvalue()


def _charts(parts: dict[str, str]) -> dict[str, str]:
    """The chart parts; aside what any save of Excel's adds, the table changed or not: the saved
    file's name, which an edit does not know, and to the charts of one series, whose base holds
    neither, the axes' number formats and an empty title (one platform or the other)."""
    added = re.compile(r'<c:title><c:overlay val="0"/></c:title>'
                       r'|<c:numFmt formatCode="General" sourceLinked="[01]"/>')  # fmt: skip
    return {n: added.sub("", re.sub(r"(<c:pivotSource><c:name>)\[[^]]*\]", r"\1", x))
            for n, x in parts.items() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)}  # fmt: skip


def _base(case: str) -> bytes:
    """The case's base; sheet ``Next``'s cells, which Excel pastes over unasked, taken out, and
    the sheet named as the case names it first."""
    out = io.BytesIO()
    data = pivot_chart_unlink.base(suite.CASES[case][0], "b.xlsx", suite.CASES[case][1])
    with xlio.open(io.BytesIO(data)) as book:
        cells = [(c.row, c.column) for c in book["Next"].cells()]
    with xlio.edit.open(io.BytesIO(data)) as package:
        for row, column in cells:
            package.sheet("Next").clear(row, column)
        package.save_to(out)
    named = [step for step in suite.CASES[case][2] if step[0] == "rename_sheet"]
    for _, on, to in named:
        with xlio.edit.open(io.BytesIO(out.getvalue())) as package:
            book = package.read(package.workbook_part)
            package.set(package.workbook_part,
                        book.replace(f'name="{on}"'.encode(), f'name="{to}"'.encode()))  # fmt: skip
            out = io.BytesIO()
            package.save_to(out)
    return out.getvalue()


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("case", _OURS)
def test_the_charts_follow_their_table_as_excel_writes_them(folder, case):
    rows = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    excel = _charts({r[1]: r[2] for r in rows if r[0] == "chart"})
    parts = _parts(_changed(case, _base(case)))
    assert len(excel) == 2
    assert _charts({n: _one_line(d.decode()) for n, d in parts.items()
                    if n.startswith("xl/charts/")}) == excel  # fmt: skip


def test_the_file_s_name_stays_and_every_other_part_of_the_chart():
    data = _base("move_rename")
    before, after = _parts(data), _parts(_changed("move_rename", data))
    for part in ("xl/charts/chart1.xml", "xl/charts/chart2.xml"):
        assert b"<c:name>[b.xlsx]Next!Renamed</c:name>" in after[part]
        cut = re.compile(rb"<c:f>[^<]*</c:f>|<c:name>[^<]*</c:name>")
        assert cut.sub(b"", before[part]) == cut.sub(b"", after[part])


def test_what_the_edit_sets_of_the_chart_itself_is_as_given():
    data = _base("move_next")
    table, refresh = _given(data)
    out = io.BytesIO()
    with xlio.open(io.BytesIO(data)) as book:
        (chart,) = book["Pivot"].charts
        first, second = chart.series[0].val, chart.series[1].val
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.chart(chart.part).set_pivot_source("[new.xlsx]Next!PT")
        package.chart(chart.part).set_reference(f"{first.where}/numRef/f", "Data!$A$1:$A$4")
        package.book.set_pivot_table(
            ("Pivot", "PT"), table, {("Pivot", "PT"): refresh}, cell=("Next", 3, 1))  # fmt: skip
        package.chart(chart.part).add_series("chart/plotArea/barChart")  # writes what waits
        package.save_to(out)
    with xlio.open(out) as book:
        read = book.chart(chart.part)
    assert read.pivot_source == "[new.xlsx]Next!PT"
    assert read.series[0].val.reference == "Data!$A$1:$A$4"
    assert read.series[1].val.reference == second.reference.replace("Pivot!", "Next!")


def test_a_refused_move_leaves_the_charts():
    data = _base("move_next")
    table, refresh = _given(data)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        with pytest.raises(ValueError, match="over a value"):
            package.book.set_pivot_table(("Pivot", "PT"), table, {("Pivot", "PT"): refresh},
                                         cell=("Data", 1, 1))  # fmt: skip
        package.save_to(out)
    assert _parts(out.getvalue()) == _parts(data)


@pytest.mark.parametrize("case", suite.CASES)
def test_both_platforms_name_the_same_table_and_cells(case):
    """Copies too: each chart's table, references, caches and ``fmtId``."""

    def said(folder: str) -> dict[str, list[str]]:
        rows = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
        found = r"<c:name>(?:\[[^]]*\])?([^<]*)|<c:f>([^<]*)|(<c:fmtId[^>]*>)|<c:v>([^<]*)"
        return {r[1]: ["".join(m) for m in re.findall(found, r[2])]
                for r in rows if r[0] == "chart"}  # fmt: skip

    assert said("windows") == said("")
