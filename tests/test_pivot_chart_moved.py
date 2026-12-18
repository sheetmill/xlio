"""A pivot chart whose table is renamed or moved follows it (capture ``pivot_chart_moved``, both
platforms)."""

from __future__ import annotations

import dataclasses
import io
import re

import pytest
from capture import pivot_chart_moved as suite
from capture import pivot_chart_unlink, pivot_copies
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


def _plain(xml: str) -> str:
    """A chart as Excel saves it, its random ids and what any save of its adds aside."""
    ((_, xml),) = _charts({"xl/charts/chart1.xml": xml}).items()
    return re.sub(r'(uniqueId val=)"[^"]*"', r"\1", xml)


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("case", pivot_copies.COPIES)
def test_a_pivot_chart_is_copied_as_excel_copies_it(folder, case):
    rows = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    excel = [_plain(r[2]) for r in rows if r[0] == "chart"]
    data, made = pivot_copies.copied(case, _base(case))
    parts = _parts(data)
    ours = {n: _plain(_one_line(d.decode())) for n, d in parts.items()
            if re.fullmatch(r"xl/charts/chart\d+\.xml", n)}  # fmt: skip
    (copy,) = made.values()
    assert len(ours) == len(excel)
    assert ours[copy] in excel
    # whether the table's other charts hold the new formats' labels varies in Excel's own saves
    label = re.compile(r"<c:dLbl>(?:(?!</c:pivotFmts>).)*?</c:dLbl>(?=</c:pivotFmt>)")
    assert sorted(label.sub("", x) for x in ours.values()) == sorted(
        label.sub("", x) for x in excel)  # fmt: skip
    if "both" not in case:  # the table copied too takes its own number in those cases
        (table,) = [r[2] for r in rows if r[1].startswith("xl/pivotTables/pivotTable")
                    and "<pivotTableDefinition" in r[2]]  # fmt: skip
        mine = _one_line(parts["xl/pivotTables/pivotTable1.xml"].decode())
        for found in (r"<chartFormats.*</chartFormats>", r' chartFormat="\d+"'):
            assert re.findall(found, mine) == re.findall(found, table)


def test_a_chart_copied_twice_takes_two_numbers_and_follows_its_table():
    data = _base("move_rename")
    table, refresh = _given(data)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        copies = []
        for rows in (30, 60):
            made = package.sheet("Pivot").copy_drawings("Pivot", "G13:P30", rows=rows, columns=0)
            copies += made.values()
        package.book.set_pivot_table(
            ("Pivot", "PT"), dataclasses.replace(table, name="Renamed"),
            {("Pivot", "PT"): refresh}, cell=("Next", 3, 1))  # fmt: skip
        moved = package.sheet("Data").move_drawings("Pivot", "G13:P30", rows=0, columns=20)
        copies += moved.values()
        package.save_to(out)
    parts = _parts(out.getvalue())
    numbers = [re.search(rb'<c:fmtId val="(\d+)"', parts[c])[1] for c in copies]
    assert numbers == [b"1", b"2", b"3"]
    with xlio.open(out) as book:
        (held,) = book["Next"].pivot_tables
        for part in copies:
            chart = book.chart(part)
            assert chart.pivot_source == "[b.xlsx]Next!Renamed"
            assert chart.series[0].val.reference == "Next!$B$5:$B$8"
    assert held.name == "Renamed"
    xml = parts["xl/pivotTables/pivotTable1.xml"].decode()
    assert ' chartFormat="4"' in xml
    assert '<chartFormats count="12">' in xml
    formats = re.findall(r'<chartFormat chart="(\d)" format="(\d+)"', xml)
    assert len(set(formats)) == 12
    assert {chart for chart, _ in formats} == {"0", "1", "2", "3"}
    for part in copies:  # each format the table gives a chart is in the chart
        (number,) = re.findall(r'<c:fmtId val="(\d+)"', parts[part].decode())
        held = set(re.findall(r'<c:pivotFmt><c:idx val="(\d+)"', parts[part].decode()))
        assert {f for chart, f in formats if chart == number} <= held


def test_a_copy_becomes_a_plain_chart_when_its_table_goes():
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_base("copy_chart"))) as package:
        (made,) = (
            package.sheet("Data").copy_drawings("Pivot", "G13:P30", rows=0, columns=20).values()
        )
        package.sheet("Pivot").remove_pivot_table("PT")
        package.save_to(out)
    with xlio.open(out) as book:
        assert book.chart(made).pivot_source is None


def test_a_chart_of_a_table_the_workbook_does_not_hold_is_refused():
    with xlio.edit.open(io.BytesIO(_base("copy_chart"))) as package:
        part = "xl/charts/chart2.xml"
        package.set(part, package.read(part).replace(b"Pivot!PT<", b"Pivot!Other<"))
        with pytest.raises(ValueError, match="does not hold: 'Other'"):
            package.sheet("Data").copy_drawings("Pivot", "G13:P30", rows=0, columns=20)


def test_the_share_of_excel_s_charts_without_the_deleted_label_is_the_one_stated():
    """A copied chart's new formats in the table's other charts (``QUIRKS.md``)."""
    shares = {}
    for folder in ("windows", ""):
        bare = total = 0
        for case, (name, _, steps) in suite.CASES.items():
            if not steps or steps[0][0] not in ("copy", "cut", "copy_sheet") or case in (
                "copy_table", *(c for c in suite.CASES if c.startswith("move"))):  # fmt: skip
                continue
            old = 1 if name == "nested" else 3
            for row in _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case):
                if row[0] == "chart" and '<c:fmtId val="0"/>' in row[2]:
                    formats = re.findall(
                        r'<c:pivotFmt><c:idx val="(\d+)"/>(.*?)</c:pivotFmt>', row[2])  # fmt: skip
                    total += 1
                    bare += not any("<c:dLbl>" in x for n, x in formats if int(n) > old)
        shares[folder or "mac"] = (bare, total)
    assert shares == {"windows": (9, 20), "mac": (18, 20)}
    quirks = (CAPTURES.parent.parent / "QUIRKS.md").read_text("utf-8")
    assert "9 of 20 on Windows and 18 of 20 on the Mac" in " ".join(quirks.split())
