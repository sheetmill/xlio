"""A pivot table's filters by label, value, date and Top 10: set, built and refreshed.

``files/pivot_set_filters.xlsx`` is Excel for Windows' (Microsoft 365, refreshed on 2026-12-09): a
pivot table for each kind of filter its object model adds (``PivotFilters.Add2``) and for several
together, each over a cache of its own.
"""

from __future__ import annotations

import dataclasses
import datetime
import io
import re
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest
from capture import pivot_two_filters

import xlio
import xlio.edit
from tests.test_pivot_refresh import _refresh_of
from xlio import _pivot_filters
from xlio._pivot import read_pivot_table
from xlio.edit import PivotRefresh

FILE = Path(__file__).parent / "files" / "pivot_set_filters.xlsx"
DAY = datetime.datetime(2026, 12, 9, 12)
D = datetime.datetime


def _tables() -> dict[str, xlio.PivotTable]:
    with xlio.open(FILE) as book:
        return {t.name: t for t in book["Pivot"].pivot_tables}


NAMES = sorted(_tables())


@pytest.fixture(scope="module")
def excel():
    """Each table as Excel wrote it, its refresh and its definition."""
    with xlio.open(FILE) as book:
        cells = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
        out = {}
        for t in book["Pivot"].pivot_tables:
            refresh = _refresh_of(t, list(t.cache.records()), cells)
            out[t.name] = (t, dataclasses.replace(refresh, refreshed=DAY), book.parts.read(t.part))
    return out


def _plain(f: xlio.PivotFilter) -> xlio.PivotFilter:
    """The filter as a caller gives it: what it compares with, nothing of its form."""
    assert f.auto_filter is not None
    (column,) = f.auto_filter.columns
    values: list[object] = [f.value1, f.value2]
    if f.filter_type.startswith("value"):
        values = [float(c.value or 0) for c in column.custom]
    elif f.filter_type.startswith("date"):
        values = [D(1899, 12, 30) + datetime.timedelta(int(c.value or 0)) for c in column.custom]
    values = [*values, None, None]
    return xlio.PivotFilter(
        f.field, f.filter_type, data_field=f.data_field, value1=values[0], value2=values[1],  # type: ignore[arg-type]
        whole_day=f.filter_type.startswith("date"),
        auto_filter=f.auto_filter if column.top10 is not None else None,
    )  # fmt: skip


def _edited(data: bytes, name: str, filters, refresh: PivotRefresh) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        wanted = dataclasses.replace(_part(data, name)[0], filters=tuple(filters))
        package.book.set_pivot_table(("Pivot", name), wanted, {("Pivot", name): refresh})
        package.save_to(out)
    return out.getvalue()


def _part(data: bytes, name: str) -> tuple[xlio.PivotTable, bytes]:
    with xlio.open(io.BytesIO(data)) as book:
        table = next(t for t in book["Pivot"].pivot_tables if t.name == name)
        return table, book.parts.read(table.part)


@pytest.mark.parametrize("name", NAMES)
def test_filters_set_as_excel_sets_them(excel, name):
    """The definition is Excel's byte for byte, from the same table without filters."""
    table, refresh, definition = excel[name]
    bare = _edited(FILE.read_bytes(), name, (), refresh)
    emptied, text = _part(bare, name)
    assert emptied.filters == ()
    assert b"measureFilter" not in text
    made = _edited(bare, name, [_plain(f) for f in table.filters], refresh)
    assert _part(made, name)[1] == definition
    with xlio.open(FILE) as before, xlio.open(io.BytesIO(made)) as after:
        for part in (table.cache.part, table.cache.part.replace("Definition", "Records")):
            assert after.parts.read(part) == before.parts.read(part)  # not refreshed
        assert list(after["Pivot"].cells()) == list(before["Pivot"].cells())


@pytest.mark.parametrize("name", NAMES)
def test_a_tables_own_filters_given_back_stay(excel, name):
    table, refresh, definition = excel[name]
    made = _edited(FILE.read_bytes(), name, table.filters, refresh)
    assert _part(made, name)[1] == definition


def _version(data: bytes) -> bytes:
    found = re.search(rb'\sminRefreshableVersion="(\d+)"', data)
    assert found is not None
    return found[1]


def test_whole_days_raise_the_version_a_table_needs(excel):
    """On a table without a filter, as on Excel's own (every one of them)."""
    for name, (table, _, definition) in excel.items():
        whole = any(f.whole_day for f in table.filters)
        assert (name, _version(definition)) == (name, b"5" if whole else b"3")
    table, refresh, _ = excel["d_between"]  # and lower it again once cleared, as Excel does
    cleared = _edited(FILE.read_bytes(), table.name, (), refresh)
    assert _version(_part(cleared, table.name)[1]) == b"3"
    for case, version in (("whole", b"5"), ("whole_cleared", b"3")):
        with xlio.open(pivot_two_filters.FILES / f"{case}.before.xlsx") as book:
            (stored,) = book["Pivot"].pivot_tables
            assert _version(book.parts.read(stored.part)) == version
    table, refresh, _ = excel["r_date_this_week"]
    assert _version(_part(FILE.read_bytes(), table.name)[1]) == b"3"
    for whole, version in ((True, b"5"), (False, b"3")):
        f = xlio.PivotFilter(DATE, "dateNewerThan", value1=D(2024, 1, 5), whole_day=whole)
        made = _edited(FILE.read_bytes(), table.name, [f], refresh)
        assert _version(_part(made, table.name)[1]) == version
        out = io.BytesIO()
        with xlio.edit.open(FILE) as package:
            package.sheet("Pivot").add_pivot_table(
                f"Data!{table.cache.source.ref}", refresh, row=3, column=20, name="New",
                rows=["Date"], values=[("Amount", "sum")], filters=[f])  # fmt: skip
            package.save_to(out)
        assert _version(_part(out.getvalue(), "New")[1]) == version


def _built(table: xlio.PivotTable, refresh: PivotRefresh, filters, **more) -> xlio.PivotTable:
    names = [f.name for f in table.cache.fields]
    assert table.cache.source is not None
    out = io.BytesIO()
    with xlio.edit.open(FILE) as package:
        package.sheet("Pivot").add_pivot_table(
            f"Data!{table.cache.source.ref}", refresh, row=3, column=20, name="New",
            rows=[names[k] for k in table.row_fields], values=[("Amount", "sum")],
            filters=filters, **more,
        )  # fmt: skip
        package.save_to(out)
    return _part(out.getvalue(), "New")[0]


@pytest.mark.parametrize("name", ["l_equals", "v_is_between", "r_date_this_week", "two_fields"])
def test_a_table_built_with_filters(excel, name):
    table, refresh, _ = excel[name]
    built = _built(table, refresh, [_plain(f) for f in table.filters])
    assert built.filters == table.filters
    assert built.row_items == table.row_items
    assert built.multiple_field_filters is False


def test_several_filters_on_a_field_allowed(excel):
    table, refresh, _ = excel["allowed"]
    assert table.multiple_field_filters is True
    built = _built(table, refresh, [_plain(f) for f in table.filters], multiple_field_filters=True)
    assert built.filters == table.filters
    assert built.multiple_field_filters is True


TEXT, DATE, NUMBER = 0, 1, 4  # fields of the source: Item, Date, Amount
TOP = xlio.AutoFilter("A1", (xlio.FilterColumn(0, top10=xlio.Top10(value=-5.0)),))


@pytest.mark.parametrize(
    ("filters", "match"),
    [
        ([xlio.PivotFilter(DATE, "captionContains", value1="2")], "holds dates alone"),
        ([xlio.PivotFilter(TEXT, "today")], "holds no date"),
        ([xlio.PivotFilter(9, "today")], "field 9, which the pivot cache lacks"),
        ([xlio.PivotFilter(TEXT, "captionLike", value1="a")], "no pivot filter of type"),
        ([xlio.PivotFilter(TEXT, "captionOlderThan", value1="a")], "no pivot filter of type"),
        ([xlio.PivotFilter(TEXT, "captionEqual")], "by None, not a text or a number"),
        ([xlio.PivotFilter(TEXT, "captionBetween", value1="a")], "takes two values"),
        ([xlio.PivotFilter(TEXT, "captionEqual", value1="a", value2="b")], "takes one"),
        ([xlio.PivotFilter(TEXT, "valueEqual", value1=1.0)], "needs its data_field"),
        ([xlio.PivotFilter(TEXT, "valueEqual", value1=1.0, data_field=1)], "the table lacks"),
        ([xlio.PivotFilter(TEXT, "valueEqual", value1="1", data_field=0)], "not a number"),
        ([xlio.PivotFilter(TEXT, "count", value1=3.0, data_field=0)], "needs its auto_filter"),
        ([xlio.PivotFilter(TEXT, "sum", auto_filter=TOP, data_field=0)], "sum below 0"),
        ([xlio.PivotFilter(DATE, "dateEqual", value1=45296.0, whole_day=True)], "not a datetime"),
        ([xlio.PivotFilter(DATE, "today", value1=D(2024, 1, 5))], "takes no values"),
        ([xlio.PivotFilter(TEXT, "captionContains", value1="a"),
          xlio.PivotFilter(TEXT, "captionContains", value1="b")], "second label or date filter"),
    ],
)  # fmt: skip
def test_filters_refused(excel, filters, match):
    refresh = excel["l_equals"][1]
    with pytest.raises(ValueError, match=match):
        _edited(FILE.read_bytes(), "l_equals", filters, refresh)


def test_an_edit_is_computed_over_the_records(excel):
    refresh = excel["l_equals"][1]
    changed = {**refresh.source, "Amount": [0.0, *refresh.source["Amount"][1:]]}
    with pytest.raises(ValueError, match="not the pivot cache's records"):
        _edited(FILE.read_bytes(), "l_equals", (), dataclasses.replace(refresh, source=changed))


def test_an_edit_needs_the_tables_refresh(excel):
    refresh = excel["l_equals"][1]
    wanted = _part(FILE.read_bytes(), "l_contains")[0]
    with xlio.edit.open(FILE) as package:
        for table, error in ((("Pivot", "l_contains"), ValueError), (("Pivot", "no"), KeyError)):
            with pytest.raises(error):
                package.book.set_pivot_table(table, wanted, {("Pivot", "l_equals"): refresh})


def test_whole_days_as_given(excel):
    table, refresh, _ = excel["d_specific_date"]
    for whole, when, value in ((True, D(2024, 1, 5, 18), "45296.75"),
                               (False, D(2024, 1, 5), "45296")):  # fmt: skip
        f = xlio.PivotFilter(DATE, "dateEqual", value1=when, whole_day=whole)
        after, text = _part(_edited(FILE.read_bytes(), table.name, [f], refresh), table.name)
        assert after.filters[0].whole_day is whole
        assert f'<customFilter val="{value}"/>'.encode() in text
    f = xlio.PivotFilter(DATE, "today", whole_day=True)  # the mark on a relative date's too
    after, _ = _part(_edited(FILE.read_bytes(), table.name, [f], refresh), table.name)
    assert after.filters[0].whole_day is True


def _refreshed(table: xlio.PivotTable, refresh: PivotRefresh, stored: str) -> str:
    """A stored filter after a refresh on 2026-12-09, or nothing."""
    f = re.sub(r"^<filter ", '<filter evalOrder="-1" ', stored) if "evalOrder" not in stored else (
        stored)  # fmt: skip
    data = (
        '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + "".join("<pivotField/>" for _ in table.fields)
        + f'<filters count="1">{f}</filters></pivotTableDefinition>'
    ).encode()
    filters = read_pivot_table(ET.fromstring(data), "", table.cache).filters
    held = dataclasses.replace(table, filters=filters)
    after = _pivot_filters.refreshed(data, held, refresh, DAY.date(), False).decode()
    block = re.search(r'<filters count="1">(.*)</filters>', after)
    assert (block is None) == ("<filters" not in after)
    return block[1].replace(' evalOrder="-1"', "") if block is not None else ""


def _label(value: str, inner: str, field: int = TEXT) -> str:
    return (f'<filter fld="{field}" type="captionEqual" id="1" stringValue1="{value}"><autoFilter '
            f'ref="A1"><filterColumn colId="0">{inner}</filterColumn></autoFilter>'
            "</filter>")  # fmt: skip


def _custom(value: str) -> str:
    return f'<customFilters><customFilter val="{value}"/></customFilters>'


def _listed(value: str) -> str:
    return f'<filters><filter val="{value}"/></filters>'


@pytest.mark.parametrize(
    ("value", "after"),
    [("apple", _listed("apple")), ("(blank)", _listed("(blank)")), ("a~*b", _listed("a*b")),
     ("a*", _custom("a*")), ("a?b", _custom("a?b")), ("2.5", _custom("2.5")),
     ("50%", _custom("0.5")), ("1,234.50", _custom("1234.5")), ("$5.00", _custom("5")),
     (" 7", _custom("7")), ("5E0", _custom("5")), ("1/2", _custom("0.5")), ("5/1", _custom("5")),
     ("5/1/2024", _custom("45413")), ("1-May-24", _custom("45413")),
     ("May 1, 2024", _custom("45413")), ("10:05", _custom("0.4201388888888889")),
     ("TRUE", _custom("TRUE")), ("#N/A", _custom("#N/A")), ("5x", _listed("5x")),
     ("9" * 300, _custom("9" * 300))],
)  # fmt: skip
def test_an_equals_filter_refreshed(excel, value, after):
    table, refresh, _ = excel["l_equals"]
    stored = _label(value, _custom(value))
    assert _refreshed(table, refresh, stored) == _label(value, after)


@pytest.mark.parametrize("value", ["50%", "5/1/2024", "TRUE", "0.5", "7*"])
def test_an_equals_filter_held_as_a_list_stays(excel, value):
    table, refresh, _ = excel["l_equals"]
    assert _refreshed(table, refresh, _label(value, _listed(value))) == _label(
        value, _listed(value)
    )


@pytest.mark.parametrize(
    ("kind", "before", "after"),
    [("NotEqual", ["50%"], ["0.5"]), ("NotEqual", ["true"], ["TRUE"]), ("NotEqual", ["a"], ["a"]),
     ("GreaterThan", ["1 1/2"], ["1.5"]), ("GreaterThan", ["(5)"], ["-5"]),
     ("LessThan", ["1/1/2025"], ["45658"]), ("GreaterThan", ["5x"], ["5x"]),
     ("Between", ["20%", "60%"], ["0.2", "0.6"]), ("Between", ["5", "m"], ["5", "m"]),
     ("NotBetween", ["1/1/2025", "1/1/2027"], ["45658", "46388"]),
     ("NotEqual", ["*5*"], ["*5*"]), ("BeginsWith", ["5/1*"], ["5/1*"])],
)  # fmt: skip
def test_a_label_filters_criterion_refreshed(excel, kind, before, after):
    """The value it reads as: cases of
    https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/windows/pivot_number_format.tsv."""
    table, refresh, _ = excel["l_equals"]

    def stored(values):
        inner = "".join(f'<customFilter val="{v}"/>' for v in values)
        return (_label("x", f"<customFilters>{inner}</customFilters>")
                .replace("captionEqual", f"caption{kind}"))  # fmt: skip

    assert _refreshed(table, refresh, stored(before)) == stored(after)


def test_a_relative_date_refreshed(excel):
    table, refresh, _ = excel["r_date_this_week"]
    form = ('<filter fld="1" type="thisWeek" id="1"><autoFilter ref="A1"><filterColumn colId="0">'
            '<dynamicFilter type="thisWeek"{}/></filterColumn></autoFilter></filter>')  # fmt: skip
    for stored in ("", ' val="46000" maxVal="46007"'):
        after = form.format(' val="46362" maxVal="46369"')
        assert _refreshed(table, refresh, form.format(stored)) == after


def test_filters_that_apply_nothing_are_dropped(excel):
    table, refresh, _ = excel["d_between"]
    auto = (
        f'<autoFilter ref="A1"><filterColumn colId="0">{_custom("6")}</filterColumn></autoFilter>'
    )
    for stored in (
        _label("2026", _custom("2026"), DATE),
        f'<filter fld="{NUMBER}" type="dateNewerThan" id="1">{auto}</filter>',
        f'<filter fld="{TEXT}" type="valueEqual" id="1" iMeasureFld="1">{auto}</filter>',
    ):
        assert _refreshed(table, refresh, stored) == ""


def test_evaluation_order_0_is_not_written(excel):
    table, refresh, _ = excel["l_equals"]
    stored = _label("a", _listed("a"))
    given = stored.replace(' id="1"', ' evalOrder="0" id="1"')
    assert _refreshed(table, refresh, given) == stored
