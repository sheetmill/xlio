"""A pivot refresh end to end: xlio's reader, ``xlrecalc.pivot.compute``, ``refresh_pivot``.

As an editing tool chains them: the pivot table read before the refresh, its source read from
Excel's own refreshed copy (the changed range), ``compute`` given both, and its result written by
``refresh_pivot``; the parts and cells come out as Excel's refresh wrote them (capture
``pivot_refresh``, Windows). Skipped without xlrecalc. xlrecalc pins a released xlio, so install
it without its dependencies beside this checkout's::

    UV_PROJECT_ENVIRONMENT=<scratch> uv sync --locked --group dev
    uv pip install -p <scratch> --no-deps -e ../xlrecalc "xlformat>=0.15,<1"
    UV_PROJECT_ENVIRONMENT=<scratch> uv run --no-sync pytest tests/test_pivot_chain.py

Which source cells are dates is the caller's (by each cell's number format, through xlformat);
here a stand-in reads the fixtures' formats (built-in date formats and codes with a year).

Every other pivot area captured runs the same chain with the table's settings given to
``compute`` (each field's subtotals, form, sort and grouping, the page fields, the grand totals,
the hidden items): the source is the records Excel's own refresh read, and the parts and cells
come out as Excel wrote them on each platform.
"""

from __future__ import annotations

import dataclasses
import datetime
import io
from pathlib import Path
from typing import Any

import pytest
from capture import (
    pivot_combos,
    pivot_fields,
    pivot_filters,
    pivot_functions,
    pivot_group,
    pivot_pages,
    pivot_refresh,
    pivot_tabular,
    pivot_totals,
)

import xlio
import xlio.edit
from xlio.edit import PivotRefresh

pivot = pytest.importorskip("xlrecalc.pivot")
xlrecalc = pytest.importorskip("xlrecalc")

FILES = Path(__file__).parent / "files" / "pivot_refresh"


def _to(value: Any) -> Any:
    return xlrecalc.ErrorValue(value.text) if isinstance(value, xlio.ErrorCode) else value


def _back(value: Any) -> Any:
    return xlio.ErrorCode(str(value)) if isinstance(value, xlrecalc.ErrorValue) else value


def _is_date(xf: xlio.CellFormat) -> bool:
    return 14 <= xf.number_format_id <= 22 or "y" in (xf.number_format or "").lower()


def _source(book: xlio.Workbook, ref: str, names: list[str]) -> tuple[dict, dict]:
    """The source range's columns by field name, and each column's shared number format."""
    from xlio._clear import parse_box

    box = parse_box(ref)
    assert box is not None
    cells = {(c.row, c.column): c for c in book["Data"].cells(ref)}
    formats = book.styles.cell_formats
    columns, number_formats = {}, {}
    for k, name in enumerate(names):
        values, ids = [], set()
        for row in range(box[0] + 1, box[2] + 1):
            cell = cells.get((row, box[1] + k))
            xf = formats[cell.style if cell is not None else 0]
            ids.add(xf.number_format_id)
            value = None if cell is None else cell.value
            if isinstance(value, float) and _is_date(xf):
                value = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=value)
            values.append(value)
        columns[name] = values
        number_formats[name] = ids.pop() if len(ids) == 1 else 0
    return columns, number_formats


def _refresh(state: bytes | Path, changed: Path) -> bytes:
    """``state``'s pivot table refreshed from ``changed``'s source through ``compute``."""
    data = state.read_bytes() if isinstance(state, Path) else state
    (table,) = xlio.open(io.BytesIO(data))["Pivot"].pivot_tables
    names = [f.name for f in table.cache.fields]
    assert table.cache.source is not None
    assert table.cache.source.ref is not None
    source, number_formats = _source(xlio.open(changed), table.cache.source.ref, names)
    axis = [i for i in (*table.row_fields, *table.column_fields) if i >= 0]
    result = pivot.compute(
        {n: [_to(v) for v in column] for n, column in source.items()},
        rows=[names[i] for i in table.row_fields if i >= 0],
        columns=[names[i] for i in table.column_fields if i >= 0],
        values=[(names[d.field], d.function) for d in table.data_fields],
        items={names[i]: [pivot.Item(_to(x.value), x.missing, x.index or 0)
                          for x in table.fields[i].items if x.type == "data"] for i in axis},
        shared_items={names[i]: [_to(v) for v in table.cache.fields[i].items] for i in axis},
    )  # fmt: skip
    refresh = PivotRefresh(
        source=source,
        items={n: [xlio.PivotItem("data", i.shared, _back(i.value), missing=i.missing)
                   for i in items] for n, items in result.items.items()},
        shared_items={n: [_back(v) for v in s] for n, s in result.shared_items.items()},
        row_lines=[(line.members, line.kind) for line in result.row_lines],
        column_lines=[(line.members, line.kind) for line in result.column_lines],
        values={k: _back(v) for k, v in result.values.items()},
        refreshed_by="user",
        number_formats=number_formats,
    )  # fmt: skip
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    return out.getvalue()


def _records(data: bytes, case: str) -> list[tuple[str, ...]]:
    from tests.test_pivot_refresh import _normal

    return _normal(pivot_refresh.records(data), case == "order")  # the known deviation


@pytest.mark.parametrize("case", [c for c in pivot_refresh.CASES if c != "return"])
def test_a_computed_refresh_as_excel_writes_it(case):
    after = FILES / f"{case}.after.xlsx"
    ours = _refresh(FILES / f"{case}.before.xlsx", after)
    assert _records(ours, case) == _records(after.read_bytes(), case)


def test_two_computed_refreshes_in_turn():
    middle = _refresh(FILES / "return.before.xlsx", FILES / "return.middle.xlsx")
    ours = _refresh(middle, FILES / "return.after.xlsx")
    after = (FILES / "return.after.xlsx").read_bytes()
    assert _records(ours, "return") == _records(after, "return")


def _form(field: xlio.PivotField) -> str:
    return "tabular" if not field.outline else "compact" if field.compact else "outline"


def _grouping(cache: xlio.PivotCache, k: int) -> Any:
    group = cache.fields[k].group
    if group is None or group.range is None:
        return None
    r = group.range
    base = cache.fields[k if group.base is None else group.base].name
    start = None if r.auto_start else r.start
    return pivot.Grouping(base, r.group_by, start, None if r.auto_end else r.end, r.interval)


def _shared(cache: xlio.PivotCache, k: int) -> tuple[Any, ...]:
    """What ``compute`` takes as a field's shared items: a grouped field's, its groups' texts."""
    f = cache.fields[k]
    if f.group is not None and f.group.range is not None:
        return f.group.items
    return f.items


def _grouped_bases(table: xlio.PivotTable, source: dict, items: dict, shared: dict) -> None:
    """A grouped source field's own items, which ``compute`` does not give (capture
    ``pivot_group``): its shared items the source's values anew, first seen first; where it has
    items (the field a period groups), those still in the source in place, the others dropped,
    new ones after them."""
    from xlio._pivot_write import identity

    for k, f in enumerate(table.cache.fields):
        if not f.database_field or f.group is None:
            continue
        fresh: list[Any] = []
        keys: dict[tuple[Any, ...], int] = {}
        for value in source[f.name]:
            if identity(value) not in keys:
                keys[identity(value)] = len(fresh)
                fresh.append(value)
        shared[f.name] = fresh
        old = [x for x in table.fields[k].items if x.type == "data"]
        if f.group.range is None and old:
            kept = [keys[identity(x.value)] for x in old if identity(x.value) in keys]
            kept += [j for j in range(len(fresh)) if j not in kept]
            items[f.name] = [xlio.PivotItem("data", j, fresh[j]) for j in kept]


def _chain(table: xlio.PivotTable, excel: PivotRefresh, platform: str) -> PivotRefresh:
    """``table`` refreshed through ``compute`` from the source Excel's refresh read."""
    cache = table.cache
    names = [f.name for f in cache.fields]
    pages = [p.field for p in table.page_fields]
    axis = [i for i in (*table.row_fields, *table.column_fields, *pages) if i >= 0]
    result = pivot.compute(
        {n: [_to(v) for v in column] for n, column in excel.source.items()},
        rows=[names[i] for i in table.row_fields if i >= 0],
        columns=[names[i] for i in table.column_fields if i >= 0],
        values=[(names[d.field], d.function) for d in table.data_fields],
        items={names[i]: [pivot.Item(_to(x.value), x.missing, x.index or 0, x.hidden)
                          for x in table.fields[i].items if x.type == "data"] for i in axis},
        shared_items={names[i]: [_to(v) for v in _shared(cache, i)] for i in axis},
        platform=platform,
        fields={names[i]: pivot.Field(
            subtotals="default" in table.fields[i].subtotals,
            subtotal_top=table.fields[i].subtotal_top,
            form=_form(table.fields[i]),
            sort=table.fields[i].sort_type,
            grouping=_grouping(cache, i),
        ) for i in axis},
        pages={names[p.field]: p.item for p in table.page_fields},
        row_grand_totals=table.row_grand_totals,
        column_grand_totals=table.column_grand_totals,
    )  # fmt: skip
    items = {
        n: [xlio.PivotItem("data", i.shared, _back(i.value), missing=i.missing, hidden=i.hidden)
            for i in found]
        for n, found in result.items.items()
    }  # fmt: skip
    shared = {
        n: [_back(v) for v in s]
        for n, s in result.shared_items.items()
        if cache.fields[names.index(n)].database_field
    }
    _grouped_bases(table, dict(excel.source), items, shared)
    groups = {}
    for name, found in result.groups.items():
        group = cache.fields[names.index(name)].group
        assert group is not None
        assert group.range is not None
        bounds = dataclasses.replace(group.range, start=found.start, end=found.end)
        groups[name] = dataclasses.replace(group, items=found.items, range=bounds)
    return PivotRefresh(
        source=excel.source,
        items=items,
        shared_items=shared,
        groups=groups,
        row_lines=[(line.members, line.kind) for line in result.row_lines],
        column_lines=[(line.members, line.kind) for line in result.column_lines],
        values={k: _back(v) for k, v in result.values.items()},
        refreshed_by="user",
        number_formats=excel.number_formats,
    )


_SUITES = [
    pivot_totals, pivot_tabular, pivot_fields, pivot_filters, pivot_combos, pivot_functions,
    pivot_pages, pivot_group,
]  # fmt: skip
_AREAS = [(m, c) for m in _SUITES for c in m.CASES if c != "discrete"]  # discrete: refused


def _before(suite: Any, case: str) -> Any:
    if suite is pivot_group:
        return pivot_group.FILES / f"{case}.grouped.xlsx"
    if hasattr(suite, "_base"):
        return io.BytesIO(suite._base(case))
    return suite.FILES / f"{case}.before.xlsx"


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), _AREAS, ids=[f"{m.SUITE}-{c}" for m, c in _AREAS])
def test_every_pivot_area_computed_as_excel_refreshes_it(suite, case, platform):
    from tests.test_pivot_refresh import CAPTURES, _captured, _for_mac, _normal, _rows
    from tests.test_pivot_refresh import _refresh as _excel

    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    if hasattr(suite, "_base") or suite is pivot_group:
        excel = _captured(rows)
    else:
        excel = _excel(suite.FILES / f"{case}.after.xlsx")
    (table,) = xlio.open(_before(suite, case))["Pivot"].pivot_tables
    refresh = _chain(table, excel, platform)
    for name in ("items", "shared_items"):
        ours, theirs = getattr(refresh, name), getattr(excel, name)
        assert {k: list(v) for k, v in ours.items()} == {k: list(v) for k, v in theirs.items()}
    assert list(refresh.row_lines) == list(excel.row_lines)
    assert list(refresh.column_lines) == list(excel.column_lines)
    assert dict(refresh.values) == dict(excel.values)
    assert refresh.groups == excel.groups
    out = io.BytesIO()
    with xlio.edit.open(_before(suite, case), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)

    def plain(rows: list) -> list:  # ">" in an attribute: Windows escapes it, the Mac does not
        return [tuple("\t".join(r).replace("&gt;", ">").split("\t")) for r in rows]

    ours = plain(_for_mac(_normal(pivot_refresh.records(out.getvalue()))))
    assert ours == plain(_for_mac(_normal(rows)))


@pytest.mark.xfail(strict=True, reason="compute does not take collapsed items (sd) yet")
def test_dates_excel_grouped_on_its_own_computed():
    """The grouping a ticked date field gets (capture ``pivot_autogroup``, Windows): Excel
    collapses some of its groups (``sd="0"``), which ``compute`` lays out expanded."""
    from tests.test_pivot_refresh import CAPTURES, _captured, _normal, _rows

    rows = _rows(CAPTURES / "windows" / "pivot_autogroup.tsv", "auto")
    path = pivot_group.FILES / "auto.grouped.xlsx"
    (table,) = xlio.open(path)["Pivot"].pivot_tables
    refresh = _chain(table, _captured(rows), "windows")
    out = io.BytesIO()
    with xlio.edit.open(path) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    assert _normal(pivot_refresh.records(out.getvalue())) == _normal(rows)
