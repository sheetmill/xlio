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
    pivot_calc_items,
    pivot_combos,
    pivot_fields,
    pivot_filters,
    pivot_formats_drawn,
    pivot_formats_rows,
    pivot_function_formats,
    pivot_functions,
    pivot_group,
    pivot_group_changes,
    pivot_grouped_slicers,
    pivot_items_gone,
    pivot_label_formats,
    pivot_layouts,
    pivot_more_layouts,
    pivot_options,
    pivot_page_columns,
    pivot_page_formats,
    pivot_pages,
    pivot_refresh,
    pivot_shapes,
    pivot_slicer_filters,
    pivot_slicer_states,
    pivot_slicers,
    pivot_tabular,
    pivot_tabular_functions,
    pivot_totals,
    pivot_two_filters,
    pivot_values_first,
    pivot_values_form,
)

import xlio
import xlio.edit
from xlio._pivot_members import field_items, is_grouped
from xlio._pivot_write import normal_lines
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
        row_lines=_file_lines(result.row_lines),
        column_lines=_file_lines(result.column_lines),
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

    # known deviation: A pivot cache field of numbers and dates takes its dates' bounds
    return _normal(pivot_refresh.records(data), case == "order")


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
    if group is None or (group.range is None and not group.discrete):
        return None
    base = cache.fields[k if group.base is None else group.base].name
    if group.discrete:  # grouped by hand: each base item's group, the groups
        return pivot.Grouping(base, "discrete", discrete=group.discrete,
                              items=[_to(v) for v in group.items])  # fmt: skip
    r = group.range
    assert r is not None
    start = None if r.auto_start else r.start
    return pivot.Grouping(base, r.group_by, start, None if r.auto_end else r.end, r.interval)


def _shared(cache: xlio.PivotCache, k: int) -> tuple[Any, ...]:
    """What ``compute`` takes as a field's shared items: a field grouping adds, its groups'
    texts; a source column, its values (grouped by itself too)."""
    f = cache.fields[k]
    if f.group is not None and f.group.range is not None and not f.database_field:
        return f.group.items
    return f.items


_SHOWN = {
    "normal": "no_calculation", "percentOfTotal": "percent_of_grand_total",
    "percentOfCol": "percent_of_column_total", "percentOfRow": "percent_of_row_total",
    "percent": "percent_of", "percentOfParentRow": "percent_of_parent_row_total",
    "percentOfParentCol": "percent_of_parent_column_total",
    "percentOfParent": "percent_of_parent_total", "difference": "difference_from",
    "percentDiff": "percent_difference_from", "runTotal": "running_total_in",
    "percentOfRunningTotal": "percent_running_total_in",
    "rankAscending": "rank_smallest_to_largest", "rankDescending": "rank_largest_to_smallest",
    "index": "index",
}  # fmt: skip
_FUNCTIONS = {"sum": "sum", "countA": "count", "avg": "average", "max": "max", "min": "min",
              "product": "product", "count": "count_numbers", "stdDev": "stdev",
              "stdDevP": "stdevp", "var": "var", "varP": "varp"}  # fmt: skip


_FILE = {v: k for k, v in _FUNCTIONS.items()}  # compute's function names to the file's


def _file_lines(lines: Any) -> list[xlio.PivotLine]:
    """compute's lines as the file's (``rowItems``): an item a ``data`` line, a subtotal its
    function's type or ``default``, compute's ``ALL_ITEMS`` the file's."""
    out = []
    for line in lines:
        kind = {"item": "data", "grand": "grand"}.get(line.kind)
        if kind is None:
            kind = _FILE[line.function] if line.function else "default"
        members = tuple(xlio.ALL_ITEMS if m == pivot.ALL_ITEMS else m for m in line.members)
        out.append(xlio.PivotLine(kind, 0, members))
    return out


def _data_field(table: xlio.PivotTable, d: xlio.DataField) -> Any:
    names = [f.name for f in table.cache.fields]
    shown = _SHOWN[d.show_data_as]
    item: Any = None
    if shown in ("percent_of", "difference_from", "percent_difference_from"):
        item = {1048828: "previous", 1048829: "next"}.get(d.base_item, d.base_item)
    base = names[d.base_field] if shown != "no_calculation" and d.base_field >= 0 else None
    function = pivot.FILE_DATA_FUNCTIONS[d.function]  # the file's name to compute's
    return pivot.DataField(names[d.field], function, shown, base, item)


def _subtotals(field: xlio.PivotField) -> Any:
    if "default" in field.subtotals or not field.subtotals:
        return bool(field.subtotals)
    return tuple(_FUNCTIONS[f] for f in field.subtotals)


def _sorts(data: bytes, table: xlio.PivotTable) -> dict[str, tuple[int, dict[str, int]]]:
    """Each field sorted by a data field's values (its ``autoSortScope``): the data field, and
    the other axis's items it sorts at, by name (the reader lists the scope as unparsed)."""
    import re
    import zipfile

    names = [f.name for f in table.cache.fields]
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        part = next(z.read(n) for n in z.namelist() if n.startswith("xl/pivotTables/p"))
    block = re.search(rb"<pivotFields\b.*?</pivotFields>", part, re.S)
    assert block is not None
    found = re.findall(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", block[0], re.S)
    out = {}
    for k, element in enumerate(found):
        scope = re.search(rb"<autoSortScope>.*?</autoSortScope>", element, re.S)
        if scope is None:
            continue
        refs = re.findall(rb'<reference field="(\d+)"[^>]*><x v="(\d+)"/>', scope[0])
        by = next(int(x) for f, x in refs if int(f) == 4294967294)
        at = {names[int(f)]: int(x) for f, x in refs if int(f) != 4294967294}
        out[names[k]] = (by, at)
    return out


def _values_place(table: xlio.PivotTable) -> dict[str, Any]:
    """Where the values field is (``dataOnRows``, its place among the axis's fields)."""
    for axis, fields in (("rows", table.row_fields), ("columns", table.column_fields)):
        if -2 in fields:
            place = list(fields).index(-2)
            return {"values_axis": axis,
                    "values_position": None if place == len(fields) - 1 else place}  # fmt: skip
    return {}


def _chosen(
    table: xlio.PivotTable, caches: tuple[xlio.SlicerCache, ...], source: Any
) -> dict[str, set[int]]:
    """Each field a slicer filters: its shared items the slicer leaves out, by index.

    None where all are chosen, or where every one chosen has left the source.
    """
    out = {}
    for c in caches:
        k = [f.name for f in table.cache.fields].index(c.source_name)
        shared = field_items(table.cache.fields[k])
        if is_grouped(table.cache.fields[k]):  # every group stays listed
            out[c.source_name] = {i.index for i in c.items if not i.selected}
            continue
        own = {i.name for i in table.calculated_items if i.field == k}
        left = [
            i.index
            for i in c.items
            if i.selected and (shared[i.index] in own or shared[i.index] in source[c.source_name])
        ]
        out[c.source_name] = set(range(len(shared))) - set(left) if left else set()
        if all(i.selected for i in c.items):
            out[c.source_name] = set()
    return out


def _filters(table: xlio.PivotTable, k: int, spans: dict) -> tuple:
    """A field's filters as ``compute`` takes them: a timeline's dates, and the table's own."""
    span = spans.get(table.cache.fields[k].name)
    out = [pivot.Filter("date_between", *span, whole_day=True)] if span else []
    for f in table.filters:
        if f.field != k or (span and f.filter_type == "dateBetween"):
            continue
        assert f.auto_filter is not None
        (column,) = f.auto_filter.columns
        values: list[Any] = [f.value1, f.value2]
        if column.top10 is not None:
            values = [column.top10.value, None]
        elif f.filter_type.startswith("value"):
            values = [*(float(c.value or 0) for c in column.custom), None]
        elif f.filter_type.startswith("caption"):  # the criterion Excel applies, not value1
            if column.values:
                (listed,) = column.values
                values = [listed, None]
            else:
                values = [c.value for c in column.custom]
                values = [*(_literal(f.filter_type, v) for v in values), None]
        elif f.filter_type.startswith("date"):
            epoch = datetime.datetime(1899, 12, 30)
            days = (float(c.value or 0) for c in column.custom)
            values = [*(epoch + datetime.timedelta(days=d) for d in days), None]
        kind = pivot.FILE_FILTER_KINDS[f.filter_type]
        out.append(pivot.Filter(kind, values[0], values[1], f.data_field, bool(f.whole_day),
                                match_shown_text=bool(column.values)))  # fmt: skip
    return tuple(out)


def _literal(filter_type: str, criterion: str | None) -> str | None:
    """A label filter's criterion without the wildcards its kind puts around it."""
    if criterion is None:
        return None
    kind = filter_type.removeprefix("caption").removeprefix("Not")
    if kind in ("EndsWith", "Contains"):
        criterion = criterion.removeprefix("*")
    return criterion.removesuffix("*") if kind in ("BeginsWith", "Contains") else criterion


def _number_format(styles: xlio.Styles, table: xlio.PivotTable, k: int, platform: str) -> Any:
    """The pivot field's own number format code, in which label filters read numbers."""
    import xlformat

    n = table.fields[k].number_format
    if n is None:
        return None
    return styles.number_formats.get(n) or xlformat.builtin_format(n, platform=platform)


def _chain(
    table: xlio.PivotTable,
    excel: PivotRefresh,
    platform: str,
    sorts: dict | None = None,
    slicers: tuple[xlio.SlicerCache, ...] = (),
    timelines: tuple[xlio.TimelineCache, ...] = (),
    *,
    styles: xlio.Styles,
) -> PivotRefresh:
    """``table`` refreshed through ``compute`` from the source Excel's refresh read.

    ``slicers`` and ``timelines``: the caches that filter it, whose choice ``compute`` takes as
    items hidden and as date filters.
    """
    cache = table.cache
    chosen = _chosen(table, slicers, excel.source)
    spans = {t.source_name: t.selection for t in timelines}
    sorts = sorts or {}
    names = [f.name for f in cache.fields]
    pages = [p.field for p in table.page_fields]
    axis = [i for i in (*table.row_fields, *table.column_fields, *pages) if i >= 0]
    bases = [k for k, f in enumerate(cache.fields)
             if k not in axis and (f.name in chosen or f.name in spans
                                   or (f.database_field and f.group is not None))]  # fmt: skip
    # the groups on no axis no slicer filters: the cache holds them all the same
    groups = [k for k, f in enumerate(cache.fields)
              if k not in axis and k not in bases and not f.database_field
              and f.group is not None]  # fmt: skip

    def hidden(i: int, item: xlio.PivotItem) -> bool:
        out = chosen.get(names[i])
        pages = {p.field for p in table.page_fields if p.item is not None}
        return item.hidden if out is None or i in pages else item.index in out

    # a slicer that chooses every item, its only one gone from the source, shows all of a page
    shown = {names[p.field]: p.item if chosen.get(names[p.field]) != set() else None
             for p in table.page_fields}  # fmt: skip
    result = pivot.compute(
        {n: [_to(v) for v in column] for n, column in excel.source.items()},
        rows=[names[i] for i in table.row_fields if i >= 0],
        columns=[names[i] for i in table.column_fields if i >= 0],
        values=[_data_field(table, d) for d in table.data_fields],
        items={names[i]: [pivot.Item(_to(x.value), x.missing, x.index or 0, hidden(i, x),
                                     x.show_details, x.caption)
                          for x in table.fields[i].items if x.type == "data"]
               for i in (*axis, *bases)},
        shared_items={names[i]: [_to(v) for v in _shared(cache, i)] for i in (*axis, *bases)},
        platform=platform,
        fields={names[i]: pivot.Field(
            subtotals=_subtotals(table.fields[i]),
            subtotal_top=table.fields[i].subtotal_top,
            form=_form(table.fields[i]),
            sort=table.fields[i].sort_type,
            grouping=_grouping(cache, i),
            sort_by=sorts.get(names[i], (None, None))[0],
            sort_at=sorts.get(names[i], (None, None))[1] or None,
            filters=_filters(table, i, spans),
            number_format=_number_format(styles, table, i, platform),
            hidden_by_slicer=names[i] in chosen or bool(spans.get(names[i])),
        ) for i in (*axis, *(k for k in bases if names[k] in chosen or spans.get(names[k])
                           or is_grouped(cache.fields[k])), *groups)},
        pages=shown,
        grand_totals_for_columns=table.row_grand_totals,  # xlio's names are the file's
        grand_totals_for_rows=table.column_grand_totals,
        calculated_fields={f.name: f.formula for f in cache.fields if f.formula is not None},
        calculated_items=[pivot.CalculatedItem(names[c.field], c.name, c.formula)
                          for c in table.calculated_items],
        sort_using_custom_lists=table.custom_list_sort,
        **_values_place(table),
    )  # fmt: skip
    items = {
        n: [xlio.PivotItem("data", i.shared, _back(i.value), missing=i.missing, hidden=i.hidden,
                           show_details=i.show_details)
            for i in found]
        for n, found in result.items.items()
    }  # fmt: skip
    shared = {
        n: [_back(v) for v in s]
        for n, s in result.shared_items.items()
        if cache.fields[names.index(n)].database_field
    }
    groups = {}
    for name, found in result.groups.items():
        group = cache.fields[names.index(name)].group
        assert group is not None
        if group.discrete:  # grouped by hand: the base items' groups anew
            groups[name] = dataclasses.replace(group, items=tuple(_back(v) for v in found.items),
                                               discrete=tuple(found.discrete))  # fmt: skip
            continue
        assert group.range is not None
        bounds = dataclasses.replace(group.range, start=found.start, end=found.end)
        groups[name] = dataclasses.replace(group, items=found.items, range=bounds)
    shown = {n: k for n, k in shown.items() if n in result.items}  # not a group's that left
    return PivotRefresh(
        source=excel.source,
        items=items,
        shared_items=shared,
        groups=groups,
        row_lines=_file_lines(result.row_lines),
        column_lines=_file_lines(result.column_lines),
        values={k: _back(v) for k, v in result.values.items()},
        refreshed_by="user",
        number_formats=excel.number_formats,
        calculated_items=[xlio.CalculatedItem(names.index(c.field), c.name, c.formula)
                          for c in result.calculated_items],
        page_items=shown,
        kept_records=result.kept_records,
    )  # fmt: skip


_SUITES = [
    pivot_formats_drawn, pivot_formats_rows, pivot_function_formats, pivot_more_layouts,
    pivot_page_columns, pivot_values_form,
    pivot_totals, pivot_tabular, pivot_fields, pivot_filters, pivot_combos, pivot_functions,
    pivot_pages, pivot_group, pivot_page_formats, pivot_layouts, pivot_shapes, pivot_options,
    pivot_values_first, pivot_tabular_functions, pivot_group_changes, pivot_items_gone,
    pivot_label_formats,
]  # fmt: skip
_COMPUTE_REFUSES = {  # a value shown relative to a column field with subtotals, two data fields
    "cc_diff_region_prev", "cc_run_region", "cc_of_region_0", "cc_diff_region_0",
    "cc_pdiff_region_next", "cc_rank_region", "cc_parent_region", "cc_run_pct_region",
    "cc_count_run_region",
}  # fmt: skip


_AREAS = [(m, c) for m in _SUITES for c in m.CASES]


def _before(suite: Any, case: str) -> Any:
    if suite is pivot_group:
        return pivot_group.FILES / f"{case}.grouped.xlsx"
    if hasattr(suite, "_base"):
        return io.BytesIO(suite._base(case))
    return suite.FILES / f"{case}.before.xlsx"


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), _AREAS, ids=[f"{m.SUITE}-{c}" for m, c in _AREAS])
def test_every_pivot_area_computed_as_excel_refreshes_it(suite, case, platform):
    from tests.test_pivot_refresh import CAPTURES, _captured, _flipped, _for_mac, _normal, _rows
    from tests.test_pivot_refresh import _refresh as _excel

    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    if hasattr(suite, "_base") or suite is pivot_group:
        excel = _captured(rows)
    else:
        excel = _excel(suite.FILES / f"{case}.after.xlsx")
    book = xlio.open(_before(suite, case))
    (table,), styles = book["Pivot"].pivot_tables, book.styles
    data = suite._base(case) if hasattr(suite, "_base") else b""
    if suite is pivot_options and case in _COMPUTE_REFUSES:
        with pytest.raises(xlrecalc.UnsupportedError, match="column field with subtotals"):
            _chain(table, excel, platform, _sorts(data, table), styles=styles)
        return
    refresh = _chain(table, excel, platform, _sorts(data, table) if data else None, styles=styles)
    if case == "blank_numbers_text":  # a file Excel does not open again (and two runs of Excel
        # for Windows put the text in different groups: CAPTURING.md)
        with (xlio.edit.open(_before(suite, case), platform=platform) as package,
              pytest.raises(ValueError, match="joins the numbers")):  # fmt: skip
            package.sheet("Pivot").refresh_pivot("PT", refresh)
        return
    if suite is pivot_label_formats:  # a subtotal's date or number, the caller's too
        from tests.test_pivot_items_gone import _texts

        refresh = _texts(rows, refresh)
    if suite is pivot_options:  # the years' texts, the caller's (through xlformat)
        from tests.test_pivot_refresh import _years

        refresh = _years(refresh)
    for name in ("items", "shared_items"):
        ours, theirs = getattr(refresh, name), getattr(excel, name)
        assert {k: list(v) for k, v in ours.items()} == {k: list(v) for k, v in theirs.items()}
    if -2 not in table.row_fields:  # the values on the rows: a parent's totals at the top
        assert normal_lines(table, refresh).row_lines == normal_lines(table, excel).row_lines
        ours, held = ({k: v for k, v in r.values.items() if v is not None}  # or left out
                      for r in (refresh, excel))  # fmt: skip
        assert ours == held
    assert normal_lines(table, refresh).column_lines == normal_lines(table, excel).column_lines
    assert refresh.groups == excel.groups
    out = io.BytesIO()
    with xlio.edit.open(_before(suite, case), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)

    from tests.test_pivot_refresh import _resaved

    def plain(rows: list) -> list:  # ">" in an attribute: Windows escapes it, the Mac does not
        return [r.replace("&gt;", ">") for r in _resaved(_flipped(_for_mac(_normal(rows))))]

    records = getattr(suite, "records", pivot_refresh.records)
    ours, theirs = plain(records(out.getvalue())), plain(rows)
    if suite in (pivot_group_changes, pivot_items_gone, pivot_label_formats):
        from tests.test_pivot_group_changes import _plain
        from tests.test_pivot_items_gone import _renumbered

        ours, theirs = (_renumbered(_plain(r)) for r in (records(out.getvalue()), rows))
    if suite is pivot_page_columns:  # the base's older cells, above its moved table
        ours, theirs = (
            [x for x in r if x[:4] != "cell" or int(x.split("\t")[1].split(",")[1]) > 25]
            for r in (ours, theirs)
        )
    if case == "empty_none":  # the base's cells of its build beside the location (column D)
        ours, theirs = ([x for x in r if not x.startswith("cell\t4,")] for r in (ours, theirs))
    if case == "empty_pages":
        from tests.test_pivot_refresh import _untouched

        ours, theirs = _untouched(ours), _untouched(theirs)
    assert ours == theirs


def test_dates_excel_grouped_on_its_own_computed():
    """The grouping a ticked date field gets (capture ``pivot_autogroup``, Windows), some of
    its groups collapsed (``sd="0"``)."""
    from tests.test_pivot_refresh import CAPTURES, _captured, _normal, _rows

    rows = _rows(CAPTURES / "windows" / "pivot_autogroup.tsv", "auto")
    path = pivot_group.FILES / "auto.grouped.xlsx"
    book = xlio.open(path)
    (table,) = book["Pivot"].pivot_tables
    refresh = _chain(table, _captured(rows), "windows", styles=book.styles)
    out = io.BytesIO()
    with xlio.edit.open(path) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    assert _normal(pivot_refresh.records(out.getvalue())) == _normal(rows)


_SLICED = [(m, c) for m, cases in (
    (pivot_slicers, pivot_slicers.CASES), (pivot_slicer_states, pivot_slicer_states.NAMES),
    (pivot_calc_items, pivot_calc_items.CASES),
    (pivot_slicer_filters, pivot_slicer_filters.CASES),
    (pivot_two_filters, pivot_two_filters.CASES),
) for c in cases]  # fmt: skip


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), _SLICED, ids=[f"{m.SUITE}-{c}" for m, c in _SLICED])
def test_slicers_timelines_and_calculated_items_computed(suite, case, platform):
    """The tables slicers and timelines filter, and those with calculated items, their refresh
    computed (captures ``pivot_slicers``, ``pivot_slicer_states``, ``pivot_calc_items``)."""
    from tests import test_pivot_calc_items as items
    from tests.test_pivot_refresh import CAPTURES, _rows
    from tests.test_pivot_slicers import _before, _captured, _refreshed

    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    calculated = suite is pivot_calc_items
    data = suite.before(case) if calculated else _before(suite.SUITE, case)
    with xlio.open(io.BytesIO(data)) as book:
        tables = {(s.name, t.name): t for s in book for t in s.pivot_tables}
        slicers, timelines, styles = book.slicer_caches, book.timeline_caches, book.styles
    if calculated and case in items.REFUSED:
        excel = _captured(_rows(folder / "pivot_calc_items.tsv", "u_rc"), suite.before("u_rc"))
        with pytest.raises(xlrecalc.UnsupportedError):
            _chain(tables["Pivot", "PT"], excel["Pivot", "PT"], platform, styles=styles)
        return
    refreshes = {}
    for key, excel in _captured(rows, data).items():
        table = tables[key]
        sorts = {}
        for f in table.fields:
            if f.sort_by is not None:
                line = {table.fields[k].name: i for k, i in f.sort_by.line}
                sorts[f.name] = (f.sort_by.data_field, line)
        refreshes[key] = _chain(
            table, excel, platform, sorts,
            tuple(c for c in slicers if key in c.tables),
            tuple(c for c in timelines if key in c.tables), styles=styles,
        )  # fmt: skip
    after = _refreshed(data, refreshes, platform)
    assert items._compared(pivot_slicers.records(after), case) == items._compared(rows, case)


_GROUPED = [(c, steps.index(pivot_grouped_slicers._REFRESH) + 1)
            for c, (_, steps) in pivot_grouped_slicers.CASES.items()
            if pivot_grouped_slicers._REFRESH in steps]  # fmt: skip


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("case", "n"), _GROUPED)
def test_slicers_on_grouped_fields_computed(case, n, platform):
    """Capture ``pivot_grouped_slicers``, its refreshes computed."""
    from tests import test_pivot_grouped_slicers as suite

    rows, data = suite._given(case, n, platform), suite._base(case, n)
    with xlio.open(io.BytesIO(data)) as book:
        tables = {(s.name, t.name): t for s in book for t in s.pivot_tables}
        slicers, timelines, styles = book.slicer_caches, book.timeline_caches, book.styles
    refreshes = {}
    for key, excel in suite._captured(rows, data).items():
        refreshes[key] = _chain(
            tables[key], excel, platform, {}, tuple(c for c in slicers if key in c.tables),
            tuple(c for c in timelines if key in c.tables), styles=styles,
        )  # fmt: skip
    after = suite._refreshed(data, refreshes, platform)
    assert suite._alike(pivot_grouped_slicers.slicers.records(after)) == suite._alike(rows)
