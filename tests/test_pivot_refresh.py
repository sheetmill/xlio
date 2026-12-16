"""``refresh_pivot`` against Excel's own refreshes (capture ``pivot_refresh``).

Each case's refresh, as Excel made it (``tests/files/pivot_refresh/<case>.after.xlsx``), is read
back into a :class:`xlio.edit.PivotRefresh` (the source as the cache's records, the items, the
lines and the values Excel shows) and written by xlio on the table before the refresh
(``<case>.before.xlsx``): the cache definition, the records, the table definition and the cells
with their formats come out as Excel's, but for the refresh time and the cache's id, which Excel
gives anew on every save.
"""

from __future__ import annotations

import dataclasses
import datetime
import functools
import io
import re
import zipfile
from collections.abc import Iterable
from pathlib import Path
from typing import Any

import pytest
from capture import (
    pivot_axis_formats,
    pivot_build,
    pivot_build_options,
    pivot_classic,
    pivot_col_formats,
    pivot_collapsed_formats,
    pivot_combos,
    pivot_fields,
    pivot_filters,
    pivot_format_shapes,
    pivot_formats_columns,
    pivot_formats_rest,
    pivot_functions,
    pivot_grand_formats,
    pivot_group,
    pivot_header_labels,
    pivot_layout_options,
    pivot_layouts,
    pivot_merge_more,
    pivot_missing_formats,
    pivot_more_formats,
    pivot_null_string,
    pivot_options,
    pivot_outline,
    pivot_page_formats,
    pivot_pages,
    pivot_refresh,
    pivot_shapes,
    pivot_shared,
    pivot_source,
    pivot_source_change,
    pivot_spill,
    pivot_tabular,
    pivot_tabular_formats,
    pivot_tabular_functions,
    pivot_three_fields,
    pivot_totals,
    pivot_values_first,
    pivot_values_rows,
)

import xlio
import xlio.edit
from xlio.edit import PivotRefresh

FILES = Path(__file__).parent / "files" / "pivot_refresh"
CAPTURES = Path(__file__).parent / "captures"
CASES = [c for c in pivot_refresh.CASES if c != "return"]


_TYPES = {"item": "data", "subtotal": "default", "grand": "grand"}


def as_lines(pairs: list) -> list[xlio.PivotLine]:
    """(members, kind) pairs as the lines a refresh takes: ``item`` a ``data`` line,
    ``subtotal`` a ``default`` one, a subtotal function's type as it is."""
    return [xlio.PivotLine(_TYPES.get(kind, kind), 0, tuple(m)) for m, kind in pairs]


def _lines(table: xlio.PivotTable, lines: tuple[xlio.PivotLine, ...], fields: int, rows: bool):
    """Each line and its kind: ``subtotal`` for a line holding a parent's totals, a subtotal
    function's type for its line."""
    axis = table.row_fields if rows else table.column_fields
    placed = [table.fields[i] for i in axis if i >= 0]
    if rows and not placed and -2 not in axis:  # no row fields: one line, as compute gives it
        return [((), "grand")]
    inner = len(axis) > 1 and -2 in axis  # the values field among them: each line once per field
    place = list(axis).index(-2) if inner else 0
    out = []
    previous: tuple[int, ...] = ()
    for line in lines:
        members = previous[: line.repeat] + line.members
        previous = members
        if inner and line.data_field:
            continue
        if inner and line.type != "grand" and len(members) > place:  # the data member out
            members = members[:place] + members[place + 1 :]
        if line.type == "grand":
            out.append(((), "grand"))
        elif line.type == "default":
            out.append((members, "subtotal"))
        elif line.type != "data":  # a subtotal function's line
            out.append((members, line.type))
        elif len(members) == fields:
            out.append((members, "item"))
        else:  # a parent's line, its totals' when on at the top (refresh_pivot reads it)
            out.append((members, "item"))
    return out


def _refresh(path: Path) -> PivotRefresh:
    """What Excel's refresh in ``path`` gives, as ``refresh_pivot`` takes it."""
    book = xlio.open(path)
    (table,) = book["Pivot"].pivot_tables
    records = list(table.cache.records())
    cells = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
    return _refresh_of(table, records, cells)


def _captured(
    rows: list[list[str]],
    table_part: str = "xl/pivotTables/pivotTable.xml",
    cache_part: str = "xl/pivotCache/pivotCacheDefinition.xml",
    records_part: str = "xl/pivotCache/pivotCacheRecords.xml",
) -> PivotRefresh:
    """What Excel's refresh recorded in a capture's rows gives (its parts and cells)."""
    import ast

    from xlio._pivot import read_cache, read_pivot_table, read_records

    parts = {r[1]: r[2] for r in rows if r[0] == "part"}

    def xml(name: str) -> bytes:
        text = parts[name]
        return text[text.index("<", 1) if text.startswith("<?") else 0 :].encode()

    import xml.etree.ElementTree as ET

    cache = read_cache(ET.fromstring(xml(cache_part)), "c", None)
    table = read_pivot_table(ET.fromstring(xml(table_part)), "t", cache)
    stream = io.BytesIO(xml(records_part))
    records = list(read_records(stream, "r", cache.fields, 1 << 20))
    cells = {}
    for r in rows:
        if r[0] == "cell":
            column, row = map(int, r[1].split(","))
            text = r[2]
            error = re.fullmatch(r"ErrorCode\.(\w+)", text)
            cells[row, column] = (
                getattr(xlio.ErrorCode, error[1]) if error else ast.literal_eval(text)
            )
    return _refresh_of(table, records, cells)


def _collapsed(table: xlio.PivotTable, members: tuple[int, ...]) -> bool:
    """Whether the innermost of a row line's ``members`` is a collapsed item."""
    if not members:
        return False
    field = [i for i in table.row_fields if i >= 0][len(members) - 1]
    return not table.fields[field].items[members[-1]].show_details


def _values_on_rows(table: xlio.PivotTable, cells: dict) -> tuple[list, dict]:
    """Excel's rows of a table with its values on the rows, as compute gives them: each line
    once, its values by data field."""
    from xlio._clear import parse_box

    box = parse_box(table.location.ref)
    assert box is not None
    first = box[0] + table.location.first_data_row
    column = box[1] + table.location.first_data_column
    width = len(table.column_items) if [i for i in table.column_fields if i >= 0] else 1
    place = list(table.row_fields).index(-2)  # the values field's, among the row fields
    seen: dict = {}
    lines: list = []
    values = {}
    previous: tuple[int, ...] = ()
    for s, line in enumerate(table.row_items):
        # past a collapsed item's own line, the level it hides
        hidden = (1048832,) * (line.repeat - len(previous))
        members = (*previous[: line.repeat], *hidden, *line.members)
        previous = members
        d = line.data_field
        outer = tuple(m for m in members[:place] if m != 1048832)
        if line.type == "blank":  # Excel's layout, not the computation's
            continue
        if line.type == "grand":
            logical = ((), "grand")
        elif line.type == "data" and len(members) > place and _collapsed(table, outer):
            logical = (outer, "item")  # its own line, its hidden levels left out
            d = members[place]
        elif line.type != "data":  # a subtotal's line, without the data member inside it
            cut = members[:place] + members[place + 1 :] if len(members) > place else members
            logical = (cut, "subtotal" if line.type == "default" else line.type)
        elif len(members) <= place:  # an item's own line (compact form): no values
            seen[members, "item"] = len(lines)
            lines.append((members, "item"))
            continue
        elif len(members) == place + 1 < len(table.row_fields):  # a data field's own line
            continue
        else:  # the data field's member at the values field's place
            logical = (members[:place] + members[place + 1 :], "item")
            d = members[place]
        if logical not in seen:  # a line's first data field starts it
            seen[logical] = len(lines)
            lines.append(logical)
        at = seen[logical]
        for j in range(width):
            values[at, j, d] = cells.get((first + s, column + j))
    return lines, values


def _column_slots(table: xlio.PivotTable) -> list[tuple[int, int]]:
    """Each sheet column's (column line, data field) where the values field is among the column
    fields, the lines numbered as ``_lines`` gives them."""
    place = list(table.column_fields).index(-2)
    seen: dict = {}
    out = []
    previous: tuple[int, ...] = ()
    for line in table.column_items:
        members = previous[: line.repeat] + line.members
        previous = members
        d = line.data_field
        if line.type == "grand":
            key: tuple = ((), "grand")
        else:
            if line.type == "data" and len(members) > place:
                d = members[place]
            cut = members[:place] + members[place + 1 :] if len(members) > place else members
            key = (cut, line.type)
        seen.setdefault(key, len(seen))
        out.append((seen[key], d))
    return out


def _refresh_of(
    table: xlio.PivotTable, records: list, cells: dict, driven: Iterable[str] = ()
) -> PivotRefresh:
    """``driven``: the fields its slicers and timelines filter, on no axis perhaps."""
    cache = table.cache
    names = [f.name for f in cache.fields if f.database_field]
    source = {n: [r[k] for r in records] for k, n in enumerate(names)}
    stored = [k for k, f in enumerate(cache.fields) if f.database_field]
    grouped = [k for k in stored if cache.fields[k].group is not None]
    grouped += [k for k, f in enumerate(cache.fields) if f.name in driven and k not in grouped]
    pages = [p.field for p in table.page_fields]
    axis = [i for i in (*table.row_fields, *table.column_fields, *pages) if i >= 0]
    rows = [i for i in table.row_fields if i >= 0]
    cols = [i for i in table.column_fields if i >= 0]
    row_lines = _lines(table, table.row_items, len(rows), True)
    column_lines = [((), "grand")]
    if cols:
        column_lines = _lines(table, table.column_items, len(cols), False)
    from xlio._clear import parse_box

    box = parse_box(table.location.ref)
    assert box is not None
    first = box[0] + table.location.first_data_row
    start = box[1] + table.location.first_data_column
    values = {}
    slots = _column_slots(table) if cols and -2 in table.column_fields else []
    for i in range(len(row_lines)):
        if slots:  # the values field among the column fields: each column's line and field
            for k, (j, d) in enumerate(slots):
                values[i, j, d] = cells.get((first + i, start + k))
        elif cols:
            for j in range(len(column_lines)):
                values[i, j, 0] = cells.get((first + i, start + j))
        else:
            for d in range(len(table.data_fields)):
                values[i, 0, d] = cells.get((first + i, start + d))
    if -2 in table.row_fields:
        row_lines, values = _values_on_rows(table, cells)
        if not rows:  # the values field alone: one line, as compute gives it
            row_lines = [((), "grand")]
    return PivotRefresh(
        source=source,
        items={
            cache.fields[i].name: [x for x in table.fields[i].items if x.type == "data"]
            for i in {*axis, *grouped}
        },
        shared_items={
            cache.fields[i].name: cache.fields[i].items
            for i in {*(i for i in (*axis, *grouped) if i in stored)}
        },
        groups={
            f.name: f.group
            for f in cache.fields
            if f.group is not None and (f.group.range is not None or f.group.discrete)
        },
        row_lines=as_lines(row_lines),
        column_lines=as_lines(column_lines),
        values=values,
        refreshed_by="user",
        number_formats={f.name: f.number_format for f in cache.fields},
        calculated_items=table.calculated_items,
    )


def _normal(rows: list[list[str]], bounds: bool = False) -> list[tuple[str, ...]]:
    """Rows without the cache's id; with ``bounds``, without a field's date bounds."""
    out = []
    for row in rows:
        text = re.sub(r'\bcacheId="\d+"', 'cacheId="*"', "\t".join(row))
        if bounds:
            text = re.sub(r'\s(?:minDate|maxDate)="[^"]*"', "", text)
        out.append(tuple(text.split("\t")))
    return out


def _mac(case: str, bounds: bool) -> list[tuple[str, ...]]:
    text = (CAPTURES / "pivot_refresh.tsv").read_text(encoding="utf-8")
    rows = [
        line.split("\t")[1:]
        for line in text.splitlines()
        if line and not line.startswith(("#", "case\t")) and line.split("\t", 1)[0] == case
    ]
    return _for_mac(_normal(rows, bounds))


def _for_mac(rows: list[tuple[str, ...]]) -> list[tuple[str, ...]]:
    """Without revision ids, and the cache extension Excel for Mac's save drops; the
    ``autoRefresh`` extension after ``dataSourceClean``, in the order the Mac's save gives."""
    out = []
    for row in rows:
        text = re.sub(r'\s?xr:uid="\{[^}]*\}"', "", "\t".join(row))
        text = re.sub(r'<ext uri="\{9F748A41[^"]*"[^>]*>.*?</ext>', "", text)
        text = re.sub(r'(<ext uri="\{DA1E1B2C[^"]*"[^>]*>.*?</ext>)(<ext uri="\{F4336242[^"]*"'
                      r"[^>]*>.*?</ext>)", r"\2\1", text)  # fmt: skip
        out.append(tuple(text.split("\t")))
    return out


@pytest.mark.parametrize("case", CASES)
def test_the_mac_refreshes_as_windows_does(case):
    """Excel for Mac's refresh of the same table (capture ``pivot_refresh``) gives xlio's too."""
    refresh = _refresh(FILES / f"{case}.after.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(FILES / f"{case}.before.xlsx") as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    mixed = case == "order"
    assert _for_mac(_normal(pivot_refresh.records(out.getvalue()), mixed)) == _mac(case, mixed)


@pytest.mark.parametrize("case", CASES)
def test_a_refresh_as_excel_writes_it(case):
    refresh = _refresh(FILES / f"{case}.after.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(FILES / f"{case}.before.xlsx") as package:
        ref = package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    # known deviation: A pivot cache field of numbers and dates takes its dates' bounds
    mixed = case == "order"
    excel = _normal(pivot_refresh.records((FILES / f"{case}.after.xlsx").read_bytes()), mixed)
    ours = _normal(pivot_refresh.records(out.getvalue()), mixed)
    assert [r for r in ours if r[0] == "part"] == [r for r in excel if r[0] == "part"]
    assert [r for r in ours if r[0] == "cell"] == [r for r in excel if r[0] == "cell"]
    (table,) = xlio.open(FILES / f"{case}.after.xlsx")["Pivot"].pivot_tables
    assert ref == table.location.ref


def test_a_field_of_dates_among_numbers_takes_its_dates_bounds():
    """The earliest date, and the latest a day later (a whole day), as ``QUIRKS.md`` says."""
    # known deviation: A pivot cache field of numbers and dates takes its dates' bounds
    refresh = _refresh(FILES / "order.after.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(FILES / "order.before.xlsx") as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    (table,) = xlio.open(out)["Pivot"].pivot_tables
    key = table.cache.fields[0]
    assert (key.min_date, key.max_date) == (
        datetime.datetime(2024, 3, 1), datetime.datetime(2025, 1, 2))  # fmt: skip


def test_merged_labels_refreshed_again():
    """A refresh undoes the table's merged labels before it merges them anew."""
    rows = _rows(CAPTURES / "windows" / "pivot_layout_options.tsv", "merge_tab")
    refresh = _captured(rows)
    first = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_layout_options._base("merge_tab"))) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(first)
    second = io.BytesIO()
    with xlio.edit.open(io.BytesIO(first.getvalue())) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(second)
    merges = [r[1] for r in rows if r[0] == "merge"]
    assert sorted(xlio.open(io.BytesIO(first.getvalue()))["Pivot"].merges) == merges
    assert sorted(xlio.open(io.BytesIO(second.getvalue()))["Pivot"].merges) == merges


def test_refusals():
    refresh = _refresh(FILES / "basic.after.xlsx")
    with xlio.edit.open(FILES / "basic.before.xlsx") as package:
        sheet = package.sheet("Pivot")
        with pytest.raises(KeyError):
            sheet.refresh_pivot("Nope", refresh)
        with pytest.raises(ValueError, match="every cache field"):
            sheet.refresh_pivot("PT", dataclasses.replace(refresh, source={}))
        with pytest.raises(ValueError, match="axis fields"):
            sheet.refresh_pivot("PT", dataclasses.replace(refresh, items={}))
        deep = [xlio.PivotLine("data", 0, (0, 0, 0)), *refresh.row_lines]  # too deep
        with pytest.raises(ValueError, match="row lines do not fit"):
            sheet.refresh_pivot("PT", dataclasses.replace(refresh, row_lines=deep))
        past = [xlio.PivotLine("data", 0, (99,)), *refresh.row_lines]
        with pytest.raises(ValueError, match="row lines name an item"):
            sheet.refresh_pivot("PT", dataclasses.replace(refresh, row_lines=past))
    # a source range in another workbook: worksheetSource names its external link by r:id
    changed = io.BytesIO()
    with (
        zipfile.ZipFile(FILES / "basic.before.xlsx") as src,
        zipfile.ZipFile(changed, "w") as dst,
    ):
        for info in src.infolist():
            part = src.read(info)
            if info.filename == "xl/pivotCache/pivotCacheDefinition1.xml":
                linked = part.replace(
                    b'<worksheetSource ref="A1:D9" sheet="Data"/>',
                    b'<worksheetSource ref="A1:D9" sheet="Data" xmlns:r="http://schemas.'
                    b'openxmlformats.org/officeDocument/2006/relationships" r:id="rId9"/>',
                )
                assert linked != part
                part = linked
            dst.writestr(info, part)
    with (
        xlio.edit.open(io.BytesIO(changed.getvalue())) as package,
        pytest.raises(ValueError, match="range of another workbook"),
    ):
        package.sheet("Pivot").refresh_pivot("PT", refresh)
    for tag, message in (
        ("formats", "workbook lacks"),  # dxf 0 of a workbook without differential formats
        ("conditionalFormats", "conditional format with <pivotArea>"),  # none in pivotAreas
    ):
        formatted = io.BytesIO()
        with (
            zipfile.ZipFile(FILES / "basic.before.xlsx") as src,
            zipfile.ZipFile(formatted, "w") as dst,
        ):
            for info in src.infolist():
                part = src.read(info)
                if info.filename == "xl/pivotTables/pivotTable1.xml":
                    own = f'<{tag} count="1"><format dxfId="0"><pivotArea type="all"/></format>'
                    own += f"</{tag}>"
                    part = part.replace(
                        b"<pivotTableStyleInfo", own.encode() + b"<pivotTableStyleInfo"
                    )
                dst.writestr(info, part)
        data = io.BytesIO(formatted.getvalue())
        with xlio.edit.open(data) as package, pytest.raises(ValueError, match=message):
            package.sheet("Pivot").refresh_pivot("PT", refresh)


def _build_rows(path: Path, case: str) -> list[tuple[str, ...]]:
    rows = [
        tuple(line.split("\t")[1:])
        for line in path.read_text(encoding="utf-8").splitlines()
        if line and not line.startswith(("#", "case\t")) and line.split("\t", 1)[0] == case
    ]
    return _for_mac(_normal([list(r) for r in rows]))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("case", "base"), [("outline", "basic"), ("outline_nest", "nest")])
def test_a_compact_table_flagged_outline_refreshes_as_one_without(case, base, platform):
    """Excel's refresh of a compact table flagged ``outline="1"`` (capture ``pivot_build``)."""
    refresh = _refresh(FILES / f"{base}.after.xlsx")
    flagged = pivot_build.flagged((FILES / f"{base}.before.xlsx").read_bytes())
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(flagged)) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    expected = _build_rows(folder / "pivot_build.tsv", case)
    assert _for_mac(_normal(pivot_refresh.records(out.getvalue()))) == expected


def _rows(path: Path, case: str) -> list[list[str]]:
    return [list(row) for row in _cases(path).get(case, ())]


@functools.lru_cache(maxsize=4)  # a module reads one capture, for each platform
def _cases(path: Path) -> dict[str, tuple[tuple[str, ...], ...]]:
    """A capture's rows by case, the case's name left out, read once for all its cases."""
    found: dict[str, list[tuple[str, ...]]] = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line and not line.startswith(("#", "case\t")):
            case, *rest = line.split("\t")
            found.setdefault(case, []).append(tuple(rest))
    return {case: tuple(rows) for case, rows in found.items()}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_totals.CASES))
def test_subtotals_and_grand_totals_changed(case, platform):
    """Subtotals off or at the bottom, grand totals off (capture ``pivot_totals``)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_totals.tsv", case)
    refresh = _captured(rows)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_totals._base(case))) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    ours = _for_mac(_normal(pivot_refresh.records(out.getvalue())))
    assert ours == _for_mac(_normal(rows))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_source.CASES))
def test_a_source_given_by_name(case, platform):
    """A table's or a defined name's range as the source (capture ``pivot_source``)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_source.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_source._base(case))) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        package.save_to(out)
    assert _for_mac(_normal(pivot_refresh.records(out.getvalue()))) == _for_mac(_normal(rows))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(
    ("suite", "case"),
    [(pivot_combos, c) for c in pivot_combos.CASES]
    + [(pivot_functions, c) for c in pivot_functions.CASES],
)
def test_nested_rows_data_fields_beside_columns_and_functions(suite, case, platform):
    """Excel's refresh of the tables it built in captures ``pivot_combos`` and
    ``pivot_functions``, on both platforms."""
    refresh = _refresh(suite.FILES / f"{case}.after.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(suite.FILES / f"{case}.before.xlsx") as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    assert _for_mac(_normal(pivot_refresh.records(out.getvalue()))) == _for_mac(_normal(rows))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_tabular.CASES))
def test_tabular_form(case, platform):
    """Excel's refresh of tables shown in tabular form (capture ``pivot_tabular``)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_tabular.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_tabular._base(case))) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        package.save_to(out)
    assert _for_mac(_normal(pivot_refresh.records(out.getvalue()))) == _for_mac(_normal(rows))


def _builtin(rows: list[tuple[str, ...]]) -> list[tuple[str, ...]]:
    """Excel reads a custom number format whose code is a built-in one's as the built-in:
    the bases' ``d-mmm-yy`` (164) as 15, ``0.00`` (165) as 2."""
    out = []
    for r in rows:
        text = "\t".join(r).replace('numFmtId="164"', 'numFmtId="15"')
        text = text.replace('numFmtId="165"', 'numFmtId="2"')
        text = text.replace("164:d-mmm-yy", "15:").replace("165:0.00", "2:")
        # the bases' attributes in the order the tabular flip wrote them; Excel's, the schema's
        text = re.sub(r'( outline="0")( numFmtId="\d+")', r"\2\1", text)
        out.append(tuple(text.split("\t")))
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_tabular_formats.CASES))
def test_tabular_rows_of_dates_and_numbers(case, platform):
    """Labels with their field's number format, a date without one as 14, the grand total's
    label with the outer field's (capture ``pivot_tabular_formats``)."""
    pytest.importorskip("xlsxwriter")  # its base is built with it
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_tabular_formats.tsv", case)
    data = pivot_tabular_formats._base(case)
    refresh = _captured(rows)
    if case == "date_outer":  # "31-Dec-23 Total": the date as its number format shows it
        with (
            xlio.edit.open(io.BytesIO(data), platform=platform) as package,
            pytest.raises(ValueError, match="field 'Day' needs its items' texts"),
        ):
            package.sheet("Pivot").refresh_pivot("PT", refresh)
        days = [i.value for i in refresh.items["Day"]]
        texts = [f"{d.day}-{d:%b}-{d:%y}" for d in days]  # d-mmm-yy, as xlformat shows them
        refresh = dataclasses.replace(refresh, item_texts={"Day": texts})
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        out = io.BytesIO()
        package.save_to(out)
    ours = _builtin(_for_mac(_normal(pivot_refresh.records(out.getvalue()))))
    assert ours == _builtin(_for_mac(_normal(rows)))


def _layouts(
    case: str, platform: str, suite: Any = pivot_layouts, change: Any = None
) -> tuple[list, list]:
    """Ours and Excel's records for a case of capture ``pivot_layouts`` (or ``suite``), the
    refresh Excel's (``change`` applied to it)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    data = suite._base(case)
    refresh = _captured(rows)
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", change(refresh) if change else refresh)
        out = io.BytesIO()
        package.save_to(out)
    ours = _for_mac(_normal(suite.records(out.getvalue())))
    return _flipped(ours), _flipped(_for_mac(_normal(rows)))


def _untouched(rows: list[str]) -> list[str]:
    """Without what Excel's save drops of cells no one touched: a flag that says nothing, and the
    empty cells with it alone."""
    bare = [re.sub(r'(?: |\t)applyNumberFormat(?:="1")?', "", x).rstrip("\t") for x in rows]
    blank = r"cell\t[\d,]+\tNone\t"
    return [x for x in bare if not re.match(blank, x)]


def _flipped(rows: list) -> list:
    """Without what the bases' changes wrote and Excel's save writes anew: ``dataOnRows``' place,
    the format records (kept as the base has them; the cells are compared)."""
    text = "\n".join("\t".join(r) for r in rows).replace(' dataOnRows="1"', "")
    text = re.sub(r"<formats\b.*?</formats>", "", text)
    return text.split("\n")


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(
    "case", [c for c in pivot_layouts.CASES if c.startswith(("rows_values", "fmt_"))]
)
def test_values_on_the_rows(case, platform):
    """Each line once per data field, formats on them too (capture ``pivot_layouts``)."""
    ours, excel = _layouts(case, platform)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_page_formats.CASES))
def test_formats_on_page_fields_and_a_page_item_leaving(case, platform):
    """Formats on the page area; a chosen item that leaves moves to the next with data,
    wrapping (capture ``pivot_page_formats``)."""
    ours, excel = _layouts(case, platform, pivot_page_formats)
    assert ours == excel


_P = pivot_page_formats
_PAGE_REFUSALS = {
    "button off the page axis": [("red", ('field="1" type="button" dataOnly="0" labelOnly="1" '
                                          'axis="axisRow" fieldPosition="0"', []))],
    "button at another position": [("red", (_P._BUTTON.replace('fieldPosition="0"',
                                                               'fieldPosition="2"'), []))],
}  # fmt: skip


@pytest.mark.parametrize("shape", list(_PAGE_REFUSALS))
def test_page_shapes_not_captured_are_refused(shape, tmp_path):
    from capture import pivot_formats

    base = tmp_path / "base.xlsx"
    base.write_bytes(_P._chosen((pivot_pages.FILES / "page_col.before.xlsx").read_bytes(), 2))
    data = pivot_formats.template("compact", _PAGE_REFUSALS[shape], {}, base=base)
    refresh = _refresh(pivot_pages.FILES / "page_col.after.xlsx")
    with xlio.edit.open(io.BytesIO(data)) as package, pytest.raises(ValueError, match=shape):
        package.sheet("Pivot").refresh_pivot("PT", refresh)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", ["empty_none", "empty_values", "empty_values_two", "empty_pages"])
def test_tables_without_row_or_column_fields(case, platform):
    """The data fields' names over their totals; with nothing on the table, the place the dialog
    gives an empty table, its placeholder drawn as borders; with page fields alone, the corner
    cell, what stood below left as it is (capture ``pivot_shapes``)."""
    ours, excel = _layouts(case, platform, pivot_shapes)
    if case == "empty_none":  # the base's cells of its build beside the location (column D)
        ours, excel = ([x for x in r if not x.startswith("cell\t4,")] for r in (ours, excel))
    if case == "empty_pages":
        ours, excel = _untouched(ours), _untouched(excel)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_options.CASES))
def test_values_shown_as_subtotals_by_a_function_sorted_by_values(case, platform):
    """Values shown as another value keep the data field's format; a field sorted by values
    moves its lines only; one subtotal function at the top of its groups takes the automatic
    subtotal's place, two or more lines of their own, each data field's where the values field is
    on the rows (capture ``pivot_options``)."""
    ours, excel = _layouts(case, platform, pivot_options, _years)
    assert _resaved(ours) == _resaved(excel)


def _years(refresh: PivotRefresh) -> PivotRefresh:
    """The years' texts, as their General format shows them (``2023 Max``)."""
    years = [str(int(i.value)) for i in refresh.items.get("Year", ())]
    return dataclasses.replace(refresh, item_texts={"Year": years} if years else {})


def _resaved(rows: list[str]) -> list[str]:
    """Without what Excel's save writes anew in a hand-changed definition: a pivot field's, a
    data field's and the definition's attribute order, ``defaultSubtotal="0"`` beside a
    subtotal function."""

    def field(m: re.Match[str]) -> str:
        attrs = re.findall(r'\s([\w:]+="[^"]*")', m[2])
        if any(re.match(r"\w+Subtotal=\"1\"", a) for a in attrs):
            attrs = [a for a in attrs if a != 'defaultSubtotal="0"']
        return f"<{m[1]} " + " ".join(sorted(attrs)) + m[3]

    pattern = (
        r"<(pivotField|dataField|pivotTableDefinition|pivotCacheDefinition)"
        r"((?:\s[\w:]+=\"[^\"]*\")*)\s*(/?>)"
    )
    return [re.sub(pattern, field, r) for r in rows]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_values_first.CASES))
def test_the_values_field_before_a_column_field(case, platform):
    """Each data field a block of the column items, its grand total after them all; in tabular
    form the Values button and the column field's (capture ``pivot_values_first``)."""
    ours, excel = _layouts(case, platform, pivot_values_first)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_tabular_functions.CASES))
def test_subtotals_by_function_in_tabular_form(case, platform):
    """A function's line below its group, named even when alone ("East Sum"); the innermost
    field's in its own column (capture ``pivot_tabular_functions``)."""
    ours, excel = _layouts(case, platform, pivot_tabular_functions)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_values_rows.CASES))
def test_the_values_field_among_the_fields(case, platform):
    """The values field first on the rows, between them in tabular form, beside page fields or
    two column fields, between column fields (capture ``pivot_values_rows``)."""
    ours, excel = _layouts(case, platform, pivot_values_rows)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_col_formats.CASES))
def test_formats_beside_two_column_fields(case, platform):
    """Formats on each axis of a table with two column fields (capture ``pivot_col_formats``)."""
    ours, excel = _layouts(case, platform, pivot_col_formats)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_axis_formats.CASES))
def test_tables_lacking_an_axis_formats_too(case, platform):
    """Formats on tables without column fields or without row fields; two data fields without
    row fields (capture ``pivot_axis_formats``)."""
    ours, excel = _layouts(case, platform, pivot_axis_formats)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_grand_formats.CASES))
def test_formats_on_grand_lines_and_the_values_alone(case, platform):
    """Formats on the grand row and column together or with a column reference; the values
    field alone on the rows (capture ``pivot_grand_formats``)."""
    ours, excel = _layouts(case, platform, pivot_grand_formats)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_layout_options.CASES))
def test_layout_options(case, platform):
    """Texts for empty cells and error values, labels repeated or merged, blank lines (capture
    ``pivot_layout_options``). The refresh's values as compute gives them: empty cells
    ``None`` (as the table without the option shows them), errors as errors."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    suite = folder / "pivot_layout_options.tsv"

    def computed(refresh: PivotRefresh) -> PivotRefresh:
        if case.startswith("miss_"):  # the same table without the option: its empty cells
            plain = _captured(_rows(suite, "fill_cmp" if not case.endswith("_tab") else "fill_tab"))
            return dataclasses.replace(refresh, values=plain.values)
        if case.startswith("err_"):  # the errors err_text shows as its text
            shown = _captured(_rows(suite, "err_text")).values
            return dataclasses.replace(refresh, values={
                k: xlio.ErrorCode.DIV0 if shown.get(k) == "N/A" else v
                for k, v in refresh.values.items()})  # fmt: skip
        if case.startswith("blank_"):  # compute gives no blank lines: xlio lays them out
            kept = [k for k, line in enumerate(refresh.row_lines) if line.type != "blank"]
            moved = {k: n for n, k in enumerate(kept)}
            return dataclasses.replace(
                refresh,
                row_lines=[refresh.row_lines[k] for k in kept],
                values={(moved[i], j, d): v for (i, j, d), v in refresh.values.items()
                        if i in moved},
            )  # fmt: skip
        return refresh

    if case in _OPTIONS_NOT_MODELED:
        with pytest.raises(ValueError, match=_OPTIONS_NOT_MODELED[case]):
            _layouts(case, platform, pivot_layout_options, computed)
        return
    ours, excel = _layouts(case, platform, pivot_layout_options, computed)
    assert _resaved(ours) == _resaved(excel)


_OPTIONS_NOT_MODELED: dict[str, str] = {}  # captured, not laid out yet


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_outline.CASES))
def test_outline_form_and_no_data_fields(case, platform):
    """Outline form; row or column fields without data fields (capture ``pivot_outline``)."""
    ours, excel = _layouts(case, platform, pivot_outline)
    assert _resaved(ours) == _resaved(excel)


def test_a_refresh_leaving_no_columns_is_refused():
    """Column fields alone, no data fields, and no column lines: no cell to lay out."""
    rows = _rows(CAPTURES / "windows" / "pivot_outline.tsv", "nodata_cols")
    refresh = dataclasses.replace(_captured(rows), column_lines=[])
    with (
        xlio.edit.open(io.BytesIO(pivot_outline._base("nodata_cols"))) as package,
        pytest.raises(ValueError, match="no column lines"),
    ):
        package.sheet("Pivot").refresh_pivot("PT", refresh)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_collapsed_formats.CASES))
def test_formats_beside_a_collapsed_item(case, platform):
    """Formats with an item collapsed (capture ``pivot_collapsed_formats``)."""
    ours, excel = _layouts(case, platform, pivot_collapsed_formats)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_missing_formats.CASES))
def test_formats_naming_items_a_cache_drops(case, platform):
    """Formats naming items when the cache drops those no longer in the source (capture
    ``pivot_missing_formats``)."""
    ours, excel = _layouts(case, platform, pivot_missing_formats)
    assert _resaved(ours) == _resaved(excel)
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES  # the records renumbered
    rows = _rows(folder / "pivot_missing_formats.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_missing_formats._base(case))) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        part = z.read("xl/pivotTables/pivotTable1.xml").decode()
    (theirs,) = [r[2] for r in rows if r[0] == "part" and r[1].startswith("xl/pivotTables/")]
    mine, excels = (re.search(r"<formats\b.*?</formats>", t) for t in (part, theirs))
    # a reference's count is the template's to leave out and Excel's save to write
    assert (re.sub(r'(<reference [^>]*?) count="\d+"', r"\1", mine[0]) if mine else None) == (
        re.sub(r'(<reference [^>]*?) count="\d+"', r"\1", excels[0]) if excels else None
    )


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_source_change.CASES))
def test_a_source_that_renamed_a_header_or_gained_a_column(case, platform):
    """The cache's fields rebuilt to the source's (capture ``pivot_source_change``): the base's
    source range as Excel's file holds it after the change, the refresh Excel's."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_source_change.tsv", case)
    excel_cache = next(r[2] for r in rows if r[0] == "part" and "CacheDefinition" in r[1])
    ref = re.search(r'<worksheetSource ref="([^"]*)"', excel_cache)
    assert ref is not None
    data = pivot_source_change._base(case)
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                part = re.sub(rb'(<worksheetSource ref=")[^"]*"',
                              rb"\g<1>" + ref[1].encode() + b'"', part)  # fmt: skip
            dst.writestr(info, part)
    with xlio.edit.open(io.BytesIO(out.getvalue()), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        saved = io.BytesIO()
        package.save_to(saved)
    ours = ["\t".join(r) for r in _for_mac(_normal(pivot_source_change.records(saved.getvalue())))]
    excel = ["\t".join(r) for r in _for_mac(_normal(rows))]

    def records(lines: list[str]) -> list[str]:
        """The format records without what Excel's save renumbers (its differential formats,
        by first use) or adds (a reference's count): which records stay, their fields and
        items compared."""
        return [re.sub(r'(<format) dxfId="\d+"|(<reference field="\d+") count="\d+"', r"\1\2",
                       line) for line in lines]  # fmt: skip

    assert records(_resaved(ours)) == records(_resaved(excel))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", pivot_format_shapes.CASES)
def test_format_records_of_rarer_shapes(case, platform):
    """The values button of one data field, a row field named on the grand row, the grand column
    without column fields, two fields flagged for subtotals, a page field's button without its
    axis (capture ``pivot_format_shapes``)."""
    ours, excel = _layouts(case, platform, pivot_format_shapes)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_formats_rest.CASES))
def test_formats_on_fields_off_the_axes_and_alignments(case, platform):
    """A button or labels naming a field on no axis; alignments other than horizontal laid over
    the cells' own (capture ``pivot_formats_rest``)."""
    ours, excel = _layouts(case, platform, pivot_formats_rest)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_more_formats.CASES))
def test_inner_borders_the_values_button_and_sorted_items(case, platform):
    """Formats with inner borders, on the values field's button, naming items of a sorted
    field (capture ``pivot_more_formats``)."""
    ours, excel = _layouts(case, platform, pivot_more_formats)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_formats_columns.CASES))
def test_formats_beside_the_values_field_on_the_columns(case, platform):
    """Formats on tables of our own, ``collapsedLevelsAreSubtotals`` left out (capture
    ``pivot_formats_columns``)."""
    ours, excel = _layouts(case, platform, pivot_formats_columns)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_merge_more.CASES))
def test_merged_labels_beside_two_data_fields_pages_and_formats(case, platform):
    """Merged item labels beside the values field on the columns, page fields and pivot formats
    (capture ``pivot_merge_more``)."""
    ours, excel = _layouts(case, platform, pivot_merge_more)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_classic.CASES))
def test_classic_layout_and_compact_indents(case, platform):
    """The classic layout and compact indents other than 0 (capture ``pivot_classic``)."""
    ours, excel = _layouts(case, platform, pivot_classic)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", [c for c in pivot_shapes.CASES if c.startswith("nest_")])
def test_the_values_on_the_rows_under_two_row_fields_compact(case, platform):
    """Each item on a line of its own, the data fields' names under the innermost, a parent's
    subtotals after its group (capture ``pivot_shapes``)."""
    ours, excel = _layouts(case, platform, pivot_shapes)
    assert ours == excel


def test_a_parent_s_subtotals_given_at_the_top_go_after_its_group():
    """compute's form (the parent's totals on its own line, ``subtotal_top``) is laid out as
    Excel's form is (the parent's line, then its subtotals after its group)."""
    rows = _rows(CAPTURES / "windows" / "pivot_shapes.tsv", "nest_compact")
    excel = _captured(rows)
    from xlio._pivot_write import pairs

    lines = pairs(excel.row_lines)
    totals = {m: k for k, (m, kind) in enumerate(lines) if kind == "subtotal"}
    moved: list = []
    at = {}  # each line's new index: a parent's totals on its own line
    for k, (members, kind) in enumerate(lines):
        if kind == "subtotal":
            continue
        if kind == "item" and members in totals:
            at[totals[members]] = len(moved)
            moved.append((members, "subtotal"))
        else:
            at[k] = len(moved)
            moved.append((members, kind))
    values = {(at[i], j, d): v for (i, j, d), v in excel.values.items() if i in at}
    top = dataclasses.replace(excel, row_lines=as_lines(moved), values=values)
    outs = []
    for refresh in (excel, top):
        with xlio.edit.open(io.BytesIO(pivot_shapes._base("nest_compact"))) as package:
            package.sheet("Pivot").refresh_pivot("PT", refresh)
            out = io.BytesIO()
            package.save_to(out)
        outs.append(_normal(pivot_refresh.records(out.getvalue())))
    assert moved != lines
    assert outs[0] == outs[1]  # Excel's form: test_the_values_on_the_rows_under_two_...


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", [c for c in pivot_shapes.CASES if c.startswith("grandcol_")])
def test_the_grand_column_with_the_values_on_the_rows(case, platform):
    """A record on the grand column: the values column's header cell, its values (capture
    ``pivot_shapes``)."""
    ours, excel = _layouts(case, platform, pivot_shapes)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", [c for c in pivot_shapes.CASES if c.startswith("multi_")])
def test_several_page_items_chosen(case, platform):
    """The page cell: ``(Multiple Items)``, or the one shown item that has data (capture
    ``pivot_shapes``)."""
    ours, excel = _layouts(case, platform, pivot_shapes)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", ["columns", "columns_tab"])
def test_a_table_without_row_fields(case, platform):
    """The data field's name beside the values, one plain row line (``pivot_layouts``)."""
    ours, excel = _layouts(case, platform)
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_fields.CASES))
def test_a_sorted_field_and_other_functions(case, platform):
    """A field sorted by its items, a data field's average, max or min (``pivot_fields``)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_fields.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_fields._base(case))) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        package.save_to(out)
    assert _for_mac(_normal(pivot_refresh.records(out.getvalue()))) == _for_mac(_normal(rows))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_pages.CASES))
def test_page_fields(case, platform):
    """Excel's refresh of the tables with page fields it built (capture ``pivot_pages``)."""
    refresh = _refresh(pivot_pages.FILES / f"{case}.after.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(pivot_pages.FILES / f"{case}.before.xlsx") as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_pages.tsv", case)
    assert _for_mac(_normal(pivot_refresh.records(out.getvalue()))) == _for_mac(_normal(rows))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_filters.CASES))
def test_hidden_items_and_a_page_item(case, platform):
    """Items hidden, a page field showing one item (capture ``pivot_filters``)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_filters.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_filters._base(case))) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        package.save_to(out)
    assert _for_mac(_normal(pivot_refresh.records(out.getvalue()))) == _for_mac(_normal(rows))


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_tables_sharing_a_cache(platform):
    """Two tables on one cache, refreshed together (capture ``pivot_shared``)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_shared.tsv", "shared")
    cache = "xl/pivotCache/pivotCacheDefinition1.xml"
    records = "xl/pivotCache/pivotCacheRecords1.xml"
    parts = {re.search(r'\bname="([^"]*)"', r[2])[1]: r[1] for r in rows  # type: ignore[index]
             if r[0] == "part" and "pivotTables/" in r[1]}  # fmt: skip
    refreshes = {
        ("Pivot", name): _captured(rows, parts[name], cache, records) for name in ("PT", "PT2")
    }
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_shared.base())) as package:
        with pytest.raises(ValueError, match="shares its cache"):
            package.sheet("Pivot").refresh_pivot("PT", refreshes["Pivot", "PT"])
        with pytest.raises(ValueError, match="needs its refresh too"):
            package.book.refresh_pivots({("Pivot", "PT"): refreshes["Pivot", "PT"]})
        refs = package.book.refresh_pivots(refreshes)
        package.save_to(out)
    assert refs == {("Pivot", "PT"): "A3:F8", ("Pivot", "PT2"): "H3:I8"}

    def by_table(rows: list[tuple[str, ...]]) -> list[tuple[str, ...]]:
        """Table parts keyed by the table's name (Excel for Mac renumbers them on saving)."""
        out = []
        for r in rows:
            if r[0] == "part" and "pivotTables/" in r[1]:
                r = (r[0], re.search(r'\bname="([^"]*)"', r[2])[1], *r[2:])  # type: ignore[index]
            out.append(r)
        return sorted(out)

    ours = by_table(_for_mac(_normal(pivot_shared.records(out.getvalue()))))
    assert ours == by_table(_for_mac(_normal(rows)))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_group.CASES))
def test_grouped_dates_and_numbers(case, platform):
    """Fields grouped by ranges refreshed (capture ``pivot_group``)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_group.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(pivot_group.FILES / f"{case}.grouped.xlsx", platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        package.save_to(out)

    def plain(rows: list) -> list:  # ">" in an attribute: Windows escapes it, the Mac does not
        return [tuple("\t".join(r).replace("&gt;", ">").split("\t")) for r in rows]

    ours = plain(_for_mac(_normal(pivot_refresh.records(out.getvalue()))))
    assert ours == plain(_for_mac(_normal(rows)))


def test_dates_excel_grouped_on_its_own():
    """The grouping a ticked date field gets (capture ``pivot_autogroup``), refreshed (Windows)."""
    rows = _rows(CAPTURES / "windows" / "pivot_autogroup.tsv", "auto")
    out = io.BytesIO()
    with xlio.edit.open(pivot_group.FILES / "auto.grouped.xlsx") as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        package.save_to(out)
    assert _normal(pivot_refresh.records(out.getvalue())) == _normal(rows)


def test_a_renamed_group_keeps_its_name():
    """A group's caption (``n``) carried through a refresh that gives none (capture
    ``pivot_group``, case discrete; its Group1 renamed)."""
    rows = _rows(CAPTURES / "pivot_group.tsv", "discrete")
    changed = io.BytesIO()
    with (
        zipfile.ZipFile(pivot_group.FILES / "discrete.grouped.xlsx") as src,
        zipfile.ZipFile(changed, "w") as dst,
    ):
        for info in src.infolist():
            part = src.read(info)
            if info.filename == "xl/pivotTables/pivotTable1.xml":
                group = b'<items count="9"><item x="7"/>'
                assert group in part
                part = part.replace(group, b'<items count="9"><item n="Renamed" x="7"/>')
            dst.writestr(info, part)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(changed.getvalue())) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        assert b'<item n="Renamed" x="7"/>' in z.read("xl/pivotTables/pivotTable1.xml")


def test_the_groupings_a_source_breaks():
    """By hand: a date of a group gone; by ranges: anything but all numbers or all dates."""
    from xlio._pivot_source import broken_groupings

    day = datetime.datetime
    one, two, three = day(2024, 1, 1), day(2024, 1, 2), day(2024, 1, 3)
    group = xlio.FieldGroup(base=0, discrete=(2, 1), items=(one, two, "G"))
    ranges = xlio.FieldGroup(base=2, range=xlio.GroupRange(interval=10.0), items=("<1",))
    cache = xlio.PivotCache(None, None, (
        xlio.CacheField("Day", (one, two)),
        xlio.CacheField("Day2", (), group=group, database_field=False),
        xlio.CacheField("Num", (1.0,), group=ranges),
    ))  # fmt: skip
    blanks = xlio.PivotCache(None, None, (xlio.CacheField("Num", (1.0, None), group=dataclasses
                                                          .replace(ranges, base=0)),))  # fmt: skip
    assert not broken_groupings(blanks, {0: [2.0, None]})
    assert broken_groupings(blanks, {0: [2.0]}) == {0}
    assert broken_groupings(blanks, {0: [2.0, None, one]}) == {0}
    for value in ("x", True, xlio.ErrorCode.NA):  # Excel's file does not open again
        with pytest.raises(ValueError, match="joins the numbers"):
            broken_groupings(blanks, {0: [2.0, None, value]})

    def broken(days, numbers):
        return broken_groupings(cache, {0: days, 2: numbers})

    assert not broken([one, three], [1.0])  # 2 Jan, ungrouped, may go
    assert broken([two], [1.0]) == {0}  # 1 Jan, in group G, went
    assert broken([two, "x"], [1.0, 2.0]) == {0}
    assert not broken([one, "x"], [1.0])
    with pytest.raises(ValueError, match="not captured"):
        broken([one], [one, two])
    for value in (None, "x", True, xlio.ErrorCode.NA, one):
        assert broken([one], [1.0, value]) == {2}


SPILL = Path(__file__).parent / "files" / "pivot_spill"


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_spill.CASES))
def test_a_table_that_would_grow_over_a_value_is_not_drawn(case, platform):
    """``#SPILL!`` at the top left, as Excel leaves it (capture ``pivot_spill``)."""
    refresh = _refresh(SPILL / f"{case}.after.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(SPILL / f"{case}.before.xlsx") as package:
        ref = package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    assert ref == "A3"
    ours = _for_mac(_normal(pivot_spill.records(out.getvalue())))
    if platform == "windows":
        excel = _for_mac(_normal(pivot_spill.records((SPILL / f"{case}.after.xlsx").read_bytes())))
    else:
        text = (CAPTURES / "pivot_spill.tsv").read_text(encoding="utf-8")
        rows = [
            line.split("\t")[1:]
            for line in text.splitlines()
            if line and not line.startswith(("#", "case\t")) and line.split("\t")[0] == case
        ]
        excel = _for_mac(_normal(rows))
    assert ours == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_two_refreshes_in_turn(platform):
    """``return``: the second refresh starts from xlio's first; an item back keeps its place."""
    middle = io.BytesIO()
    with xlio.edit.open(FILES / "return.before.xlsx") as package:
        package.sheet("Pivot").refresh_pivot("PT", _refresh(FILES / "return.middle.xlsx"))
        package.save_to(middle)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(middle.getvalue())) as package:
        package.sheet("Pivot").refresh_pivot("PT", _refresh(FILES / "return.after.xlsx"))
        package.save_to(out)
    ours = _normal(pivot_refresh.records(out.getvalue()))
    if platform == "mac":
        assert _for_mac(ours) == _mac("return", False)
    else:
        assert ours == _normal(pivot_refresh.records((FILES / "return.after.xlsx").read_bytes()))


def test_a_refresh_without_an_author_leaves_refreshed_by_out():
    refresh = dataclasses.replace(_refresh(FILES / "basic.after.xlsx"), refreshed_by=None)
    out = io.BytesIO()
    with xlio.edit.open(FILES / "basic.before.xlsx") as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml")
    assert b"refreshedBy" not in cache
    assert b'refreshedDate="' in cache


def _respelled(kind: str, default: str) -> bytes:
    """``basic.before`` with a pivot part's elements prefixed, and a default namespace beside."""
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    out = io.BytesIO()
    with (
        zipfile.ZipFile(FILES / "basic.before.xlsx") as src,
        zipfile.ZipFile(out, "w") as dst,
    ):
        for info in src.infolist():
            part = src.read(info)
            if kind in info.filename and "_rels" not in info.filename:
                text = part.decode().replace(f'xmlns="{main}"', f'xmlns:x="{main}"{default}', 1)
                part = re.sub(r"<(/?)(?![\w.-]+:)(?=\w)", r"<\1x:", text).encode()
            dst.writestr(info, part)
    return out.getvalue()


_SAME = ' xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'


@pytest.mark.parametrize("default", ["", _SAME], ids=["prefix alone", "default too"])
@pytest.mark.parametrize("kind", ["pivotCacheDefinition1", "pivotCacheRecords1", "pivotTable1"])
def test_a_pivot_part_written_with_a_prefix_refreshes_as_excel_writes_it(kind, default):
    """A part whose elements carry a prefix (``<x:pivotCacheDefinition>``, as other programs write
    them) is written as Excel writes the part, without one."""
    prefixed = io.BytesIO(_respelled(kind, default))
    refresh = _refresh(FILES / "basic.after.xlsx")
    outs = []
    for data in (prefixed.getvalue(), (FILES / "basic.before.xlsx").read_bytes()):
        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(data)) as package:
            package.sheet("Pivot").refresh_pivot("PT", refresh)
            package.save_to(out)
        outs.append(_normal(pivot_refresh.records(out.getvalue())))
    assert outs[0] == outs[1]


@pytest.mark.parametrize("kind", ["pivotCacheDefinition1", "pivotCacheRecords1", "pivotTable1"])
def test_a_pivot_part_of_another_default_namespace_is_refused_before_anything_changes(kind):
    data = _respelled(kind, ' xmlns="urn:other"')
    refresh = _refresh(FILES / "basic.after.xlsx")
    with xlio.edit.open(io.BytesIO(data)) as package:
        with pytest.raises(ValueError, match="another default namespace"):
            package.book.refresh_pivots({("Pivot", "PT"): refresh})
        assert not package.sheet("Pivot")._cells


def test_source_changes_not_captured_are_refused():
    from xlio._pivot_source import field_map, rebuilt_table

    assert field_map(["Region", "Amount"], ["region", "Color", "Sales"]) == [0, None, None]
    with pytest.raises(ValueError, match="two fields of one name"):
        field_map(["A"], ["Units", "units"])
    beside = (b'<pivotTableDefinition><pivotFields count="2"><pivotField axis="axisCol"/>'
              b'<pivotField dataField="1"/></pivotFields><colFields count="2"><field x="0"/>'
              b'<field x="-2"/></colFields></pivotTableDefinition>')  # fmt: skip
    with pytest.raises(ValueError, match="beside the values field"):
        rebuilt_table(beside, [None, 1])


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_build_options.CASES))
def test_each_setting_refreshed(case, platform):
    """The tables Excel for Windows built with one setting each, refreshed after their source
    changed, as Excel refreshes them on both platforms (capture ``pivot_build_options``)."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_build_options.tsv", case)
    data = (pivot_build_options.FILES / f"{case}.before.xlsx").read_bytes()
    refresh = _captured(rows)
    if case in ("empty_text", "empty_off"):  # compute's empty cells, which Excel writes as 0
        refresh = dataclasses.replace(refresh, values={
            k: None if v == 0 else v for k, v in refresh.values.items()})  # fmt: skip
    if case == "blank_line":  # compute gives no blank lines: xlio lays them out
        kept = [k for k, line in enumerate(refresh.row_lines) if line.type != "blank"]
        moved = {k: n for n, k in enumerate(kept)}
        refresh = dataclasses.replace(
            refresh, row_lines=[refresh.row_lines[k] for k in kept],
            values={(moved[i], j, d): v for (i, j, d), v in refresh.values.items() if i in moved},
        )  # fmt: skip
    if case == "error_text":  # the errors the text stands for
        refresh = dataclasses.replace(
            refresh,
            values={k: xlio.ErrorCode.DIV0 if v == "N/A" else v for k, v in refresh.values.items()},
        )
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        out = io.BytesIO()
        package.save_to(out)
    ours = ["\t".join(r) for r in _for_mac(_normal(pivot_build_options.records(out.getvalue())))]
    excel = ["\t".join(r) for r in _for_mac(_normal(rows))]
    assert _resaved(ours) == _resaved(excel)


_FORMS = [(m, c) for m in (pivot_header_labels, pivot_three_fields) for c in m.CASES]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), _FORMS, ids=[f"{m.SUITE}-{c}" for m, c in _FORMS])
def test_layouts_by_the_fields_forms(suite, case, platform):
    """Field names or ``Row Labels`` and ``Column Labels``, outline and tabular fields mixed, as
    Excel refreshes the tables it built so (capture ``pivot_header_labels``), and three fields on
    an axis (``pivot_three_fields``); and their cells as built, from the table as it is."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    data = (suite.FILES / f"{case}.before.xlsx").read_bytes()

    def refreshed(refresh: PivotRefresh) -> list[tuple[str, ...]]:
        with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
            package.sheet("Pivot").refresh_pivot("PT", refresh)
            out = io.BytesIO()
            package.save_to(out)
        return _for_mac(_normal(suite.records(out.getvalue())))

    def computed(refresh: PivotRefresh) -> PivotRefresh:
        """As compute gives it: no blank lines, which xlio lays out."""
        kept = [k for k, line in enumerate(refresh.row_lines) if line.type != "blank"]
        moved = {k: n for n, k in enumerate(kept)}
        values = {(moved[i], *at): v for (i, *at), v in refresh.values.items() if i in moved}
        lines = [refresh.row_lines[k] for k in kept]
        return dataclasses.replace(refresh, row_lines=lines, values=values)

    ours = ["\t".join(r) for r in refreshed(computed(_captured(rows)))]
    assert _resaved(ours) == _resaved(["\t".join(r) for r in _for_mac(_normal(rows))])
    stored = ["\t".join(r).split("\t") for r in suite.records(data)]
    again = [r for r in refreshed(computed(_captured(stored))) if r[0] == "cell"]
    assert again == [r for r in _for_mac(_normal(stored)) if r[0] == "cell"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", pivot_null_string.CASES)
def test_a_text_for_empty_cells_written_as_typed(case, platform):
    """Each text for a pivot table's empty cells, written into them as a cell typed with it
    (capture ``pivot_null_string``): the tables Excel for Windows built, refreshed on both
    platforms; compute's empty cells ``None``."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_null_string.tsv", case)
    data = (pivot_null_string.FILES / f"{case}.before.xlsx").read_bytes()
    shown = {"x": "x", "na": "n/a", "dash": 0, "dashes": "--", "zero": 0, "empty": None}[case]
    refresh = _captured(rows)
    refresh = dataclasses.replace(refresh, values={
        k: None if v == shown and not isinstance(v, bool) else v
        for k, v in refresh.values.items()})  # fmt: skip
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        out = io.BytesIO()
        package.save_to(out)
    ours = ["\t".join(r) for r in _for_mac(_normal(pivot_null_string.records(out.getvalue())))]
    excel = ["\t".join(r) for r in _for_mac(_normal(rows))]
    assert _resaved(ours) == _resaved(excel)


def test_a_text_for_empty_cells_that_may_read_as_a_number_is_refused():
    from xlio.edit import _as_typed

    assert (_as_typed("x"), _as_typed("-"), _as_typed("0"), _as_typed("1.5")) == ("x", 0, 0, 1.5)
    for text in ("1,000", "5%", "1/2", "12:00"):
        with pytest.raises(ValueError, match="not captured"):
            _as_typed(text)


def test_cache_field_names_as_excel_numbers_a_repeated_header():
    """``ins_named`` of capture ``pivot_source_change``: a column headed Units inserted before
    the one so headed; Excel's cache names them Units and Units2, on both platforms."""
    for folder in (CAPTURES, CAPTURES / "windows"):
        rows = _rows(folder / "pivot_source_change.tsv", "ins_named")
        cache = next(r[2] for r in rows if r[0] == "part" and "CacheDefinition" in r[1])
        names = tuple(re.findall(r'<cacheField name="([^"]*)"', cache))
        headers = ["Region", "Product", "Units", "Amount", "Units"]  # Data's row 1 after it
        assert xlio.cache_field_names(headers) == names
    assert xlio.cache_field_names(["a", "A", "a2", "a"]) == ("a", "A2", "a22", "a3")
    with pytest.raises(ValueError, match="without a header"):
        xlio.cache_field_names(["a", ""])


def _spilling(change) -> tuple[str, dict]:
    """Where the table goes after ``change``, refreshed over the value in its way."""
    out = io.BytesIO()
    with xlio.edit.open(SPILL / "column.before.xlsx") as package:
        sheet = package.sheet("Pivot")
        change(package, sheet)
        ref = sheet.refresh_pivot("PT", _refresh(SPILL / "column.after.xlsx"))
        package.save_to(out)
    with xlio.open(out) as book:
        return ref, {(c.row, c.column): c.value for c in book["Pivot"].cells()}


def test_a_value_cleared_in_the_same_edit_is_not_in_a_table_s_way():
    """Its way cleared, a table is drawn; a cell only formatted holds what it held."""
    with xlio.open(SPILL / "column.before.xlsx") as book:  # the table is at A3:D7
        stored = {(c.row, c.column): c.value for c in book["Pivot"].cells() if c.value is not None}
    beside = [at for at in stored if at[0] > 7 or at[1] > 4]
    assert beside
    ref, cells = _spilling(lambda p, s: [s.clear(*at) for at in beside])
    assert ref == "A3:E10"
    assert all(cells.get(at) != stored[at] for at in beside if at[0] <= 10 and at[1] <= 5)
    bold = xlio.edit.Change(bold=True)
    for change in (
        lambda p, s: None,
        lambda p, s: [s.set_style(*at, p.styles.cell_format(0, bold)) for at in beside],
        lambda p, s: [*(s.clear(*at) for at in beside), s.set(10, 5, "new")],
    ):
        assert _spilling(change)[0] == "A3"
