"""``add_pivot_table`` with settings, against the tables Excel wrote holding them.

Each table Excel wrote in a refresh capture (both platforms) is read back with xlio's reader and
built again by ``add_pivot_table`` from the reader's own types (its fields as
:class:`xlio.PivotField`, its data fields as :class:`xlio.DataField`, its placement and table
options), on a workbook holding its source: the cache and table definitions and the sheet's
cells come out as Excel's (grouped fields too: capture ``pivot_group``), but for what a build
writes otherwise than a refresh (``createdVersion`` 8, the revision ids, the cache's id and
extensions, and fitting columns on update where the sheet's cells say so).
"""

from __future__ import annotations

import dataclasses
import io
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

import pytest
from capture import (
    pivot_combos,
    pivot_filters,
    pivot_functions,
    pivot_group,
    pivot_header_labels,
    pivot_layout_options,
    pivot_layouts,
    pivot_merge_more,
    pivot_options,
    pivot_outline,
    pivot_pages,
    pivot_shapes,
    pivot_tabular,
    pivot_tabular_functions,
    pivot_three_fields,
    pivot_totals,
    pivot_values_first,
    pivot_values_rows,
)

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _captured, _rows
from xlio._pivot import read_cache, read_pivot_table
from xlio._pivot_write import tabular_form
from xlio.edit import PivotRefresh

SUITES = [
    pivot_combos, pivot_filters, pivot_functions, pivot_group, pivot_header_labels,
    pivot_layout_options, pivot_layouts,
    pivot_merge_more, pivot_options, pivot_outline, pivot_pages, pivot_shapes, pivot_tabular,
    pivot_tabular_functions, pivot_three_fields, pivot_totals, pivot_values_first,
    pivot_values_rows,
]  # fmt: skip


def _cases() -> list[tuple[str, str, str]]:
    out = []
    for suite in SUITES:
        name = suite.SUITE
        for platform in ("windows", "mac"):
            path = (CAPTURES / "windows" if platform == "windows" else CAPTURES) / f"{name}.tsv"
            seen = []
            for line in path.read_text(encoding="utf-8").splitlines():
                if line.startswith(("#", "case\t")) or "\txl/pivotTables/" not in line:
                    continue
                case = line.split("\t", 1)[0]
                if case not in seen:
                    seen.append(case)
            out += [(name, platform, case) for case in seen]
    return out


def _parts(rows: list[list[str]]) -> dict[str, str]:
    out = {}
    for r in rows:
        if r[0] == "part":
            text = r[2]
            out[r[1]] = text[text.index("<", 1) if text.startswith("<?") else 0 :]
    return out


def _table(rows: list[list[str]]) -> tuple[xlio.PivotTable, ET.Element]:
    parts = _parts(rows)
    cache = read_cache(ET.fromstring(parts["xl/pivotCache/pivotCacheDefinition.xml"]), "c", None)
    root = ET.fromstring(parts["xl/pivotTables/pivotTable.xml"])
    return read_pivot_table(root, "t", cache), root


def _base(path: Path, refresh: PivotRefresh) -> None:
    xlsxwriter = pytest.importorskip("xlsxwriter")
    book = xlsxwriter.Workbook(str(path))
    data = book.add_worksheet("Data")
    book.add_worksheet("Pivot")
    for c, (name, column) in enumerate(refresh.source.items()):
        data.write(0, c, name)
        for r, value in enumerate(column, 1):
            if value is not None and not isinstance(value, xlio.ErrorCode):
                data.write(r, c, value)
    book.close()


def _form(table: xlio.PivotTable) -> str:
    if tabular_form(table) and not table.outline:
        return "tabular"
    if table.compact:
        return "compact"
    return "outline" if table.outline else "tabular"


def _as_given(table: xlio.PivotTable, refresh: PivotRefresh) -> PivotRefresh:
    """Excel's refresh as a caller gives it: no blank lines (xlio lays them out), a page
    field's chosen item as the one item shown."""
    kept = [k for k, line in enumerate(refresh.row_lines) if line.type != "blank"]
    moved = {k: n for n, k in enumerate(kept)}
    items = dict(refresh.items)
    for page in table.page_fields:
        if page.item is not None:
            name = table.fields[page.field].name
            items[name] = [dataclasses.replace(i, hidden=k != page.item)
                           for k, i in enumerate(items[name])]  # fmt: skip
    if not table.data_fields:  # compute gives no values
        refresh = dataclasses.replace(refresh, values={})
    return dataclasses.replace(
        refresh, items=items, row_lines=[refresh.row_lines[k] for k in kept],
        values={(moved[i], j, d): v for (i, j, d), v in refresh.values.items() if i in moved},
    )  # fmt: skip


# What Excel's refreshes hold that no build makes, by the table part's text or the case
_NOT_A_BUILD = {
    "<formats ": "formats are the table's, made after it is built",
    'rankBy="0"': "a sort Excel's refresh dropped beside a value shown relative to a neighbor",
    "fillDownLabelsDefault": "the table's default for fields added later",
}  # fmt: skip
_FIRST = "the values field first among the columns without dataPosition, as the capture's base "
"wrote it (a build writes it, as Excel does on the rows)"
_BASES = {  # the capture's base, patched as no build writes it
    "pivot_shapes": {"empty_pages": "the base's cells, which stay below the page fields"},
    "pivot_merge_more": {"first_tab": _FIRST, "first_tab_lab": _FIRST, "first_cmp": _FIRST},
    "pivot_values_first": {"first": _FIRST, "first_tab": _FIRST, "first_nest": _FIRST,
                           "first_nest_tab": _FIRST},
}  # fmt: skip
_ORDER = "subtotal items in an order Excel's settings do not give"
_SUBTOTAL_ORDER = ["sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP",
                   "var", "varP"]  # fmt: skip
# Refused as refresh_pivot refuses the same table
_REFUSED = (
    "needs its items' texts",
    "not modeled yet",
    "subtotals by function on its row l",
)


def _built(table: xlio.PivotTable, root: ET.Element, refresh: PivotRefresh, base: Path,
           **given: Any) -> bytes:  # fmt: skip
    names = [f.name for f in table.cache.fields]
    a = root.attrib
    on = {"rows": table.row_fields, "columns": table.column_fields}
    axis, position = "columns", None
    for side, fields in on.items():
        if -2 in fields:
            axis = side
            k = list(fields).index(-2)
            position = None if k == len(fields) - 1 else k
    from xlio._clear import parse_box

    box = parse_box(table.location.ref)
    assert box is not None
    count = len(next(iter(refresh.source.values())))
    last = chr(ord("A") + len(refresh.source) - 1)
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        package.sheet("Pivot").add_pivot_table(
            f"Data!A1:{last}{count + 1}", refresh, row=box[0], column=box[1],
            rows=[names[i] for i in table.row_fields if i >= 0],
            columns=[names[i] for i in table.column_fields if i >= 0],
            pages=[names[p.field] for p in table.page_fields],
            values=list(table.data_fields),
            fields={f.name: f for f in table.fields},
            form=_form(table),
            values_axis=axis, values_position=position,
            row_grand_totals=table.row_grand_totals,
            column_grand_totals=table.column_grand_totals,
            empty_text=a.get("missingCaption"),
            show_empty=a.get("showMissing") != "0",
            error_text=(a.get("errorCaption") or "") if a.get("showError") == "1" else None,
            merge_labels=a.get("mergeItem") == "1",
            style=table.style.name if table.style is not None and table.style.name else "",
            name=table.name, **given,
        )  # fmt: skip
        package.save_to(out)
    return out.getvalue()


def _cache_as_built(text: str) -> str:
    """A cache definition without what the refresh, the platform's save and the build's route
    write anew: the refresh stamps, the extensions (the dialog's ``autoRefresh``, the Mac's
    version info), ``>`` as the Mac writes it in attributes."""
    text = text[text.index("<pivotCacheDefinition") :]
    text = re.sub(r'\s?xr:uid="\{[^}]*\}"', "", text)
    text = re.sub(r'\s(refreshedBy|refreshedDate|createdVersion|refreshedVersion)="[^"]*"', "",
                  text)  # fmt: skip
    text = re.sub(r"<extLst>.*?</extLst>", "", text)
    return text.replace("&gt;", ">")


def _as_built(text: str) -> str:
    """Excel's table part as a build writes it."""
    text = re.sub(r'\s?xr:uid="\{[^}]*\}"', "", text)
    text = re.sub(r'\bcacheId="\d+"', 'cacheId="*"', text)
    text = re.sub(r'\bcreatedVersion="\d+"', 'createdVersion="8"', text)
    return re.sub(r'\suseAutoFormatting="1"', "", text)


def _recorder(suite: str) -> Any:
    """The capture's own records of a workbook (cells with their formats resolved, or not)."""
    from capture import pivot_refresh

    module = next(m for m in SUITES if suite == m.SUITE)
    return getattr(module, "records", pivot_refresh.records)


@pytest.mark.parametrize(("suite", "platform", "case"), _cases())
def test_a_table_built_with_excel_s_settings(suite, platform, case, tmp_path):
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite}.tsv", case)
    table, root = _table(rows)
    excel = _parts(rows)
    table_part = "xl/pivotTables/pivotTable.xml"
    for text, why in _NOT_A_BUILD.items():
        if text in excel[table_part]:
            pytest.skip(why)
    if case in _BASES.get(suite, {}):
        pytest.skip(_BASES[suite][case])
    for f in table.fields:
        tail = [i.type for i in f.items if i.type not in ("data", "default")]
        if tail != sorted(tail, key=_SUBTOTAL_ORDER.index):
            pytest.skip(_ORDER)
    refresh = _as_given(table, _captured(rows))
    base = tmp_path / "base.xlsx"
    _base(base, refresh)
    try:
        data = _built(table, root, refresh, base)
    except ValueError as e:
        if any(r in str(e) for r in _REFUSED):
            pytest.skip(f"refused alike: {e}")
        raise
    ours = [r for r in _recorder(suite)(data) if r[0] in ("part", "cell")]
    mine = {r[1]: r[2] for r in ours if r[0] == "part"}
    assert _as_built(mine[table_part][mine[table_part].index("<", 1) :]) == _as_built(
        excel[table_part]
    )
    cache_part = "xl/pivotCache/pivotCacheDefinition.xml"
    assert _cache_as_built(mine[cache_part]) == _cache_as_built(excel[cache_part])
    inside = _inside(table)
    assert ["\t".join(r[1:]) for r in ours if r[0] == "cell"] == [
        "\t".join(r[1:]) for r in rows if r[0] == "cell" and inside(r[1])
    ]


def _inside(table: xlio.PivotTable) -> Any:
    """Whether a recorded cell (``column,row``) is the table's, its page fields' included."""
    from xlio._clear import parse_box

    box = parse_box(table.location.ref)
    assert box is not None
    top = box[0] - (len(table.page_fields) + 1 if table.page_fields else 0)

    def inside(at: str) -> bool:
        column, row = map(int, at.split(","))
        return top <= row <= box[2] and box[1] <= column <= box[3]

    return inside


CALCULATED = Path(__file__).parent / "files" / "pivot_calc"


@pytest.mark.parametrize("path", sorted(CALCULATED.glob("*.xlsx")), ids=lambda p: p.stem)
def test_tables_with_calculated_fields_built_again(path, tmp_path):
    """The tables Excel for Windows refreshed with calculated fields (``tests/files/pivot_calc``)
    built again, each calculated field given by its formula (``calculated_fields``): the cache
    and table definitions and the cells as Excel's."""
    import zipfile

    from capture import pivot_formats, pivot_refresh

    from tests.test_pivot_refresh import _refresh_of

    data = path.read_bytes()
    book = xlio.open(io.BytesIO(data))
    sheet = next(s for s in book if s.pivot_tables)
    if len(sheet.pivot_tables) > 1 or any(u.path.endswith("/formats")
                                          for u in sheet.pivot_tables[0].unparsed):  # fmt: skip
        pytest.skip("formats, or tables sharing a cache: not a build's")
    (table,) = sheet.pivot_tables
    cells = {(c.row, c.column): c.value for c in sheet.cells()}
    refresh = _as_given(table, _refresh_of(table, list(table.cache.records()), cells))
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        root = ET.fromstring(z.read(table.part))
    base = tmp_path / "base.xlsx"
    _base(base, refresh)
    formulas = {f.name: f.formula for f in table.cache.fields if f.formula is not None}
    built = _built(table, root, refresh, base, calculated_fields=formulas)
    mine = {r[1]: r[2] for r in pivot_refresh.records(built) if r[0] == "part"}
    excel = {r[1]: r[2] for r in pivot_refresh.records(data) if r[0] == "part"}
    for part in ("xl/pivotTables/pivotTable.xml",):
        assert _as_built(mine[part][mine[part].index("<", 1) :]) == _as_built(
            excel[part][excel[part].index("<", 1) :]
        )
    cache = "xl/pivotCache/pivotCacheDefinition.xml"
    assert _cache_as_built(mine[cache]) == _cache_as_built(excel[cache])
    assert pivot_formats.records(built) == pivot_formats.records(data)  # the cells
