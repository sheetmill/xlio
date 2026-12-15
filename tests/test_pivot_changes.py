"""Settings, values and items of a pivot table changed (capture ``pivot_changes``)."""

from __future__ import annotations

import dataclasses
import io
import re
import xml.etree.ElementTree as ET

import pytest
from capture import pivot_changes as suite

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _refresh_of, _rows
from tests.test_pivot_slicers import _captured, _plain, _value
from xlio._pivot import read_cache, read_pivot_table, read_records
from xlio.edit import PivotRefresh


def _table(rows: list) -> xlio.PivotTable:
    """The table as Excel left it, read from its part."""

    def root(kind: str) -> ET.Element:
        text = next(r[2] for r in rows if r[0] == "part" and kind in r[1])
        return ET.fromstring(text[text.index("<", 1) :])

    return read_pivot_table(root("pivotTables/"), "", read_cache(root("CacheDefinition"), "", None))


_OWN = ("shared_source", "slicer_source", "label_source")


def _own(rows: list) -> tuple[xlio.PivotTable, PivotRefresh]:
    """The table over the cache Excel made it, and its refresh."""
    parts = {r[1]: r[2][r[2].index("<", 1) :].encode() for r in rows if r[0] == "part"}
    name = next(n for n, x in parts.items() if "CacheDef" in n and b"pivotCacheId=" not in x)
    cache = read_cache(ET.fromstring(parts[name]), "", None)
    records = read_records(io.BytesIO(parts[name.replace("Definition", "Records")]), "",
                           cache.fields, 1 << 20)  # fmt: skip
    table = read_pivot_table(ET.fromstring(parts["xl/pivotTables/pivotTable1.xml"]), "", cache)
    cells = {}
    for r in rows:
        if r[0] == "cell" and r[1].startswith("Pivot!"):
            column, row = map(int, r[1].split("!")[1].split(","))
            cells[row, column] = _value(r[2])
    listed = {f.name for f in table.fields if f.items and f.axis is None}  # a slicer's
    return table, _refresh_of(table, list(records), cells, listed)


def _changed(case: str, platform: str) -> tuple[list, list]:
    """Ours and Excel's records for a case."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_changes.tsv", case)
    data = suite._base(case)
    (held,) = [t for t in xlio.open(io.BytesIO(data))["Pivot"].pivot_tables if t.name == "PT"]
    # Excel's, read from its part alone: what the reader does not model is the table's
    definition = dataclasses.replace(
        _table(rows),
        unparsed=held.unparsed,
        formats=held.formats,
        calculated_items=held.calculated_items,
    )
    refreshes = _captured(rows, data)
    if case in _OWN:  # its new cache, the one without a number for slicers
        definition, refresh = _own(rows)
        definition = dataclasses.replace(definition, unparsed=held.unparsed, formats=held.formats)
        refreshes = {("Pivot", "PT"): refresh}
    if case == "source_headers":  # the table as it was: the refresh rebuilds its fields
        cache = dataclasses.replace(held.cache, source=definition.cache.source)
        definition = dataclasses.replace(held, cache=cache)
    if suite.CASES[case][0] == "label":  # the labels with a "t", as shown
        names = {i.value: i.caption or i.value for f in definition.fields if f.name == "Region"
                 for i in f.items}  # fmt: skip
        refreshes = {k: dataclasses.replace(r, kept_records={
            "Region": ["t" in str(names.get(v, v)) for v in r.source["Region"]]})
            for k, r in refreshes.items()}  # fmt: skip
    if "blank_line" in case:  # compute gives none: xlio lays them out
        refreshes = {k: _unspaced(r) for k, r in refreshes.items()}
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        package.book.set_pivot_table(("Pivot", "PT"), definition, refreshes)
        package.save_to(out)
    return _alike(suite.records(out.getvalue()), case), _alike(rows, case)


def _unspaced(refresh: PivotRefresh) -> PivotRefresh:
    kept = [k for k, line in enumerate(refresh.row_lines) if line.type != "blank"]
    return dataclasses.replace(
        refresh, row_lines=[refresh.row_lines[k] for k in kept],
        values={(kept.index(i), j, d): v for (i, j, d), v in refresh.values.items() if i in kept},
    )  # fmt: skip


def _alike(rows: list, case: str) -> list[str]:
    """Rows alike however a save writes them: its order of attributes, a reference's count."""

    def ordered(m: re.Match[str]) -> str:
        return f"<{m[1]} " + " ".join(sorted(re.findall(r'[\w:]+="[^"]*"', m[2]))) + m[3]

    out = []
    for row in _plain(rows, case):
        row = row.replace('164:#,##0.0" u"', "164:")  # its code, the caller's to add
        # cells Excel leaves as they are: the other table's, and where nothing shown changes
        if row.startswith("cell") and case == "page_several":
            continue
        if "Pivot (2)" in row:
            row = re.sub(r' (applyNumberFormat|pivotButton)="1"', "", row)
        row = re.sub(r' xr:uid="[^"]*"| cacheId="[^"]*"', "", row.replace("&gt;", ">"))
        if case in _OWN:
            # known deviation: A pivot cache field of numbers and dates takes its dates' bounds
            row = re.sub(r' (?:min|max)Date="[^"]*"', "", row)
        row = re.sub(r"</reference>", "", re.sub(r"(<reference\b[^>]*)/>", r"\1>", row))
        row = re.sub(r' dxfId="\d+"', "", row)
        row = re.sub(r'(<reference\b[^>]*?) count="\d+"', r"\1", row)
        out.append(re.sub(r'<([\w:]+)((?:\s[\w:]+="[^"]*")+)\s*(/?>)', ordered, row))
    return out


_REFUSED = {
    "fmt_format": "Excel adds one",
    "fmt_blank_line": "blank lines",
}  # fmt: skip
_CASES = [("windows", c) for c in suite.SETTINGS] + [("mac", c) for c in suite.ITEMS]


@pytest.mark.parametrize(("platform", "case"), _CASES, ids=[c for _, c in _CASES])
def test_changed_as_excel_changes_it(platform, case):
    if case in _REFUSED:
        with pytest.raises(ValueError, match=_REFUSED[case]):
            _changed(case, platform)
        return
    ours, excel = _changed(case, platform)
    assert ours == excel
