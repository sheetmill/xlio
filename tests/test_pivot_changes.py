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
from tests.test_pivot_refresh import CAPTURES, _rows
from tests.test_pivot_slicers import _captured, _plain
from xlio._pivot import read_cache, read_pivot_table
from xlio.edit import PivotRefresh

_TEXTS = ("errorCaption", "showError", "missingCaption", "showMissing", "mergeItem")


def _table(rows: list) -> tuple[xlio.PivotTable, dict[str, str | None]]:
    """The table as Excel left it, read from its part, and the texts the reader does not give."""

    def root(kind: str) -> ET.Element:
        text = next(r[2] for r in rows if r[0] == "part" and kind in r[1])
        return ET.fromstring(text[text.index("<", 1) :])

    part = root("pivotTables/")
    table = read_pivot_table(part, "", read_cache(root("CacheDefinition"), "", None))
    return table, {n: part.get(n) for n in _TEXTS}


def _changed(case: str, platform: str) -> tuple[list, list]:
    """Ours and Excel's records for a case."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_changes.tsv", case)
    data = suite._base(case)
    definition, texts = _table(rows)
    refreshes = _captured(rows, data)
    if case == "shared_source":  # its new cache is the second
        source = xlio.PivotSource("worksheet", "Data", "A1:E14")
        cache = dataclasses.replace(definition.cache, source=source)
        definition = dataclasses.replace(definition, cache=cache)
    if case == "source_headers":  # the table as it was: the refresh rebuilds its fields
        (held,) = xlio.open(io.BytesIO(data))["Pivot"].pivot_tables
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
        package.book._set_pivot_table(("Pivot", "PT"), definition, refreshes, texts)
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
        row = re.sub(r"</reference>", "", re.sub(r"(<reference\b[^>]*)/>", r"\1>", row))
        row = re.sub(r' dxfId="\d+"', "", row)
        row = re.sub(r'(<reference\b[^>]*?) count="\d+"', r"\1", row)
        out.append(re.sub(r'<([\w:]+)((?:\s[\w:]+="[^"]*")+)\s*(/?>)', ordered, row))
    return out


_REFUSED = {
    "style_none": "draws borders", "fmt_format": "Excel adds one",
    "field_tabular": "neither in compact, outline nor tabular", "fmt_outline": "outline form",
    "fmt_blank_line": "blank lines", **dict.fromkeys(
        ("label_source", "slicer_source", "shared_source"), "a cache of its own"),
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
