"""``pivot_formats_dropped`` against what ``set_pivot_table`` then removes, name by name."""

from __future__ import annotations

import collections
import dataclasses
import io
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest
from capture import pivot_conditions, pivot_field_moves, pivot_regroup

import xlio
import xlio.edit
from tests.test_pivot_field_moves import _excel, _given, _refresh, _table, _texts
from tests.test_pivot_refresh import _refresh_of
from tests.test_pivot_slicers import _value
from xlio._pivot import read_cache, read_pivot_table, read_records

Key = tuple[str, str]
Names = tuple[str, ...]
_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_DATA = 4294967294


def _held(data: bytes) -> dict[Key, collections.Counter[Names]]:
    """Each pivot table's formats and conditional formats, read from its part: the fields named."""
    out: dict[Key, collections.Counter[Names]] = {}
    with xlio.open(io.BytesIO(data)) as book:
        for sheet in book:
            for table in sheet.pivot_tables:
                names = [f.name for f in table.fields]
                root = book.parts.xml(table.part)
                found = out[sheet.name, table.name] = collections.Counter()
                for record in (
                    *root.iter(f"{_MAIN}format"),
                    *root.iter(f"{_MAIN}conditionalFormat"),
                ):
                    fields = [int(e.attrib["field"]) for e in record.iter() if "field" in e.attrib]
                    found[tuple(sorted({table.data_caption if k in (-2, _DATA) else names[k]
                                        for k in fields}))] += 1  # fmt: skip
    return out


def _checked(data: bytes, definition: xlio.PivotTable, refreshes: dict, key: Key) -> dict:
    """What is told of a change, the same as what it takes; the counts of it by table."""
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        told = package.book.pivot_formats_dropped(key, definition)
        package.book.set_pivot_table(key, definition, refreshes)
        package.save_to(out)
    before, after = _held(data), _held(out.getvalue())
    gone = {k: before[k] - after[k] for k in before if before[k] - after[k]}
    assert {k: collections.Counter(tuple(sorted(n)) for n in v) for k, v in told.items()} == gone
    assert not any(after[k] - before[k] for k in before)
    return {k: sum(v.values()) for k, v in gone.items()}


_CHANGES = [(m, c) for m in (pivot_conditions, pivot_field_moves) for c in m.CASES]


def _changes(module, case: str) -> bool:
    """Whether the case's first step changes the table alone, with no refresh or move."""
    step = module.CASES[case][1][0]
    op = (step[-1] if isinstance(step, list) else step)["op"]
    return op in ("pivot_settings", "press_keys") and case != "alone_group"


@pytest.mark.parametrize(("module", "case"), [x for x in _CHANGES if _changes(*x)],
                         ids=lambda x: x if isinstance(x, str) else x.SUITE)  # fmt: skip
def test_what_a_change_takes_is_told(module, case):
    data = (module.FILES / f"{module.CASES[case][0]}.xlsx").read_bytes()
    rows = _excel(case, module.SUITE)[1]
    with xlio.open(io.BytesIO(data)) as book:
        (held,) = book["Pivot"].pivot_tables
    key = ("Pivot", "PT")
    _checked(data, _given(held, _table(rows)), {key: _texts(_refresh(data, rows))}, key)


def _with_rules(data: bytes, field: int) -> bytes:
    """Each pivot table given two conditional formats: for the field's values, and for every one."""
    rules = b"".join(
        b'<conditionalFormat scope="%s" priority="%d"><pivotAreas count="1"><pivotArea outline="0" '
        b'collapsedLevelsAreSubtotals="1" fieldPosition="0"><references count="%d"><reference '
        b'field="4294967294" count="1" selected="0"><x v="0"/></reference>%s</references>'
        b"</pivotArea></pivotAreas></conditionalFormat>" % row
        for row in ((b"field", 901, 2, b'<reference field="%d" count="0" selected="0"/>' % field),
                    (b"data", 902, 1, b""))
    )  # fmt: skip
    block = b'<conditionalFormats count="2">' + rules + b"</conditionalFormats>"
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = body.replace(b"<pivotTableStyleInfo", block + b"<pivotTableStyleInfo", 1)
            dst.writestr(info, body)
    return out.getvalue()


# case: its rules' field, what each of its groupings takes of the two tables' own two rules
_GROUPED = {"numbers": "Size", "dates": "Date", "by_hand": "Region", "by_hand_columns": "Region",
            "dates_columns": "Date"}  # fmt: skip


@pytest.mark.parametrize("case", list(_GROUPED))
def test_what_a_grouping_takes_is_told_for_every_table_on_the_cache(case):
    path: Path = pivot_regroup.FILES / f"{case}.xlsx"
    with xlio.open(path) as book:
        names = [f.name for f in book["Pivot"].pivot_tables[0].fields]
    data = _with_rules(path.read_bytes(), names.index(_GROUPED[case]))
    target = pivot_regroup.CASES[case][1]
    for n in range(1, len(pivot_regroup.CASES[case][2]) + 1):
        rows = _excel(case, pivot_regroup.SUITE)[n]
        parts = {r[1]: r[2][r[2].index("<", 1) :].encode() for r in rows if r[0] == "part"}
        (cache,) = [read_cache(ET.fromstring(x), "", None) for p, x in parts.items()
                    if "Defin" in p]  # fmt: skip
        (records,) = [x for p, x in parts.items() if "Records" in p]
        held = list(read_records(io.BytesIO(records), "", cache.fields, 1 << 20))
        cells = {}
        for kind, at, *rest in rows:
            if kind == "cell":
                column, row = map(int, at.split("!")[1].split(","))
                cells[row, column] = _value(rest[0])
        tables = [read_pivot_table(ET.fromstring(x), "", cache) for p, x in parts.items()
                  if "/pivotTable" in p]  # fmt: skip
        refreshes = {("Pivot", t.name): _texts(_refresh_of(t, held, cells)) for t in tables}
        (wanted,) = [t for t in tables if (t.name == "PT") == (target == "PT")]
        with xlio.open(io.BytesIO(data)) as book:
            own = next(t for t in book["Pivot"].pivot_tables if t.name == wanted.name)
        wanted = dataclasses.replace(
            wanted, unparsed=own.unparsed, formats=own.formats, filters=own.filters
        )
        out = io.BytesIO()
        taken = _checked(data, wanted, refreshes, ("Pivot", wanted.name))
        if case == "numbers" and n == 1:  # grouped in place: one rule of each table
            assert taken == {("Pivot", t.name): 1 for t in tables}
        with xlio.edit.open(io.BytesIO(data)) as package:
            package.book.set_pivot_table(("Pivot", wanted.name), wanted, refreshes)
            package.save_to(out)
        data = out.getvalue()
