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
"""

from __future__ import annotations

import datetime
import io
from pathlib import Path
from typing import Any

import pytest
from capture import pivot_refresh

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
