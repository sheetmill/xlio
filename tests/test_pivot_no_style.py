"""The borders of a pivot table without a style (capture ``pivot_no_style``, both platforms)."""

from __future__ import annotations

import dataclasses
import io
import re

import pytest
from capture import pivot_no_style as suite

import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_refresh import CAPTURES, _captured, _rows, _untouched
from xlio.edit import PivotRefresh

_REFUSED = {c: "AutoFormat" for c, (kind, _) in suite.CASES.items() if kind.startswith("auto")}


def given(rows: list) -> PivotRefresh:
    """The refresh as a caller gives it: no blank lines, each item's text."""
    refresh = _captured([r[:3] for r in rows])
    kept = [k for k, line in enumerate(refresh.row_lines) if line.type != "blank"]
    return dataclasses.replace(
        refresh, row_lines=[refresh.row_lines[k] for k in kept],
        values={(kept.index(i), j, d): v for (i, j, d), v in refresh.values.items() if i in kept},
        item_texts={n: [f"{i.value:g}" if isinstance(i.value, float) else str(i.value)
                        for i in items] for n, items in refresh.items.items()},
    )  # fmt: skip


def refreshed(case: str, platform: str) -> tuple[list[str], list[str]]:
    """Ours and Excel's records of the refresh."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_no_style.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", given(rows))
        package.save_to(out)
    return _alike(_plain(suite.records(out.getvalue())), case), _alike(_plain(rows), case)


def _alike(rows: list[str], case: str) -> list[str]:
    """Without what the bases bring: an extension no old table has, and a table's older cells."""

    def older(row: str) -> bool:
        if not row.startswith("cell"):
            return False
        column, line = map(int, row.split("\t")[1].split(","))
        return (case.startswith("page_columns") and line < 26) or (
            case == "shapes_empty_none" and column > 3)  # fmt: skip

    rows = [r for r in rows if not older(r)]
    if case.startswith("old_"):
        rows = [re.sub(r'<ext uri="\{962EF5D1[^"]*".*?</ext>', "", r) for r in rows]
    return rows


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_refresh_draws_the_borders(case, platform):
    if case in _REFUSED:
        with pytest.raises(ValueError, match=_REFUSED[case]):
            refreshed(case, platform)
        return
    ours, excel = refreshed(case, platform)
    if case == "shapes_empty_pages":
        ours, excel = _untouched(ours), _untouched(excel)
    assert ours == excel


def test_a_build_without_a_style():
    """A table built with no style has the lines Excel draws once its style is none."""
    rows = _rows(CAPTURES / "windows" / "pivot_no_style.tsv", "built")
    excel = {tuple(map(int, r[1].split(","))): r[5] for r in rows if r[0] == "cell"}
    part = next(r[2] for r in rows if r[0] == "part" and 'name="Built"' in r[2])
    # its cache, over the 12 records of A1:D13, is the second beside the other table's
    cache = next(r[2] for r in rows if r[0] == "part" and 'ref="A1:D13"' in r[2])
    records = next(r[2] for r in rows if "Records" in r[1] and 'count="12"' in r[2][:900])
    lone = [["part", f"xl/pivot{n}.xml", text] for n, text in (
        ("Tables/pivotTable", part), ("Cache/pivotCacheDefinition", cache),
        ("Cache/pivotCacheRecords", records))]  # fmt: skip
    refresh = given(lone + [r for r in rows if r[0] == "cell"])
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base("built"))) as package:
        package.sheet("Pivot").add_pivot_table(
            "Data!A1:D13", refresh, row=40, column=1, rows=["Region"], columns=["Year"],
            values=[("Amount", "sum")], style="", name="Built",
        )  # fmt: skip
        package.save_to(out)
    ours = {tuple(map(int, r[1].split(","))): r[5] for r in suite.records(out.getvalue())
            if r[0] == "cell"}  # fmt: skip
    below = {k: v for k, v in excel.items() if k[1] >= 40}
    assert len(below) > 20
    assert {k: v for k, v in ours.items() if k[1] >= 40} == below
