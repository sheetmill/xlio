"""Outline levels and collapsed lines written through ``xlio.edit`` (capture ``outline_group``)."""

from __future__ import annotations

import io
import re
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it

from capture import outline_group as outline

import xlio.edit
from xlio.edit import ColumnChange, RowChange, SheetFormat

CAPTURES = Path(__file__).parent / "captures"
KEPT = ("outlineLevel", "hidden", "collapsed", "outlineLevelRow", "outlineLevelCol",
        "customWidth", "summaryBelow")  # fmt: skip


def _shape(rows: list[list[str]]) -> list[tuple[str, str, dict[str, str]]]:
    out = []
    for kind, index, xml in rows:
        if xml == "absent":
            continue
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', xml))
        if kind == "col":
            index = f"{attrs['min']}:{attrs['max']}"
        out.append((kind, index, {k: v for k, v in attrs.items() if k in KEPT}))
    return out


def _captured(platform: str) -> dict[str, list[list[str]]]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out: dict[str, list[list[str]]] = {}
    for line in (folder / "outline_group.tsv").read_text(encoding="utf-8").splitlines()[1:]:
        if line and not line.startswith(("#", "case\t")):
            case, *rest = line.split("\t")
            out.setdefault(case, []).append(rest)
    return out


LEVEL1 = RowChange(outline_level=1)
EDITS = {
    "rows": [("rows", 2, 4, LEVEL1)],
    "nested": [("rows", 2, 2, LEVEL1), ("rows", 3, 4, RowChange(outline_level=2)),
               ("rows", 5, 6, LEVEL1)],
    "columns": [("columns", 2, 4, ColumnChange(outline_level=1))],
    "collapsed rows": [("rows", 2, 4, RowChange(outline_level=1, hidden=True)),
                       ("rows", 5, 5, RowChange(collapsed=True))],
    "collapsed columns": [("columns", 2, 4, ColumnChange(outline_level=1, hidden=True)),
                          ("columns", 5, 5, ColumnChange(collapsed=True))],
    "above": [("rows", 3, 5, RowChange(outline_level=1, hidden=True)),
              ("rows", 2, 2, RowChange(collapsed=True))],
}  # fmt: skip


@pytest.fixture(scope="module")
def bases(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    return outline.bases(tmp_path_factory.mktemp("outline"))


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", list(outline.CASES))
def test_outline_as_excel_writes_it(bases, platform, case):
    out = io.BytesIO()
    with xlio.edit.open(bases[case]) as package:
        sheet = package.sheet("Data")
        if "columns" in case:  # Excel's save states the default width a new <col> takes
            rows = _captured(platform)[case]
            width = re.search(r'defaultColWidth="([^"]*)"', rows[1][2]) or re.search(
                r'width="([^"]*)"', next(r[2] for r in rows if r[0] == "col")
            )  # Windows' save states none: the width its new <col> takes
            assert width is not None
            sheet.set_sheet_format(SheetFormat(default_column_width=float(width[1])))
        for kind, first, last, change in EDITS[case]:
            if kind == "rows":
                sheet.set_rows(first, last, change)
            else:
                sheet.set_columns(first, last, change)
        package.save_to(out)
    assert _shape(outline.records(out.getvalue())) == _shape(_captured(platform)[case])
