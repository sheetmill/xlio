"""A sheet's ``<dimension>`` and the rows the writer adds, as Excel writes them (``sheet_extent``).

Each case of the Windows capture ``tests/captures/windows/sheet_extent.tsv`` changes cells of a
base Excel saved (``tests/files/excel/extent_<font>.xlsx``) and saves it; here the same change
goes through ``xlio.edit`` (a row's height through ``xlio._layout``) on the same base, and the
records must match Excel's: the worksheet's root tag, ``<dimension>``, ``<sheetFormatPr>``, each
row's start tag and its cells; all but ``spans``, an optional hint dropped from a row whose cells
change and not written on a row added (Excel writes it on every row, as the span of the row's
block of 16; ``CAPTURING.md``, "Row hints are not recomputed").
"""

from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.apply_job import COLUMNS
from capture.sheet_extent import CASES, FONTS, _base_of, records

import xlio.edit
from xlio._layout import RowChange, SheetChange, relayout

WINDOWS = Path(__file__).parent / "captures" / "windows" / "sheet_extent.tsv"
BLOCK = [(r, c) for r in (2, 3, 4) for c in (2, 3, 4)]

Edit = Callable[[xlio.edit.Package], None]


def _set(*cells: tuple[int, int, object]) -> Edit:
    def run(package: xlio.edit.Package) -> None:
        for r, c, v in cells:
            package.sheet("Sheet1").set(r, c, v)  # type: ignore[arg-type]

    return run


def _clear(cells: list[tuple[int, int]], then: Edit | None = None) -> Edit:
    def run(package: xlio.edit.Package) -> None:
        for r, c in cells:
            package.sheet("Sheet1").clear(r, c)
        if then is not None:
            then(package)

    return run


def _bold(package: xlio.edit.Package) -> None:
    style = package.styles.cell_format(0, xlio.edit.Change(bold=True))
    package.sheet("Sheet1").set_style(9, 6, style)


EDITS: dict[str, Edit] = {
    **{f"{font} add past": _set((7, 6, 1)) for font in FONTS},
    "add above left": _set((1, 1, 1)),
    "add inside": _set((3, 3, 5)),
    "add in a row": _set((3, 6, 1)),
    "add two rows": _set((7, 6, 1), (9, 2, "text")),
    "clear last column": _clear([(r, 4) for r in (2, 3, 4)]),
    "clear last row": _clear([(4, c) for c in (2, 3, 4)]),
    "clear all": _clear(BLOCK),
    "clear and add": _clear(BLOCK, _set((7, 6, 1))),
    "format past": _bold,
}
HEIGHTS = {"height past": SheetChange(rows={12: RowChange(height=30)})}
BASES = {f"{font} base" for font in FONTS}


def read(path: Path) -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def _no_spans(rows: list[list[str]]) -> list[list[str]]:
    return [[k, re.sub(r' spans="[^"]*"', "", i), x] for k, i, x in rows]


def test_every_case_is_checked():
    assert set(read(WINDOWS)) == set(CASES) == set(EDITS) | set(HEIGHTS) | BASES


@pytest.mark.parametrize("font", list(FONTS))
def test_each_base_is_the_one_excel_saved(font):
    assert records(_base_of(f"{font} base").read_bytes()) == read(WINDOWS)[f"{font} base"]


@pytest.mark.parametrize("case", [*EDITS, *HEIGHTS])
def test_each_edit_writes_what_excel_writes(case, tmp_path):
    out = tmp_path / "out.xlsx"
    if case in HEIGHTS:
        relayout(_base_of(case), out, {"Sheet1": HEIGHTS[case]})
    else:
        with xlio.edit.open(_base_of(case)) as package:
            EDITS[case](package)
            package.save(out)
    assert _no_spans(records(out.read_bytes())) == _no_spans(read(WINDOWS)[case])


@pytest.mark.parametrize(("a1", "expected"), [(None, "F7"), (1, "A1:F7")])
def test_a1_is_told_apart_from_an_empty_sheet(a1, expected, tmp_path):
    import xlsxwriter

    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    wb = xlsxwriter.Workbook(str(base))
    ws = wb.add_worksheet("Sheet1")
    if a1 is not None:
        ws.write_number(0, 0, a1)
    wb.close()
    assert records(base.read_bytes())[1][2] == '<dimension ref="A1"/>'
    with xlio.edit.open(base) as package:
        package.sheet("Sheet1").set(7, 6, 1)
        package.save(out)
    assert records(out.read_bytes())[1][2] == f'<dimension ref="{expected}"/>'
