"""The quote prefix, as Excel writes it (capture ``quote_prefix``).

Each case of the Windows capture assigns a text with a leading apostrophe to cells of
``tests/files/excel/style_base.xlsx``; Excel gives each cell a cell format with
``quotePrefix="1"``. Here ``xlio.edit.Change(quote_prefix=True)`` makes the same change on the
same file, and the records must match Excel's: every record of ``styles.xml``, each list's
``count`` and the cells' ``s``. On a cell with a format of its own, Excel's save drops the old
format no cell uses any more and renumbers; xlio keeps it (``CAPTURING.md``, "A cell format left
unused is kept"), which the expected records here account for.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.quote_prefix import CASES
from capture.style_apply import COLUMNS, records

from xlio._restyle import restyle
from xlio.edit import Change

WINDOWS = Path(__file__).parent / "captures" / "windows" / "quote_prefix.tsv"
BASE = Path(__file__).parent / "files" / "excel" / "style_base.xlsx"
PREFIX = Change(quote_prefix=True)
CELLS = {
    "formula text": [(2, 2)],
    "number text": [(2, 2)],
    "plain text": [(2, 2)],
    "two cells": [(2, 2), (3, 2)],
    "text over it": [(2, 2)],  # the prefix stays when a text without one is assigned
}


def read(path: Path) -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def written(
    tmp_path: Path, cells: list[tuple[int, int]], change: Change = PREFIX
) -> list[list[str]]:
    out = tmp_path / "out.xlsx"
    assert restyle(BASE, out, {"Data": dict.fromkeys(cells, change)}) == len(cells)
    return records(out.read_bytes())


def test_every_case_is_checked():
    assert set(read(WINDOWS)) == set(CASES) == set(CELLS) | {"base", "on a format"}


@pytest.mark.parametrize("case", list(CELLS))
def test_the_prefix_writes_what_excel_writes(case, tmp_path):
    assert written(tmp_path, CELLS[case]) == read(WINDOWS)[case]


def test_on_a_format_the_old_one_is_kept(tmp_path):
    excel = read(WINDOWS)["on a format"]
    new = next(x for k, i, x in excel if k == "xf" and i == "3")
    old = next(x for k, i, x in read(WINDOWS)["base"] if k == "xf" and i == "3")
    expected = []
    for kind, index, xml in excel:
        if kind == "count" and index == "cellXfs":
            xml = "5"
        elif kind == "xf" and index == "3":
            xml = old
        elif kind == "cell" and index == "A3":
            xml = "4"
        expected.append([kind, index, xml])
        if kind == "xf" and index == "3":
            expected.append(["xf", "4", new])
    assert written(tmp_path, [(3, 1)]) == expected


def test_false_takes_the_prefix_away(tmp_path):
    first = tmp_path / "first.xlsx"
    restyle(BASE, first, {"Data": {(2, 2): PREFIX}})
    out = tmp_path / "out.xlsx"
    restyle(first, out, {"Data": {(2, 2): Change(quote_prefix=False)}})
    rows = records(out.read_bytes())
    xfs = [x for k, _, x in rows if k == "xf"]
    b2 = next(x for k, i, x in rows if k == "cell" and i == "B2")
    assert "quotePrefix" not in xfs[int(b2 or 0)]  # the default format, reused
