"""The calculation chain after formula cells change, as Excel's save leaves it (``calc_chain``).

Each case of the Windows capture ``tests/captures/windows/calc_chain.tsv`` changes formula cells
of ``tests/files/excel/chain_base.xlsx`` (a chain Excel wrote) and saves it; here the same change
goes through ``xlio.edit`` (and ``xlio.patch``) on the same base, and the chain must match
Excel's entry for entry, with the package's relationship and content type for it. One difference
is expected: a formula rewritten as another formula keeps its entry where it was, where Excel
moves it to the front when it recalculates (and shifts ``l`` and ``s`` with it); xlio's chain is
the base's.
"""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.apply_job import COLUMNS
from capture.calc_chain import BASE, CASES, records

import xlio
import xlio.edit

WINDOWS = Path(__file__).parent / "captures" / "windows" / "calc_chain.tsv"
Edit = Callable[[xlio.edit.Package], None]
SHEET1_FORMULAS = [(1, 2), (2, 2), (3, 2), (1, 3)]
SHEET2_FORMULAS = [(1, 1), (2, 1)]


def _clear(sheet: str, cells: list[tuple[int, int]]) -> Edit:
    def run(package: xlio.edit.Package) -> None:
        for r, c in cells:
            package.sheet(sheet).clear(r, c)

    return run


def _all(package: xlio.edit.Package) -> None:
    _clear("Sheet1", SHEET1_FORMULAS)(package)
    _clear("Sheet2", SHEET2_FORMULAS)(package)


EDITS: dict[str, Edit] = {
    "overwrite": lambda p: p.sheet("Sheet1").set(2, 2, 5),
    "clear": _clear("Sheet1", [(3, 2)]),
    "formula again": lambda p: p.sheet("Sheet1").set_formula(1, 2, "A1*3"),
    "first of a sheet": lambda p: p.sheet("Sheet2").set(1, 1, 1),
    "a sheet's last": _clear("Sheet2", SHEET2_FORMULAS),
    "all": _all,
}
KEPT_AS_WRITTEN = {"formula again"}  # Excel reorders the chain as it recalculates


def read(path: Path) -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def test_every_case_is_checked():
    assert set(read(WINDOWS)) == set(CASES) == set(EDITS) | {"base"}


def test_the_base_is_the_one_excel_saved():
    assert records(BASE.read_bytes()) == read(WINDOWS)["base"]


@pytest.mark.parametrize("case", list(EDITS))
def test_each_edit_leaves_the_chain_as_excel_does(case, tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        EDITS[case](package)
        package.save(out)
    expected = read(WINDOWS)["base" if case in KEPT_AS_WRITTEN else case]
    assert records(out.read_bytes()) == expected


def test_patch_prunes_the_chain_too(tmp_path):
    out = tmp_path / "out.xlsx"
    edits = {"Sheet1": {rc: xlio.CellEdit(None, None) for rc in SHEET1_FORMULAS},
             "Sheet2": {rc: xlio.CellEdit(None, None) for rc in SHEET2_FORMULAS}}  # fmt: skip
    xlio.patch(BASE, out, cells=edits)
    assert records(out.read_bytes()) == read(WINDOWS)["all"]
    xlio.patch(BASE, out, cells={"Sheet1": {(3, 2): xlio.CellEdit(None, 5.0)}})
    assert records(out.read_bytes()) == read(WINDOWS)["clear"]


def test_an_entry_that_goes_passes_its_sheet_to_the_next():
    from xlio._chain import prune

    data = b'<calcChain><c r="A1" i="2" l="1"/><c r="A2"/><c r="B1" i="3"/></calcChain>'
    assert prune(data, {b"2": [(1, 1)]}) == (
        b'<calcChain><c r="A2" i="2" l="1"/><c r="B1" i="3"/></calcChain>'
    )
    assert prune(data, {b"2": [(1, 1), (2, 1)], b"3": [(1, 2)]}) is None
