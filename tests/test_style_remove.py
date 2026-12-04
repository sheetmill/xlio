"""A format taken away, or set to its default, as Excel writes it (capture ``style_remove``).

Each case of the Windows capture changes ``tests/files/excel/style_base.xlsx``: a removal sets a
format on B2 and B3, then takes it away from B2; a default sets a format's default value on B2.
The same changes go through ``xlio.edit.Change`` here, and the records must match Excel's: every
record of ``styles.xml``, each list's ``count`` and the cells' ``s``.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.style_apply import COLUMNS, records
from capture.style_remove import CASES

import xlio
from xlio._restyle import restyle
from xlio.edit import Change

WINDOWS = Path(__file__).parent / "captures" / "windows" / "style_remove.tsv"
BASE = Path(__file__).parent / "files" / "excel" / "style_base.xlsx"
REMOVALS: dict[str, tuple[Change, Change]] = {
    "underline none": (Change(underline="single"), Change(underline="none")),
    "baseline": (Change(vert_align="superscript"), Change(vert_align="baseline")),
    "bold off": (Change(bold=True), Change(bold=False)),
    "italic off": (Change(italic=True), Change(italic=False)),
    "strike off": (Change(strike=True), Change(strike=False)),
    "wrap off": (Change(wrap=True), Change(wrap=False)),
    "shrink off": (Change(shrink=True), Change(shrink=False)),
    "hidden off": (Change(hidden=True), Change(hidden=False)),
    "locked on": (Change(locked=False), Change(locked=True)),
    "pattern none": (Change(fill="FFFF00"), Change(fill_pattern="none")),
    "rotation back": (Change(rotation=45), Change(rotation=0)),
    "indent back": (Change(indent=2), Change(indent=0)),
    "vertical back": (Change(vertical="top"), Change(vertical="bottom")),
    "horizontal back": (Change(horizontal="center"), Change(horizontal="general")),
}
DEFAULTS: dict[str, Change] = {
    "default wrap": Change(wrap=False),
    "default shrink": Change(shrink=False),
    "default indent": Change(indent=0),
    "default vertical": Change(vertical="bottom"),
    "default horizontal": Change(horizontal="general"),
    "default bold": Change(bold=False),
    "default underline": Change(underline="none"),
    "default baseline": Change(vert_align="baseline"),
    "default locked": Change(locked=True),
    "default hidden": Change(hidden=False),
    "solid automatic background": Change(fill="FF0000", fill_background=xlio.Color(auto=True)),
}


def read(path: Path) -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def test_every_case_is_checked():
    assert set(read(WINDOWS)) == set(CASES) == set(REMOVALS) | set(DEFAULTS) | {"base"}


def written(tmp_path: Path, case: str) -> list[list[str]]:
    out = tmp_path / "out.xlsx"
    if case in REMOVALS:
        first, then = REMOVALS[case]
        middle = tmp_path / "middle.xlsx"
        assert restyle(BASE, middle, {"Data": {(2, 2): first, (3, 2): first}}) == 2
        assert restyle(middle, out, {"Data": {(2, 2): then}}) == 1
    else:
        assert restyle(BASE, out, {"Data": {(2, 2): DEFAULTS[case]}}) == 1
    return records(out.read_bytes())


@pytest.mark.parametrize("case", [*REMOVALS, *DEFAULTS])
def test_each_change_writes_what_excel_writes(case, tmp_path):
    assert written(tmp_path, case) == read(WINDOWS)[case]
