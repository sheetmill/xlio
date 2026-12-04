"""A built-in number format named by its id, as Excel writes it (capture ``style_builtin``).

Each case of the Windows capture gives B2 of ``tests/files/excel/style_base.xlsx`` one of Excel's
built-in date and time formats; Excel writes its id, with no format record. Here the same format
goes through ``xlio.edit.Change(number_format=<id>)`` on the same file, and the records must match
Excel's: every record of ``styles.xml``, each list's ``count`` and the cells' ``s``.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.style_apply import COLUMNS, records
from capture.style_builtin import CASES, CODES

from xlio._restyle import restyle
from xlio.edit import Change

WINDOWS = Path(__file__).parent / "captures" / "windows" / "style_builtin.tsv"
BASE = Path(__file__).parent / "files" / "excel" / "style_base.xlsx"


def read(path: Path) -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def written(tmp_path: Path, change: Change) -> list[list[str]]:
    out = tmp_path / "out.xlsx"
    assert restyle(BASE, out, {"Data": {(2, 2): change}}) == 1
    return records(out.read_bytes())


def test_every_case_is_checked():
    assert set(read(WINDOWS)) <= set(CASES) == {f"id {k}" for k in CODES} | {"base", "code mmss.0"}


@pytest.mark.parametrize("number", [k for k in CODES if f"id {k}" in read(WINDOWS)])
def test_an_id_writes_what_excel_writes(number, tmp_path):
    assert written(tmp_path, Change(number_format=number)) == read(WINDOWS)[f"id {number}"]


@pytest.mark.parametrize("number", [45, 46, 47])
def test_a_locale_free_code_writes_its_id(number, tmp_path):
    assert written(tmp_path, Change(number_format=CODES[number])) == read(WINDOWS)[f"id {number}"]


def test_ecma_376s_code_for_47_is_a_custom_format(tmp_path):
    assert written(tmp_path, Change(number_format="mmss.0")) == read(WINDOWS)["code mmss.0"]


@pytest.mark.parametrize("number", [-1, 82, 164, True, 14.0])
def test_anything_but_a_built_in_id_is_refused(number, tmp_path):
    with pytest.raises(ValueError, match="not a built-in number format id"):
        written(tmp_path, Change(number_format=number))
