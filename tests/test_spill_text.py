"""Text an array formula fills, written as Excel writes it (capture ``spill_text``).

Excel for Mac and Excel for Windows save the same records: each text cell of a dynamic or a
legacy array is a formula's cached string (``t="str"``, the text in ``<v>``), the shared strings
untouched; the master carries ``t`` before ``cm``. Here ``patch`` writes the same masters and the
values they fill (``fills=``) into a workbook of its own, and every cell of C1:O4 must be
Excel's record.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture module builds its workbook with it
from capture.spill_text import COLUMNS, records

import xlio

HERE = Path(__file__).parent
BASE = HERE / "files" / "excel" / "string_base.xlsx"  # a workbook without metadata: cm="1" made
MASTERS = {
    (1, 3): ('IF(TRUE,{"x","y";"z","w"})', "x", "C1:D2", True),
    (1, 6): ('"t"&_xlfn.SEQUENCE(3)', "t1", "F1:F3", True),
    (1, 8): ('IF(TRUE,{"a",1;TRUE,#N/A})', "a", "H1:I2", True),
    (1, 11): ('"u"&ROW(K1:K3)', "u1", "K1:K3", False),
    (1, 13): ('IF(TRUE,{"alpha";"beta";"gamma"})', "alpha", "M1:M3", True),
}
VALUES = {
    (1, 4): "y", (2, 3): "z", (2, 4): "w", (2, 6): "t2", (3, 6): "t3", (1, 9): 1.0,
    (2, 8): True, (2, 9): xlio.ErrorCode("#N/A"), (2, 11): "u2", (3, 11): "u3",
    (2, 13): "beta", (3, 13): "gamma",
}  # fmt: skip


def captured(path: Path) -> list[list[str]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    return [row[1:] for row in lines[header + 1 :]]


def test_both_platforms_save_the_same_records():
    assert captured(HERE / "captures" / "spill_text.tsv") == captured(
        HERE / "captures" / "windows" / "spill_text.tsv"
    )


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_patch_writes_filled_text_as_excel_writes_it(platform, tmp_path):
    path = HERE / "captures" / ("windows/" if platform == "windows" else "") / "spill_text.tsv"
    excel = [r for r in captured(path) if r[0] == "cell"]
    cells = {
        at: xlio.CellEdit(formula, value, array_ref=ref, dynamic=dynamic)
        for at, (formula, value, ref, dynamic) in MASTERS.items()
    }
    fills = [xlio.ArrayFill(1, 3, 4, 13, lambda r, c: VALUES.get((r, c)))]
    out = tmp_path / "out.xlsx"
    xlio.patch(BASE, out, cells={"Data": cells}, fills={"Data": fills})
    assert [r for r in records(out.read_bytes()) if r[0] == "cell"] == excel
    with zipfile.ZipFile(BASE) as a, zipfile.ZipFile(out) as b:
        assert a.read("xl/sharedStrings.xml") == b.read("xl/sharedStrings.xml")
