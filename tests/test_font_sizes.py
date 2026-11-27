"""Cell font sizes read as Excel for Windows gives them while the workbook is open.

The Windows captures ``tests/captures/windows/font_sizes.tsv`` and ``font_doubles.tsv``
(``capture/font_job.py``): each workbook is ``edges``' with its font's size rewritten; the job read
A1's ``Font.Size`` while it was open. Excel keeps a size in twentieths of a point, cut down from
the double its text reads as; a size from 409.6 is refused.
"""

from __future__ import annotations

import io
from decimal import Decimal
from pathlib import Path

import pytest

import xlio

pytest.importorskip("openpyxl")
from capture.font_job import SUITES, files

WINDOWS = Path(__file__).with_name("captures") / "windows"


def rows(suite: str) -> dict[str, dict[str, str]]:
    lines = (WINDOWS / f"{suite}.tsv").read_text(encoding="utf-8").splitlines()
    header = next(line.split("\t") for line in lines if line.startswith("case\t"))
    return {
        row["case"]: row
        for row in (
            dict(zip(header, line.split("\t"), strict=True))
            for line in lines
            if line.strip() and not line.startswith(("#", "case\t"))
        )
    }


CASES = [(suite, case) for suite in SUITES for case in files(suite)]


@pytest.mark.parametrize("suite", list(SUITES))
def test_every_case_is_captured(suite):
    assert set(rows(suite)) == set(files(suite))


@pytest.mark.parametrize(("suite", "case"), CASES, ids=[f"{s}: {c}" for s, c in CASES])
def test_a_cell_font_size_reads_as_excel_holds_it(suite, case):
    row, data = rows(suite)[case], files(suite)[case][1]
    if row["outcome"] == "refused":
        with pytest.raises(xlio.PackageError, match="font size"), xlio.open(io.BytesIO(data)) as wb:
            _ = wb.styles  # the styles part is read when asked for
        return
    with xlio.open(io.BytesIO(data)) as wb:
        cell = next(c for c in wb.sheets[0].cells() if (c.row, c.column) == (1, 1))
        size = wb.styles.fonts[wb.styles.cell_formats[cell.style].font_id].size
    assert size == float(row["A1 Font.Size"])


def test_every_twentieth_reads_as_itself():
    from xlio._styles import font_size

    for k in range(20, 8192):
        twentieth = Decimal(k) / 20
        exact = float(twentieth)
        for text in (str(twentieth), format(exact, ".17g")):
            assert font_size(text) == exact, text
