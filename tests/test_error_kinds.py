"""Every error Excel holds, read on both platforms while the workbook is open.

Captures ``error_kinds`` (the Mac's) and ``windows/error_kinds`` (``capture/error_kinds.py``):
the text A1 and ``=A1`` show, ``ERROR.TYPE`` of each, ``ISERROR`` and ``VALUETOTEXT`` agree row
by row on the two platforms, and the cases are the generator's.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("openpyxl")
from capture.error_kinds import FIELDS, files

CAPTURES = Path(__file__).with_name("captures")
SHARED = ("outcome", "A1 shown", "=A1 shown", "ERROR.TYPE(A1)", "ISERROR(A1)",
          "ERROR.TYPE(=A1)", "VALUETOTEXT(A1)")  # fmt: skip


def rows(path: Path) -> dict[str, dict[str, str]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = next(line for line in lines if line[0] == "case")
    return {
        line[0]: dict(zip(header, line, strict=True))
        for line in lines
        if len(line) == len(header) and line[0] != "case" and not line[0].startswith("# ")
    }


def test_both_platforms_hold_every_case_alike():
    mac, windows = rows(CAPTURES / "error_kinds.tsv"), rows(CAPTURES / "windows/error_kinds.tsv")
    fs = files()
    cases = {*fs.xlsx, *(f"csv {f} {x}" for f in fs.csv for x in FIELDS)}
    assert set(mac) == set(windows) == cases
    assert {c: [mac[c][k] for k in SHARED] for c in cases} == {
        c: [windows[c][k] for k in SHARED] for c in cases
    }
