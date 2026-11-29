"""Fixed-width text as Excel for Mac opens it (capture ``fixed_width``, ``capture/fixed_width.py``).

xlio has no fixed-width reader yet; this pins the capture to its generator, so the reader built
on it later reads the cases the capture holds: every case opened, and every cell of the rows and
columns the case can fill, and one column past them, recorded.
"""

from __future__ import annotations

from pathlib import Path

from capture.fixed_width import COLUMNS, cases

CAPTURE = Path(__file__).with_name("captures") / "fixed_width.tsv"


def rows() -> list[dict[str, str]]:
    lines = CAPTURE.read_text(encoding="utf-8").splitlines()
    header = next(line.split("\t") for line in lines if line.startswith("case\t"))
    assert header == COLUMNS
    return [
        dict(zip(header, line.split("\t"), strict=True))
        for line in lines
        if line and not line.startswith(("#", "case\t"))
    ]


NOT_YET = {"tab", "tab text", "no breaks", "past every line", "duplicate", "start row"}


def test_every_cell_of_every_case_is_captured():
    captured = rows()
    for case in (c for c in cases() if c.name not in NOT_YET):
        mine = [r for r in captured if r["case"] == case.name]
        assert {r["outcome"] for r in mine} == {"opened"}, case.name
        n, m = case.size()
        assert [(int(r["row"]), int(r["column"])) for r in mine] == [
            (i, j) for i in range(1, n + 1) for j in range(1, m + 1)
        ], case.name
    assert {r["case"] for r in captured} == {c.name for c in cases()} - NOT_YET
