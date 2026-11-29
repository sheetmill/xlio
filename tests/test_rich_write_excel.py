"""Excel opens what ``patch`` writes as rich values, as the errors written (capture ``rich_write``).

Each case is a workbook ``capture/rich_write.py`` has ``xlio.patch`` write; on both platforms
Excel opens every one without a repair, and ``ERROR.TYPE`` of each written error is that pair's.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("openpyxl")
from capture.rich_write import COLUMNS, cases, pairs

CAPTURES = Path(__file__).with_name("captures")
PLATFORMS = {"mac": CAPTURES / "rich_write.tsv", "windows": CAPTURES / "windows/rich_write.tsv"}


def shown(path: Path) -> dict[tuple[str, str], str]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = next(line for line in lines if line[0] == "case")
    assert header == COLUMNS
    rows = [dict(zip(header, line, strict=True)) for line in lines[lines.index(header) + 1 :]]
    assert {r["outcome"] for r in rows} == {"opened"}  # no repair
    return {(r["case"], r["cell"]): r["shown"].removeprefix("text:") for r in rows}


@pytest.mark.parametrize("platform", list(PLATFORMS))
def test_excel_opens_every_file_with_the_errors_written(platform):
    got = shown(PLATFORMS[platform])
    assert sorted(got) == sorted((c, ref) for c, (_, refs) in cases().items() for ref in refs)
    for r, pair in enumerate(pairs(), start=3):
        assert got["fresh", f"B{r}"] == str(pair.error_type), pair  # type: ignore[attr-defined]
        assert got["fresh", f"A{r}"] in (pair.text, "#" * len(got["fresh", f"A{r}"])), pair  # type: ignore[attr-defined]
    assert (got["handmade", "A40"], got["handmade", "B40"]) == ("#SPILL!", "9")
    assert [got["error record", c] for c in ("A1", "A5", "B5")] == ["#CALC!", "#FIELD!", "13"]
    assert [got["dynamic", c] for c in ("G1", "G2", "A3", "B3")] == ["1", "2", "#CALC!", "14"]
