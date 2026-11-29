"""Two ``<ext>`` under the conditional-formatting URI in one sheet (capture ``cf_ext_twice``).

Excel refuses such a sheet on both platforms, the second ``<ext>`` empty or not, and opens the
control with one: ``check`` refuses as Excel does, and ``patch`` never writes such a sheet.
"""

from __future__ import annotations

import io
from pathlib import Path

import pytest

pytest.importorskip("openpyxl")
from capture.cf_ext_twice import COLUMNS, EXT_LISTS, files

import xlio

CAPTURES = Path(__file__).with_name("captures")
PLATFORMS = {"mac": CAPTURES / "cf_ext_twice.tsv", "windows": CAPTURES / "windows/cf_ext_twice.tsv"}


def outcomes(path: Path) -> dict[str, str]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = next(line for line in lines if line[0] == "case")
    assert header == COLUMNS
    return {r[0]: r[1] for r in lines[lines.index(header) + 1 :]}


@pytest.mark.parametrize("platform", list(PLATFORMS))
def test_check_refuses_what_excel_refuses(platform):
    got = outcomes(PLATFORMS[platform])
    assert got == {"control": "opened", "twice": "refused", "twice, second empty": "refused"}
    for case, data in files().items():
        if got[case] == "opened":
            xlio.check(io.BytesIO(data))
        else:
            with pytest.raises(xlio.PackageError, match="two conditional-formatting extensions"):
                xlio.check(io.BytesIO(data))


def test_patch_never_writes_such_a_sheet(tmp_path):
    src = tmp_path / "twice.xlsx"
    src.write_bytes(files()["twice"])
    with xlio.open(src) as wb:
        sheet = wb.sheets[0].name
    with pytest.raises(xlio.PackageError, match="two conditional-formatting extensions"):
        xlio.patch(src, tmp_path / "out.xlsx", cells={sheet: {(9, 1): xlio.CellEdit(None, 1.0)}})
    assert not (tmp_path / "out.xlsx").exists()
    assert len(EXT_LISTS) == 3
