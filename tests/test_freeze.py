"""``xlio.edit.Sheet.freeze`` and ``unfreeze`` against View > Freeze Panes (capture ``freeze_ui``).

On a sheet frozen or split already, Excel's command keeps the pane it finds (Freeze Panes is
Unfreeze Panes there); ``freeze`` replaces it, so those cases give Excel's result for the same
rows and columns from a plain sheet.
"""

from __future__ import annotations

import io
from pathlib import Path

import pytest
from capture import freeze

import xlio.edit
from xlio._panes import view

CAPTURES = Path(__file__).parent / "captures"
SAME_AS = {"refrozen": "three two", "over a split": "both"}


def _captured(path: Path) -> dict[str, str]:
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [x.split("\t") for x in lines if x and not x.startswith("#")][1:]
    return {r[0]: r[3] for r in rows}


@pytest.fixture(scope="module")
def bases(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    return freeze.bases(tmp_path_factory.mktemp("freeze"))


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", list(freeze.CASES))
def test_freeze_writes_excels_view(bases, platform, case):
    _, rows, columns = freeze.CASES[case]
    with xlio.edit.open(bases[case]) as package:
        sheet = package.sheet("Data")
        if rows == columns == 0:
            sheet.unfreeze()
        else:
            sheet.freeze(rows, columns)
        out = io.BytesIO()
        package.save_to(out)
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    captured = _captured(folder / "freeze_ui.tsv")
    assert freeze.records(out.getvalue())[0][2] == captured[SAME_AS.get(case, case)]


def test_the_read_back_pane():
    data = io.BytesIO()
    plain = Path(__file__).parent / "files" / "excel" / "pivot_base.xlsx"
    with xlio.edit.open(plain) as package:
        package.sheet("Data").freeze(1, 2)
        package.save_to(data)
    with xlio.open(io.BytesIO(data.getvalue())) as book:
        pane = book["Data"].views[0].pane
        assert pane is not None
        assert (pane.x_split, pane.y_split, pane.top_left_cell, pane.state) == (
            2,
            1,
            "C2",
            "frozen",
        )


@pytest.mark.parametrize(("rows", "columns"), [(0, 0), (-1, 1), (1048576, 0), (0, 16384)])
def test_freeze_refuses_what_leaves_nothing(rows, columns):
    plain = Path(__file__).parent / "files" / "excel" / "pivot_base.xlsx"
    with xlio.edit.open(plain) as package, pytest.raises(ValueError, match=r"freeze|frozen"):
        package.sheet("Data").freeze(rows, columns)


def test_unfreeze_keeps_the_active_panes_selection():
    """Windows' Unfreeze Panes on a frozen sheet with C4 active (case ``refrozen``)."""
    frozen = (
        '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="1" ySplit="1" '
        'topLeftCell="B2" activePane="bottomRight" state="frozen"/><selection pane="topRight" '
        'activeCell="B1" sqref="B1"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/>'
        '<selection pane="bottomRight" activeCell="C4" sqref="C4"/></sheetView></sheetViews>'
    )
    excel = _captured(CAPTURES / "windows" / "freeze_ui.tsv")["refrozen"]
    assert view(frozen.encode(), b"", 0, 0) == excel.encode()
