"""What Excel does on opening a pivot table whose cache asks for a refresh (``refreshOnLoad``).

Captures ``pivot_load`` (``capture/pivot_load.py``): Excel for Mac and for Windows, each case built
from Excel's own pivot (``tests/files/excel/pivot_base.xlsx``) and opened with alerts off; Mac
twins paired with the Windows rows. xlio writes no pivot yet: these hold the rules a writer that
leaves the computing to Excel would rest on.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest

CAPTURES = Path(__file__).parent / "captures"
WINDOWS = CAPTURES / "windows"
MAIN = ["control", "stale", "flag", "stale flag", "item flag", "no records flag", "no cells flag"]
REFRESHED = {"flag": 100.0, "stale flag": 1090.0, "item flag": 40.0, "no records flag": 1090.0,
             "no cells flag": 1090.0, "no lines flag": 1090.0}  # fmt: skip
QUITS = ["no items flag", "bare flag", "bare small flag"]


def _rows(path: Path) -> dict[str, list[list[str]]]:
    out: dict[str, list[list[str]]] = {}
    lines = [x for x in path.read_text(encoding="utf-8").splitlines() if not x.startswith("#")]
    for line in lines[1:]:
        case, *rest = line.split("\t")
        out.setdefault(case, []).append(rest)
    return out


def _suite(case: str) -> str:
    return "pivot_load" if case in MAIN else "pivot_load_" + case.replace(" ", "_")


def _case(platform: str, case: str) -> list[list[str]]:
    folder = WINDOWS if platform == "windows" else CAPTURES
    return _rows(folder / f"{_suite(case)}.tsv")[case]


def _open(rows: list[list[str]], label: str) -> str:
    return next("\t".join(r[2:]) for r in rows if r[0] == "open" and r[1] == label)


def _part(rows: list[list[str]], name: str) -> str:
    return next(r[2] for r in rows if r[0] == "part" and r[1].endswith(name))


PLATFORMS = ["mac", "windows"]


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", list(REFRESHED))
def test_excel_refreshes_a_flagged_pivot_on_opening(platform, case):
    """The cells are refreshed by the first read, the workbook marked changed, the flag kept."""
    rows = _case(platform, case)
    for when in ("at once", "after 30 s"):
        assert _open(rows, f"{when} row 4").split("\t") == ["East", repr(REFRESHED[case])]
    assert _open(rows, "saved") == "False"
    cache = _part(rows, "pivotCacheDefinition1.xml")
    assert 'refreshOnLoad="1"' in cache
    assert 'refreshedDate="new"' in cache


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", ["control", "stale"])
def test_without_the_flag_excel_shows_the_stored_cells(platform, case):
    rows = _case(platform, case)
    assert _open(rows, "after 30 s row 4").split("\t") == ["East", "100.0"]
    assert _open(rows, "saved") == "True"
    assert 'refreshedDate="base"' in _part(rows, "pivotCacheDefinition1.xml")


def test_windows_refreshes_only_with_its_window_up():
    """A job that sends no keys (Excel's window not brought up) sees no refresh, even saved."""
    rows = _rows(WINDOWS / "pivot_load_quiet.tsv")
    for case in ("flag", "stale flag"):
        assert _open(rows[case], "at once row 4").split("\t") == ["East", "100.0"]
        assert _open(rows[case], "saved") == "True"
        assert 'refreshedDate="base"' in _part(rows[case], "pivotCacheDefinition1.xml")


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_new_item_is_appended_to_the_shared_items(platform):
    rows = _case(platform, "item flag")
    cache = _part(rows, "pivotCacheDefinition1.xml")
    assert re.search(
        r'<sharedItems count="4"><s v="East"/><s v="West"/><s v="North"/><s v="South"/>', cache
    )
    assert '<location ref="A3:B8"' in _part(rows, "pivotTable1.xml")


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_cache_without_its_data_stays_so(platform):
    rows = _case(platform, "no records flag")
    assert 'saveData="0"' in _part(rows, "pivotCacheDefinition1.xml")
    assert _part(rows, "pivotCacheRecords1.xml") == "absent"


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", QUITS)
def test_excel_quits_on_a_flagged_pivot_without_its_fields_items(platform, case):
    rows = _case(platform, case)
    if platform == "windows":
        step = next(r for r in rows if r[0] == "step" and r[1] == "0")
        assert "The RPC server is unavailable" in step[2]
    else:
        assert rows[0][0] == "refused"


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_bare_pivot_without_the_flag_opens_empty(platform):
    rows = _case(platform, "bare")
    assert _open(rows, "saved") == "True"
    assert all(r[2] == "absent" for r in rows if r[0] == "cell")


@pytest.mark.parametrize("case", [*MAIN, "no lines flag", "bare"])
def test_mac_and_windows_agree(case):
    """Row by row: the cells while open, the saved flag and the copy's cells."""

    def kept(rows: list[list[str]]) -> list[list[str]]:
        return [r for r in rows if r[0] in ("open", "cell")]

    assert kept(_case("mac", case)) == kept(_case("windows", case))


def _shown(platform: str, case: str) -> list[list[str]]:
    folder = WINDOWS if platform == "windows" else CAPTURES
    lines = (folder / f"pivot_shown_{case.replace(' ', '_')}.tsv").read_text(encoding="utf-8")
    return [x.split("\t") for x in lines.splitlines()[1:] if not x.startswith("#")]


def test_a_flagged_pivot_refreshes_without_a_word():
    """Opened as a double-click opens it (Mac) or with alerts on (Windows): no box, no sheet."""
    mac = _shown("mac", "stale flag")
    assert [r[1:] for r in mac if r[1] == "window"] == [
        ["window", "xlio_pivot_shown0", "AXStandardWindow"]
    ]
    assert ["stale flag", "open", "East", "1090.0", ""] in mac
    assert ["stale flag", "open", "false"] in mac  # the saved flag: changed
    windows = _shown("windows", "stale flag")
    assert ["status", "job", "ok"] in windows
    assert not [r for r in windows if r[0] == "job" and r[1] in ("dialogs", "windows")]


def test_a_pivot_excel_cannot_refresh_never_opens():
    """Windows: Excel stops while opening; the Mac: the case's workbook is never shown."""
    windows = _shown("windows", "bare flag")
    assert "The RPC server is unavailable" in next(r[2] for r in windows if r[0] == "step")
    for case in ("no items flag", "bare flag"):
        rows = _shown("mac", case)
        assert not [r for r in rows if r[1] == "window"]
        assert [case, "open", "true"] in rows  # Excel's own new workbook, unchanged
        assert not [r for r in rows if r[1] == "open" and "".join(r[2:]) not in ("", "true")]
