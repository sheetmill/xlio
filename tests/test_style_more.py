"""The rest of the Format Cells changes, as Excel writes them (capture ``style_more``).

Each captured case changes B2 of ``tests/files/excel/style_base.xlsx`` in Excel for Mac and saves
it; here the same change goes through ``xlio.edit.Change`` on the same file, and the records must
match Excel's: every record of ``styles.xml``, each list's ``count`` and the cells' ``s``. Excel
refused the rotation cases through AppleScript, so the rotation's form is not captured. The
Windows capture (the cases the job format's ``format`` reaches) changes the same records.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.style_apply import COLUMNS, records
from capture.style_more import CASES, WINDOWS_CASES

import xlio
from xlio._restyle import restyle
from xlio.edit import Change

CAPTURE = Path(__file__).parent / "captures" / "style_more.tsv"
WINDOWS = Path(__file__).parent / "captures" / "windows" / "style_more.tsv"
BASE = Path(__file__).parent / "files" / "excel" / "style_base.xlsx"
CHANGES: dict[str, Change] = {
    "font name": Change(font_name="Arial"),
    "underline double": Change(underline="double"),
    "underline single": Change(underline="single"),
    "strike": Change(strike=True),
    "superscript": Change(vert_align="superscript"),
    "subscript": Change(vert_align="subscript"),
    "theme color": Change(color=xlio.Color(theme=4)),
    "theme color tint": Change(color=xlio.Color(theme=4, tint=0.4)),
    "pattern": Change(fill_pattern="gray0625"),
    "pattern colors": Change(fill_pattern="darkDown", fill="FF0000", fill_background="FFFF00"),
    "diagonal up": Change(borders={"diagonal": "thin"}, diagonal_up=True),
    "diagonal both": Change(borders={"diagonal": "thin"}, diagonal_up=True, diagonal_down=True),
    "border color": Change(borders={"bottom": ("thin", "FF0000")}),
    "vertical top": Change(vertical="top"),
    "shrink": Change(shrink=True),
    "indent": Change(indent=2),
    "hidden": Change(hidden=True),
}
REFUSED = {"rotation up", "rotation down", "vertical text"}  # through AppleScript


def read(path: Path) -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def test_every_case_is_made_or_refused():
    mac = read(CAPTURE)
    assert set(mac) == set(CASES) == set(CHANGES) | REFUSED | {"base"}
    assert {case for case, rows in mac.items() if rows[0][0] == "refused"} == REFUSED


@pytest.mark.parametrize("case", list(CHANGES))
def test_each_change_writes_what_excel_writes(case, tmp_path):
    out = tmp_path / "out.xlsx"
    assert restyle(BASE, out, {"Data": {(2, 2): CHANGES[case]}}) == 1
    assert records(out.read_bytes()) == read(CAPTURE)[case]


def test_excel_for_windows_changes_what_excel_for_mac_changes():
    def changes(rows: list[list[str]], base: list[list[str]]) -> dict[tuple[str, str], str]:
        was = {(k, i): x for k, i, x in base}
        return {(k, i): x for k, i, x in rows if was.get((k, i)) != x}

    windows, mac = read(WINDOWS), read(CAPTURE)
    assert set(windows) <= set(WINDOWS_CASES)
    assert windows["base"] == mac["base"]
    for case in (set(windows) & set(mac)) - REFUSED - {"base"}:
        assert changes(windows[case], windows["base"]) == changes(mac[case], mac["base"]), case
