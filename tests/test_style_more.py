"""The rest of the Format Cells changes, as Excel writes them (capture ``style_more``).

Each captured case changes B2 of ``tests/files/excel/style_base.xlsx`` in Excel for Mac and saves
it; here the same change goes through ``xlio.edit.Change`` on the same file, and the records must
match Excel's: every record of ``styles.xml``, each list's ``count`` and the cells' ``s``. Excel
for Mac refused the rotation cases through AppleScript; the Windows capture holds them, the Mac's
other cases (changing the same records) and palette and automatic colors, each checked the same
way.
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
# The Windows cases: Excel's rotation in degrees (-90 to 90) is the file's 0 to 90 up and 91 to
# 180 down; a palette index n (ColorIndex) is the file's n + 7; theme color 5 (accent 1) is 4.
WINDOWS_CHANGES: dict[str, Change] = {
    "vertical top": Change(vertical="top"),
    "diagonal up": Change(borders={"diagonal": "thin"}, diagonal_up=True),
    "diagonal both": Change(borders={"diagonal": "thin"}, diagonal_up=True, diagonal_down=True),
    "rotation 0": Change(rotation=0),
    "rotation up": Change(rotation=45),
    "rotation down": Change(rotation=135),
    "rotation 90": Change(rotation=90),
    "rotation -90": Change(rotation=180),
    "rotation 1": Change(rotation=1),
    "rotation -1": Change(rotation=91),
    "rotation 89": Change(rotation=89),
    "rotation -89": Change(rotation=179),
    "vertical text": Change(rotation=255),
    "font name": Change(font_name="Arial"),
    "underline double": Change(underline="double"),
    "underline single": Change(underline="single"),
    "underline single accounting": Change(underline="singleAccounting"),
    "underline double accounting": Change(underline="doubleAccounting"),
    "strike": Change(strike=True),
    "superscript": Change(vert_align="superscript"),
    "subscript": Change(vert_align="subscript"),
    "theme color": Change(color=xlio.Color(theme=4)),
    "theme color tint": Change(color=xlio.Color(theme=4, tint=0.4)),
    "theme color shade": Change(color=xlio.Color(theme=4, tint=-0.25)),
    "font palette": Change(color=xlio.Color(indexed=10)),
    "font automatic": Change(color=xlio.Color(auto=True)),
    "pattern": Change(fill_pattern="gray0625"),
    "pattern colors": Change(fill_pattern="darkDown", fill="FF0000", fill_background="FFFF00"),
    "pattern automatic": Change(fill_pattern="solid", fill=xlio.Color(indexed=65)),
    "pattern color automatic": Change(fill_pattern="darkDown", fill=xlio.Color(auto=True)),
    "fill theme tint": Change(fill=xlio.Color(theme=4, tint=0.6)),
    "fill palette": Change(fill=xlio.Color(indexed=13)),
    "pattern color palette": Change(fill_pattern="darkDown", fill=xlio.Color(indexed=10)),
    "fill automatic": Change(fill=xlio.Color(auto=True)),
    "pattern background automatic": Change(
        fill_pattern="darkDown", fill="FF0000", fill_background=xlio.Color(auto=True)
    ),
    "border color": Change(borders={"bottom": ("thin", "FF0000")}),
    "border theme color": Change(borders={"bottom": ("thin", xlio.Color(theme=4, tint=-0.25))}),
    "border palette": Change(borders={"bottom": ("thin", xlio.Color(indexed=10))}),
    "border automatic": Change(borders={"bottom": ("thin", xlio.Color(auto=True))}),
    "shrink": Change(shrink=True),
    "indent": Change(indent=2),
    "hidden": Change(hidden=True),
}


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


@pytest.mark.parametrize("case", list(WINDOWS_CHANGES))
def test_each_change_writes_what_excel_for_windows_writes(case, tmp_path):
    out = tmp_path / "out.xlsx"
    assert restyle(BASE, out, {"Data": {(2, 2): WINDOWS_CHANGES[case]}}) == 1
    assert records(out.read_bytes()) == read(WINDOWS)[case]


def test_excel_for_windows_changes_what_excel_for_mac_changes():
    def changes(rows: list[list[str]], base: list[list[str]]) -> dict[tuple[str, str], str]:
        was = {(k, i): x for k, i, x in base}
        return {(k, i): x for k, i, x in rows if was.get((k, i)) != x}

    windows, mac = read(WINDOWS), read(CAPTURE)
    assert set(windows) == set(WINDOWS_CASES) == set(WINDOWS_CHANGES) | {"base"}
    assert windows["base"] == mac["base"]
    for case in (set(windows) & set(mac)) - REFUSED - {"base"}:
        assert changes(windows[case], windows["base"]) == changes(mac[case], mac["base"]), case
