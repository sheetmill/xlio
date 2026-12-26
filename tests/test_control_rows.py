"""A form control's place in a sheet, and what Excel does with one that lost its rows.

The captures ``control_rows``, on both platforms: ``tests/files/excel/controls.xlsx`` as it is, and
as xlio 0.9.0 to 0.12.0 saved it with rows below its cells shown (``capture/control_rows.py``); and
``control_rows_repair``, on both: what Excel offers for the damaged files, and leaves of them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

import xlio.edit

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.control_rows import CASES, SHEET, SOURCE, damaged, places

CAPTURES = Path(__file__).parent / "captures"


def rows(name: str) -> list[list[str]]:
    lines = (CAPTURES / name).read_text(encoding="utf-8").split("\n")
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


def tags(data: bytes) -> tuple[int, int]:
    """The rows and the columns the sheet's anchors name."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read(SHEET)
    return sheet.count(b"<xdr:row>"), sheet.count(b"<xdr:col>")


@pytest.mark.parametrize("change", ["show", "reset"])
@pytest.mark.parametrize(("first", "last"), [(6, 6), (6, 25)])
def test_rows_below_the_cells_leave_the_controls_where_they_are(change, first, last):
    out = io.BytesIO()
    with xlio.edit.open(SOURCE) as package:
        sheet = package.sheet(package.sheet_names[0])
        if change == "show":
            sheet.set_rows(first, last, xlio.edit.RowChange(hidden=False))
        else:
            sheet.reset_rows(first, last)
        package.save_to(out)
    assert places(out.getvalue()) == places(SOURCE.read_bytes())
    assert tags(out.getvalue()) == (20, 20)


@pytest.mark.parametrize("case", CASES)
def test_a_damaged_sheet_names_fewer_rows_than_columns(case):
    assert tags(damaged(SOURCE.read_bytes(), CASES[case])) == (20 - CASES[case], 20)


@pytest.mark.parametrize("name", ["control_rows.tsv", "windows/control_rows.tsv"])
@pytest.mark.parametrize("case", CASES)
def test_check_refuses_what_excel_refuses(name, case):
    opened = {r[0]: r[3] for r in rows(name) if r[1] == "opened"}
    data = io.BytesIO(damaged(SOURCE.read_bytes(), CASES[case]))
    if opened[case] == "yes":
        xlio.check(data)
    else:
        with pytest.raises(xlio.PackageError, match="form control 'Button 1' names no row"):
            xlio.check(data)


@pytest.mark.parametrize("name", ["control_rows.tsv", "windows/control_rows.tsv"])
def test_excel_opens_the_whole_file_alone(name):
    opened = {r[0]: r[3] for r in rows(name) if r[1] == "opened"}
    assert opened["whole"] == "yes"
    assert opened["one"].startswith("refused")
    assert opened["all"].startswith("refused")
    kept = [r[1:] for r in rows(name) if r[0] == "whole" and r[1] not in ("opened", "shape")]
    assert kept == places(SOURCE.read_bytes())


def test_excel_s_repair_empties_the_sheet():
    found = rows("control_rows_repair.tsv")
    for case in ("one", "all"):
        held = [r[1:] for r in found if r[0] == case]
        asked, told = (r for r in held if r[0] == "box")
        assert asked[1] == "Yes|No"
        assert "Do you want us to try to recover as much as we can?" in asked[2]
        assert "by repairing or removing the unreadable content" in told[2]
        assert ["opened", "", "yes"] in held
        assert ["cells", "", "none"] in held
        assert ["parts", "controls", "0"] in held
        assert not [r for r in held if r[0] in ("sheet", "drawing", "vml", "shape")]


def test_the_repair_in_windows_replaces_the_sheet():
    held = [r[1:] for r in rows("windows/control_rows_repair.tsv")]
    boxes = " ".join(r[2] for r in held if r[0] == "box")
    assert "by repairing or removing the unreadable content" in boxes
    assert "Replaced Part: /xl/worksheets/sheet1.xml part with XML error." in boxes
    assert held[-3:] == [["opened", "", "yes"], ["cells", "", "none"], ["parts", "controls", "0"]]


def test_a_lost_row_s_number_is_still_in_the_sheet():
    """The tag put back around it gives every control's place again."""
    whole = SOURCE.read_bytes()
    with zipfile.ZipFile(io.BytesIO(damaged(whole, 20))) as z:
        sheet = z.read(SHEET)
    with zipfile.ZipFile(io.BytesIO(whole)) as z:
        stored = z.read(SHEET)
    mended = re.sub(rb"(</xdr:colOff>)(\d+)(<xdr:rowOff>)", rb"\1<xdr:row>\2</xdr:row>\3", sheet)
    end = b"</sheetData>"
    assert mended.partition(end)[2] == stored.partition(end)[2]
