"""Sheets added, moved, hidden, colored and activated, and names, as Excel writes them.

Capture ``book_apply`` (Excel for Mac) runs each case on ``tests/files/excel/book_base.xlsx``;
here ``xlio._sheets.rebook`` makes the same changes to the same file, and the records must match
Excel's: the workbook view, ``<sheets>`` and ``<definedNames>``, each sheet's ``sheetPr`` and
``sheetViews``, the app properties' lists, and an added sheet's part. The differences expected,
each checked here:

- Excel's save renames worksheet parts by position and renumbers the workbook's relationships
  and content types; ``rebook`` keeps what is written and adds at the end. Parts and ``r:id`` are
  compared through the sheets they belong to, relationships and content types as counts.
- Excel makes an added or moved sheet active; ``rebook`` only on :class:`Activate`, given here.
- An added sheet's part carries no revision id (``xr:uid``) or the namespaces only it uses.
- ``Print_Area`` for the workbook is refused (case ``name Print_Area``).
- A tab color is written as RGB only (case ``tab color index`` not made).
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.book_apply import CASES, COLUMNS, NAMES, records

from tests.test_preserve import raw
from xlio._sheets import (
    Activate,
    AddSheet,
    Change,
    DeleteName,
    MoveSheet,
    SetName,
    SheetState,
    TabColor,
    check_name,
    rebook,
)

CAPTURE = Path(__file__).parent / "captures" / "book_apply.tsv"
BASE = Path(__file__).parent / "files" / "excel" / "book_base.xlsx"
ONE = "One!$A$1"
CHANGES: dict[str, list[Change]] = {
    "add end": [AddSheet(), Activate("Sheet1")],
    "add beginning": [AddSheet(position=0), Activate("Sheet1")],
    "add named": [AddSheet("Extra"), Activate("Extra")],
    "add two": [AddSheet(), AddSheet(), Activate("Sheet2")],
    "add after first": [AddSheet(position=1), Activate("Sheet1")],
    "move last to first": [MoveSheet("Three", 0), Activate("Three")],
    "move first after second": [MoveSheet("One", 1), Activate("One")],
    "hide": [SheetState("Two", "hidden")],
    "very hide": [SheetState("Two", "veryHidden")],
    "hide show": [SheetState("Two", "hidden"), SheetState("Two", "visible")],
    "hide active": [SheetState("One", "hidden")],
    "tab color": [TabColor("Two", "FF0000")],
    "activate second": [Activate("Two")],
    "activate third": [Activate("Three")],
    "name add book": [SetName("Total", "Two!$A$1:$A$3")],
    "name add sheet": [SetName("Here", "One!$B$2", "One")],
    "name add constant": [SetName("Half", "0.5")],
    "name change": [SetName("Rate", "One!$B$1")],
    "name delete": [DeleteName("Rate")],
    "name delete sheet": [DeleteName("Local", "Two")],
    # NAMES holds AppleScript's escaped text (a backslash doubled).
    **{f"name {case}": [SetName(name.replace("\\\\", "\\"), ONE)] for case, name in NAMES.items()
       if case != "Print_Area"},
    "name Print_Area": [SetName("Print_Area", ONE, "One")],
}  # fmt: skip
NOT_MADE = {"tab color index"}  # an indexed color: rebook writes RGB


def captured() -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in CAPTURE.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def _types(xml: str) -> list[str]:
    defaults = sorted(re.findall(r'<Default Extension="([^"]*)"', xml))
    overrides = sorted(re.findall(r'<Override PartName="[^"]*" ContentType="([^"]*)"', xml))
    return defaults + overrides


def normal(rows: list[list[str]]) -> dict[tuple[str, str], object]:
    """The records with part names and relationship ids taken out (see the docstring)."""
    out: dict[tuple[str, str], object] = {}
    parts = {}
    for kind, index, xml in rows:
        if kind == "sheet":
            parts[xml.split(" | ")[0]] = index
    for kind, index, xml in rows:
        if kind == "workbook" and index == "sheets":
            out[kind, index] = re.sub(r' r:id="[^"]*"', "", xml)
        elif kind == "sheet":
            out[kind, index] = xml.split(" | ", 1)[1]
        elif kind == "part":
            if index in parts:  # an added sheet's part, under its sheet's name
                xml = re.sub(r' xr:uid="[^"]*"| xmlns:xr\d?="[^"]*"', "", xml)
                out["new", parts[index]] = xml.replace('mc:Ignorable="x14ac xr xr2 xr3"',
                                                       'mc:Ignorable="x14ac"')  # fmt: skip
        elif kind == "rels":
            out[kind, index] = sorted(re.findall(r'Type="[^"]*/([^"/]*)"', xml))
        elif kind == "types":
            out[kind, index] = _types(xml)
        elif kind == "parts":
            out[kind, index] = len(xml.split())
        else:
            out[kind, index] = xml
    return out


def test_every_case_is_made_or_listed():
    assert set(captured()) == set(CASES)
    # "Sum3" is refused because it reads as a cell (column SUM, row 3), on both platforms.
    assert captured()["name add formula"][0][0] == "refused"
    assert set(CHANGES) | NOT_MADE | {"base", "name add formula"} == set(CASES)


@pytest.mark.parametrize("case", list(CHANGES))
def test_rebook_writes_what_excel_writes(case, tmp_path):
    rows = captured()[case]
    out = tmp_path / "out.xlsx"
    if rows[0][0] == "refused":
        with pytest.raises(ValueError, match="not a name Excel takes"):
            rebook(BASE, out, CHANGES[case])
        return
    rebook(BASE, out, CHANGES[case], platform="mac")  # the capture is Excel for Mac's
    with zipfile.ZipFile(BASE) as z:
        base = set(z.namelist())
    excel = normal(rows)
    ours = normal(records(out.read_bytes(), base))
    if case == "add beginning" or case == "add after first":
        # Excel renamed the parts by position: its record of a part the base lacks is an old
        # sheet's, and the added sheet's part is not recorded.
        ours = {k: v for k, v in ours.items() if k[0] != "new"}
        excel = {k: v for k, v in excel.items() if k[0] != "new"}
    assert ours == excel


def test_print_area_for_the_workbook_is_refused(tmp_path):
    with pytest.raises(ValueError, match="sheet's name"):
        rebook(BASE, tmp_path / "out.xlsx", [SetName("Print_Area", ONE)])


def test_parts_not_touched_are_stored_as_they_were(tmp_path):
    out = tmp_path / "out.xlsx"
    rebook(BASE, out, [SetName("Total", "Two!$A$1:$A$3"), TabColor("Two", "00FF00")])
    with zipfile.ZipFile(BASE) as a, zipfile.ZipFile(out) as b:
        after = {i.filename: i for i in b.infolist()}
        changed = {"xl/workbook.xml", "docProps/app.xml", "xl/worksheets/sheet2.xml"}
        for info in a.infolist():
            if info.filename not in changed:
                assert raw(BASE, info) == raw(out, after[info.filename]), info.filename
        sheet = b.read("xl/worksheets/sheet2.xml")
        colored = b'<sheetPr><tabColor rgb="FF00FF00"/></sheetPr><dimension'
        assert sheet == a.read("xl/worksheets/sheet2.xml").replace(b"<dimension", colored, 1)


def test_an_added_sheet_is_related_and_typed(tmp_path):
    out = tmp_path / "out.xlsx"
    rebook(BASE, out, [AddSheet("New", position=0)])
    import xlio

    with xlio.open(out) as wb:
        assert [s.name for s in wb.sheets] == ["New", "One", "Two", "Three"]
        assert list(wb["New"].cells()) == []
    with zipfile.ZipFile(out) as z:
        types = z.read("[Content_Types].xml").decode()
        assert (
            '<Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.' in types
        )
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        assert 'Target="worksheets/sheet4.xml"' in rels


@pytest.mark.parametrize(("changes", "message"), [
    ([AddSheet("one")], "holds a sheet"),
    ([AddSheet("a/b")], "sheet name"),
    ([AddSheet("x" * 32)], "sheet name"),
    ([AddSheet("History")], "sheet name"),
    ([SheetState("One", "hidden"), SheetState("Two", "hidden"), SheetState("Three", "hidden")],
     "one visible sheet"),
    ([SheetState("Two", "hidden"), Activate("Two")], "hidden"),
    ([MoveSheet("One", 3)], "position"),
    ([TabColor("One", "red")], "color"),
])  # fmt: skip
def test_refused(changes, message, tmp_path):
    with pytest.raises(ValueError, match=message):
        rebook(BASE, tmp_path / "out.xlsx", changes)


@pytest.mark.parametrize("changes", [[DeleteName("Nothing")], [TabColor("Four", "FF0000")]])
def test_what_the_workbook_lacks(changes, tmp_path):
    with pytest.raises(KeyError, match="no "):
        rebook(BASE, tmp_path / "out.xlsx", changes)


@pytest.mark.parametrize("name", ["a!b", "a@b", "FALSE", "R1C", "XFD1048576"])
def test_names_not_captured_are_refused(name):
    with pytest.raises(ValueError, match="not a name Excel takes"):
        check_name(name)


@pytest.mark.parametrize("name", ["A1048577", "XFE1", "Rate2", "été", "x?"])
def test_names_excel_takes(name):
    check_name(name)


def test_an_existing_name_moves_with_its_sheet_and_the_view_follows(tmp_path):
    out = tmp_path / "out.xlsx"
    rebook(BASE, out, [Activate("Three"), MoveSheet("One", 2)])
    with zipfile.ZipFile(out) as z:
        book = z.read("xl/workbook.xml").decode()
    assert 'activeTab="1"' in book  # Three, now second
    assert '<definedName name="Local" localSheetId="1">Three!$A$2</definedName>' in book
    assert '<definedName name="Local" localSheetId="0">Two!$A$1</definedName>' in book


WINDOWS = Path(__file__).parent / "captures" / "windows" / "book_apply.tsv"


def test_excel_for_windows_activates_as_excel_for_mac():
    """The cases the job format can make (``view``): the same records but the window's place."""
    from capture.book_apply import WINDOWS_CASES

    lines = [line.split("\t") for line in WINDOWS.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    windows: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        windows.setdefault(row[0], []).append(row[1:])
    assert set(windows) == set(WINDOWS_CASES)
    window = re.compile(r' (?:xWindow|yWindow|windowWidth|windowHeight)="[^"]*"')
    for case, rows in windows.items():
        ours = [[k, i, window.sub("", x)] for k, i, x in rows]
        excel = [[k, i, window.sub("", x)] for k, i, x in captured()[case]]
        assert ours == excel, case
