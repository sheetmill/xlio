"""Sheets and names through ``xlio.edit``'s ``Workbook``, against Excel on both platforms.

Capture ``book_ops`` runs each case on its base in Excel for Windows (``windows/book_ops.tsv``,
the job format) and Excel for Mac (``book_ops.tsv``, AppleScript); here the same edit goes
through :attr:`xlio.edit.Package.book` on the same base, and the records must be Excel's, with
the differences ``tests/test_sheets.py`` lists for ``rebook`` and these:

- The window's size and place (``workbookView``) are the machine's: only ``activeTab`` and
  ``firstSheet`` are compared. Excel for Windows also scrolls the tabs to the first visible
  sheet when the first is hidden (``firstSheet``, case ``hide active``); xlio does not.
- Excel makes an added or moved sheet active; the edits here ask for it.
- An added sheet's ``sheetFormatPr`` is the platform's own default (Windows: no
  ``baseColWidth``, descent 0.25; Mac: ``baseColWidth="10"``, descent 0.2); xlio takes the
  file's (:meth:`xlio.edit.Workbook.create_sheet`): its default height is compared.
"""

from __future__ import annotations

import re
import shutil
import zipfile
from collections.abc import Callable
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.book_apply import COLUMNS, NAMES, records
from capture.book_ops import BASE, BUILT, PAIRS

import xlio.edit
from tests.test_sheets import normal

HERE = Path(__file__).parent / "captures"
WINDOWS = HERE / "windows" / "book_ops.tsv"
MAC = HERE / "book_ops.tsv"
Edit = Callable[["xlio.edit.Package"], None]


def table(path: Path) -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    out: dict[str, list[list[str]]] = {}
    for row in lines[lines.index(COLUMNS) + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def _add(name: str | None = "Extra", position: int | None = None) -> Edit:
    def edit(p: xlio.edit.Package) -> None:
        made = p.book.create_sheet(name, position=position)
        p.book.set_active_sheet(made.name)

    return edit


def _move(name: str, position: int) -> Edit:
    def edit(p: xlio.edit.Package) -> None:
        p.book.move_sheet(name, position)
        p.book.set_active_sheet(name)

    return edit


def _state(name: str, state: xlio.SheetState) -> Edit:
    return lambda p: p.book.set_sheet_state(name, state)


def _active(name: str) -> Edit:
    return lambda p: p.book.set_active_sheet(name)


def _select(*names: str) -> Edit:
    return lambda p: p.book.select_sheets(list(names))


def _tab(name: str, color: str | xlio.Color | None) -> Edit:
    return lambda p: p.sheet(name).set_tab_color(color)


def _name(name: str, formula: str | None, sheet: str | None = None) -> Edit:
    if formula is None:
        return lambda p: p.book.remove_name(name, sheet=sheet)
    return lambda p: p.book.set_name(name, formula, sheet=sheet)


EDITS: dict[str, list[Edit]] = {
    "base": [],
    "add end": [_add(position=3)],
    "add first": [_add(position=0)],
    "add after first": [_add(position=1)],
    "add unplaced": [_add()],
    "add after active": [_active("Two"), _add(position=2)],
    "add unplaced active second": [_active("Two"), _add()],
    "add two": [_add(position=3), _add("Extra2", position=4)],
    "wide add end": [_add(position=2)],
    "gaps add end": [_add(None, position=2)],
    "move last to first": [_move("Three", 0)],
    "move first after second": [_move("One", 1)],
    "move active": [_active("Two"), _move("Two", 2)],
    "move other past active": [_active("Two"), _move("One", 2)],
    "hide": [_state("Two", "hidden")],
    "very hide": [_state("Two", "veryHidden")],
    "hide show": [_state("Two", "hidden"), _state("Two", "visible")],
    "hide active": [_state("One", "hidden")],
    "hide last visible": [_state("Two", "hidden"), _state("Three", "hidden"),
                          _state("One", "hidden")],
    "hide selected": [_select("One", "Two"), _state("Two", "hidden")],
    "name on hidden sheet": [_state("Two", "hidden"), _name("There", "Two!$B$1", "Two")],
    "tab color": [_tab("Two", "FF0000")],
    "tab color none": [_tab("Two", "FF0000"), _tab("Two", None)],
    "tab color active": [_tab("One", "FF0000")],
    "tab color theme": [_tab("Two", xlio.Color(theme=4, tint=0.4))],
    "select one two": [_select("One", "Two")],
    "select two three": [_select("Two", "Three")],
    "select three two": [_select("Three", "Two")],
    "select then view": [_select("One", "Two"), _active("Three")],
    "name add book": [_name("Total", "Two!$A$1:$A$3")],
    "name add sheet": [_name("Here", "One!$B$2", "One")],
    "name add constant": [_name("Half", "0.5")],
    "name add formula": [_name("Sum3", "SUM(One!$A$1:$A$3)")],
    "name change": [_name("Rate", "One!$B$1")],
    "name change case": [_name("RATE", "One!$B$1")],
    "name delete": [_name("Rate", None)],
    "name delete sheet": [_name("Local", None, "Two")],
}  # fmt: skip
REFUSED_BY_DESIGN = {"name Print_Area"}  # the workbook's print area: asked for its sheet


def _names(platform: str) -> dict[str, list[Edit]]:
    out = {}
    for case, name in NAMES.items():
        if f"name {case}" in REFUSED_BY_DESIGN:
            continue
        # The job carries the text as written; AppleScript's string doubles a backslash.
        text = name if platform == "windows" else name.replace("\\\\", "\\")
        out[f"name {case}"] = [_name(text, "One!$A$1")]
    return out


def _view(xml: str) -> dict[str, str]:
    return dict(re.findall(r'\b(activeTab|firstSheet)="(\d+)"', xml))


def compared(rows: list[list[str]]) -> dict[tuple[str, str], object]:
    out = normal(rows)
    out["workbook", "bookViews"] = _view(str(out["workbook", "bookViews"]))
    for key, xml in out.items():
        if key[0] == "new":
            height = re.search(r'<sheetFormatPr\b[^>]*?(defaultRowHeight="[^"]*")', str(xml))
            out[key] = re.sub(r"<sheetFormatPr\b[^>]*/>", height[1] if height else "", str(xml))
    return out


def _base(case: str, tmp_path: Path) -> Path:
    kind = case.split()[0]
    if kind in BUILT:
        path = tmp_path / f"{kind}.xlsx"
        BUILT[kind](path)
        return path
    path = tmp_path / "base.xlsx"
    shutil.copy(BASE, path)
    return path


PLATFORMS = {"windows": WINDOWS, "mac": MAC}
CASES = [(platform, case) for platform, path in PLATFORMS.items() if path.exists()
         for case in table(path) if case not in REFUSED_BY_DESIGN]  # fmt: skip


def test_every_case_is_made():
    for platform, path in PLATFORMS.items():
        made = set(EDITS) | set(_names(platform)) | REFUSED_BY_DESIGN
        assert set(table(path)) <= made, platform
    assert {c for c, (w, m) in PAIRS.items()} == set(EDITS) | {f"name {c}" for c in NAMES}


@pytest.mark.parametrize(("platform", "case"), CASES)
def test_the_workbook_writes_what_excel_writes(platform, case, tmp_path):
    rows = table(PLATFORMS[platform])[case]
    edits = {**EDITS, **_names(platform)}[case]
    base = _base(case, tmp_path)
    out = tmp_path / "out.xlsx"
    if rows[0][0] == "refused":
        with xlio.edit.open(base) as package:
            for edit in edits[:-1]:
                edit(package)
            with pytest.raises(ValueError, match=r"visible sheet|not a name Excel takes"):
                edits[-1](package)
        return
    with xlio.edit.open(base) as package:
        for edit in edits:
            edit(package)
        package.save(out)
    with zipfile.ZipFile(base) as z:
        parts = set(z.namelist())
    excel, ours = compared(rows), compared(records(out.read_bytes(), parts))
    if case == "hide active" and platform == "windows":
        excel["workbook", "bookViews"] = {"activeTab": "1"}  # firstSheet: see the docstring
    if {k for k in excel if k[0] == "new"} != {k for k in ours if k[0] == "new"}:
        # Excel renamed the parts by position: its record of a part the base lacks is an old
        # sheet's, and the added sheet's part is not recorded.
        ours = {k: v for k, v in ours.items() if k[0] != "new"}
        excel = {k: v for k, v in excel.items() if k[0] != "new"}
    assert ours == excel


def test_a_sheet_made_in_the_edit_takes_cells_and_layout(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        sheet = package.book.create_sheet("New", position=1)
        assert package.sheet_names == ["One", "New", "Two", "Three"]
        sheet.set(1, 1, "hello")
        sheet.set(2, 2, 42)
        sheet.set_columns(2, 2, xlio.edit.ColumnChange(width=20))
        sheet.merge(4, 1, 4, 2)
        package.sheet("One").set(1, 2, 7)
        with package.workbook() as wb:
            assert [s.name for s in wb.sheets] == ["One", "New", "Two", "Three"]
            assert [c.value for c in wb["New"].cells("A1")] == ["hello"]
        package.save(out)
    with xlio.open(out) as wb:
        new = wb["New"]
        assert [s.name for s in wb.sheets] == ["One", "New", "Two", "Three"]
        assert [(c.row, c.column, c.value) for c in new.cells() if c.value is not None] == [
            (1, 1, "hello"),
            (2, 2, 42),
        ]
        assert [c.value for c in wb["One"].cells("B1")] == [7]
        assert new.merges == ("A4:B4",)
        assert new.columns[0].width == 20


def test_positions_count_as_the_reader_does(tmp_path):
    with xlio.edit.open(BASE) as package:
        package.book.move_sheet("One", 2)
        assert package.sheet_names == ["Two", "Three", "One"]
        package.book.create_sheet("End", position=3)
        package.book.create_sheet()  # before the active sheet, One
        assert package.sheet_names == ["Two", "Three", "Sheet1", "One", "End"]
        with package.workbook() as wb:
            assert [s.index for s in wb.sheets if s.name == "One"] == [3]


@pytest.mark.parametrize(("edit", "error"), [
    (lambda p: p.book.create_sheet("two"), ValueError),
    (lambda p: p.book.create_sheet("New", position=4), ValueError),
    (lambda p: p.book.move_sheet("Four", 0), KeyError),
    (lambda p: p.book.set_sheet_state("Two", "gone"), ValueError),
    (lambda p: p.book.select_sheets("One"), ValueError),
    (lambda p: p.book.select_sheets(["One", "One"]), ValueError),
    (lambda p: p.book.set_name("Total", "=One!$A$1"), ValueError),
    (lambda p: p.book.set_name("R1C1", "One!$A$1"), ValueError),
    (lambda p: p.book.remove_name("Nothing"), KeyError),
    (lambda p: p.sheet("One").set_tab_color("red"), ValueError),
])  # fmt: skip
def test_a_refused_edit_raises_at_once_and_changes_nothing(edit, error, tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        with pytest.raises(error):
            edit(package)
        package.save(out)
    with zipfile.ZipFile(BASE) as a, zipfile.ZipFile(out) as b:
        for name in ("xl/workbook.xml", "docProps/app.xml", "xl/worksheets/sheet1.xml"):
            assert a.read(name) == b.read(name), name
        assert len(a.namelist()) == len(b.namelist())
