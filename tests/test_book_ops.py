"""Sheets and names through ``xlio.edit``'s ``Workbook``, against Excel on both platforms.

Capture ``book_ops`` runs each case on its base in Excel for Windows (``windows/book_ops.tsv``,
the job format) and Excel for Mac (``book_ops.tsv``, AppleScript); here the same edit goes
through :attr:`xlio.edit.Package.book` on the same base, and the records must be Excel's, with
the differences ``tests/test_sheets.py`` lists for ``rebook`` and these:

- The window's size and place (``workbookView``) are the machine's: only ``activeTab`` and
  ``firstSheet`` are compared.
- Excel makes an added or moved sheet active; the edits here ask for it.
- An added sheet's defaults are the platform's own, which the caller gives
  (``create_sheet(sheet_format=...)``); the package is opened with the capture's ``platform``.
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


FORMATS = {  # Calibri 11, the bases' Normal font
    "windows": xlio.edit.SheetFormat(default_row_height=15, descent=0.25),
    "mac": xlio.edit.SheetFormat(base_column_width=10, default_row_height=15, descent=0.2),
}


def _add(name: str | None = "Extra", position: int | None = None) -> Edit:
    def edit(p: xlio.edit.Package) -> None:
        made = p.book.create_sheet(name, position=position, sheet_format=FORMATS[p.platform])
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
        with xlio.edit.open(base, platform=platform) as package:
            for edit in edits[:-1]:
                edit(package)
            with pytest.raises(ValueError, match=r"visible sheet|not a name Excel takes"):
                edits[-1](package)
        return
    with xlio.edit.open(base, platform=platform) as package:
        for edit in edits:
            edit(package)
        package.save(out)
    with zipfile.ZipFile(base) as z:
        parts = set(z.namelist())
    excel, ours = compared(rows), compared(records(out.read_bytes(), parts))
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


def _format_of(path: Path, part: str) -> str:
    with zipfile.ZipFile(path) as z:
        found = re.search(r"<sheetFormatPr\b[^>]*/>", z.read(part).decode())
    assert found is not None
    return found[0]


def test_without_a_format_a_sheet_copies_one_whose_height_is_not_set_by_hand(tmp_path):
    base, out = tmp_path / "wide.xlsx", tmp_path / "out.xlsx"
    BUILT["wide"](base)  # One: rows 24 high, set by hand; Two: the default
    with xlio.edit.open(base) as package:
        part = package.book.create_sheet("New").part
        package.save(out)
    assert _format_of(base, "xl/worksheets/sheet2.xml") == '<sheetFormatPr defaultRowHeight="15"/>'
    assert _format_of(out, part) == '<sheetFormatPr defaultRowHeight="15"/>'


def test_a_new_sheet_format_needs_its_height_and_writes_only_what_is_given(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        with pytest.raises(ValueError, match="default_row_height"):
            package.book.create_sheet("New", sheet_format=xlio.edit.SheetFormat(descent=0.25))
        assert package.sheet_names == ["One", "Two", "Three"]
        fmt = xlio.edit.SheetFormat(default_row_height=16, custom_height=True, descent=0.3)
        part = package.book.create_sheet("New", sheet_format=fmt).part
        package.save(out)
    assert _format_of(out, part) == (
        '<sheetFormatPr defaultRowHeight="16" customHeight="1" x14ac:dyDescent="0.3"/>'
    )


def test_a_descent_goes_under_the_sheet_s_prefix_or_nowhere(tmp_path):
    import xlsxwriter

    plain, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    wb = xlsxwriter.Workbook(str(plain))  # declares no x14ac
    wb.add_worksheet("Data").write_number(0, 0, 1)
    wb.close()
    change = xlio.edit.SheetFormat(default_row_height=16, descent=0.3)
    with xlio.edit.open(plain) as package:
        package.sheet("Data").set_sheet_format(change)
        package.save(out)
    assert _format_of(out, "xl/worksheets/sheet1.xml") == '<sheetFormatPr defaultRowHeight="16"/>'
    with xlio.edit.open(BASE) as package:
        package.sheet("One").set_sheet_format(change)
        package.save(out)
    assert 'x14ac:dyDescent="0.3"' in _format_of(out, "xl/worksheets/sheet1.xml")


def test_platform_is_windows_mac_or_so_named():
    class Named:
        name = "mac"

    with xlio.edit.open(BASE) as package:
        assert package.platform == "windows"
    with xlio.edit.open(BASE, platform=Named()) as package:
        assert package.platform == "mac"
    with pytest.raises(ValueError, match="platform"), xlio.edit.open(BASE, platform="linux"):
        pass


def test_a_name_s_comment_is_written_after_its_name(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        package.book.set_name("Total", "Two!$A$1:$A$3", comment='Sum of "two"\nlines')
        package.book.set_name("Local", "Two!$A$2", sheet="Two", comment="here")
        package.book.set_name("Rate", "One!$B$1")  # no comment given: none written
        package.save(out)
    with zipfile.ZipFile(out) as z:
        book = z.read("xl/workbook.xml").decode()
    assert ('<definedName name="Total" comment="Sum of &quot;two&quot;_x000a_lines">'
            "Two!$A$1:$A$3</definedName>") in book  # fmt: skip
    assert (
        '<definedName name="Local" comment="here" localSheetId="1">Two!$A$2</definedName>' in book
    )
    assert '<definedName name="Rate">One!$B$1</definedName>' in book
    with xlio.edit.open(out) as package:
        package.book.set_name("Total", "Two!$A$1")  # a comment kept when none is given
        package.save(tmp_path / "again.xlsx")
    with zipfile.ZipFile(tmp_path / "again.xlsx") as z:
        assert (
            'comment="Sum of &quot;two&quot;_x000a_lines">Two!$A$1<'
            in z.read("xl/workbook.xml").decode()
        )


NAME_COMMENT = Path(__file__).parent / "captures" / "windows" / "name_comment.tsv"


def _name_comment_cases() -> list[str]:
    from capture.name_comment import WINDOWS_CASES

    return list(WINDOWS_CASES) if NAME_COMMENT.exists() else []


@pytest.mark.parametrize("case", _name_comment_cases())
def test_a_name_s_comment_is_written_as_excel_for_windows_writes_it(case, tmp_path):
    from capture.name_comment import WINDOWS_CASES

    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        for step in WINDOWS_CASES[case]:
            package.book.set_name(str(step["name"]), str(step["refers_to"])[1:],
                                  sheet=step.get("sheet"), comment=step.get("comment"))  # type: ignore[arg-type]  # fmt: skip
        package.save(out)
    excel = {(k, i): x for k, i, x in table(NAME_COMMENT)[case]}
    with zipfile.ZipFile(BASE) as z:
        parts = set(z.namelist())
    ours = {(k, i): x for k, i, x in records(out.read_bytes(), parts)}
    assert ours["workbook", "definedNames"] == excel["workbook", "definedNames"]


def _app_titles(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as z:
        app = z.read("docProps/app.xml").decode()
    titles = re.search(r"<TitlesOfParts>.*?</TitlesOfParts>", app, re.S)
    assert titles is not None
    return re.findall(r"<vt:lpstr>([^<]*)</vt:lpstr>", titles[0])


def test_a_workbook_part_set_by_the_caller_is_followed(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        book = package.read(package.workbook_part).decode()
        book = book.replace('name="Two"', 'name="Second"')  # renamed, as a mover writes it
        book = re.sub(r'<sheet name="Three"[^>]*/>', "", book)  # and Three deleted
        package.set(package.workbook_part, book.encode())
        assert package.sheet_names == ["One", "Second"]
        package.sheet("Second").set(1, 2, 5)
        package.save(out)
    with xlio.open(out) as wb:
        assert [s.name for s in wb.sheets] == ["One", "Second"]
        assert [c.value for c in wb["Second"].cells("B1")] == [5]
    titles = _app_titles(out)
    assert "Second" in titles
    assert "Two" not in titles
    assert "Three" not in titles


def test_setting_the_workbook_part_after_book_changes_is_refused():
    with xlio.edit.open(BASE) as package:
        package.book.set_name("Total", "One!$A$1")
        with pytest.raises(ValueError, match="book"):
            package.set(package.workbook_part, package.read(package.workbook_part))


def test_a_removed_table_leaves_its_sheet_s_table_parts(tmp_path):
    from capture.add_parts import _table

    base, out = tmp_path / "tables.xlsx", tmp_path / "out.xlsx"
    _table(base)  # two tables on Data
    with xlio.edit.open(base) as package:
        part = package.sheet("Data").part
        tables = [t for _, kind, t, _ in package.relationships(part) if kind.endswith("/table")]
        package.remove(tables[0])
        one = package.read(part)
        assert b'<tableParts count="1">' in one
        package.remove(tables[1])
        assert b"tablePart" not in package.read(part)
        package.save(out)
    with xlio.open(out) as wb:
        assert wb["Data"].tables == ()


def test_a_sheet_level_name_s_title_quotes_its_sheet_as_excel_does(tmp_path):
    """Capture ``name_titles`` (both platforms): the titles Excel writes for those names."""
    from capture import name_titles

    base, out = tmp_path / "titles.xlsx", tmp_path / "out.xlsx"
    name_titles.base(base)
    with xlio.edit.open(base) as package:
        package.book.set_name("Added", "Data!$A$1")
        package.save(out)
    ours = {r[2] for r in name_titles.records(out.read_bytes())}
    path = Path(__file__).parent / "captures" / "name_titles.tsv"
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    excel = {r[3] for r in rows if r[:2] == ["saved", "title"]}
    assert ours == excel | {"Added"}
