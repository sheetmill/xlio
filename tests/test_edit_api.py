"""``xlio.edit``: a workbook's package, its cells and cell formats changed, read back and saved.

What each change writes was accepted against Excel's saved copies where a capture covers it
(``tests/test_restyle.py``, ``tests/test_strings_write.py``); here the public layer is checked:
what it writes reads back through ``xlio.open`` as given, and what it does not change is stored
as it was.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest

import xlio
import xlio.edit
from tests.test_preserve import raw
from xlio.edit import Change

EXCEL = Path(__file__).parent / "files" / "excel"
STRINGS = EXCEL / "string_base.xlsx"
STYLES = EXCEL / "style_base.xlsx"


def cells(path: Path | io.BytesIO, sheet: str = "Data") -> dict[tuple[int, int], xlio.Cell]:
    with xlio.open(path) as wb:
        return {(c.row, c.column): c for c in wb[sheet].cells()}


def test_a_package_saved_without_changes_stores_every_part_as_it_was(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(STRINGS) as package:
        package.save(out)
    with zipfile.ZipFile(STRINGS) as a, zipfile.ZipFile(out) as b:
        assert a.namelist() == b.namelist()
        for x, y in zip(a.infolist(), b.infolist(), strict=True):
            assert raw(STRINGS, x) == raw(out, y), x.filename


def test_cells_written_through_a_sheet(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(STRINGS) as package:
        assert package.sheet_names == ["Data"]
        sheet = package.sheet("Data")
        sheet.set(1, 2, "hello")
        sheet.set(2, 2, 3.5)
        sheet.set(3, 2, True)
        sheet.set(4, 2, xlio.ErrorCode("#N/A"))
        sheet.set_formula(5, 2, "B2*2", value=7.0, recalculate=True)
        sheet.set(1, 1, "alpha")  # the part holds it: reused
        package.save(out)
    got = cells(out)
    assert (got[1, 2].type, got[1, 2].value) == ("s", "hello")
    assert got[2, 2].value == 3.5
    assert got[3, 2].value is True
    assert got[4, 2].value == xlio.ErrorCode("#N/A")
    assert (got[5, 2].formula.text, got[5, 2].value) == ("B2*2", 7.0)
    assert got[5, 2].formula.attributes.get("ca") == "1"
    with zipfile.ZipFile(out) as z:
        sst = z.read("xl/sharedStrings.xml")
    assert b'count="6" uniqueCount="5"' in sst
    assert sst.endswith(b"<si><t>hello</t></si></sst>")


def test_a_format_given_with_a_value_or_apart_from_it(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(STYLES) as package:
        bold = package.styles.cell_format(0, Change(bold=True))
        sheet = package.sheet("Data")
        sheet.set_style(2, 2, bold)
        sheet.set(2, 2, 99)  # the format set apart stays with the value
        sheet.set(3, 3, "x", style=bold)
        sheet.set_style(9, 9, bold)  # a cell the sheet lacks is added, empty
        sheet.clear(1, 1)  # its format kept
        package.save(out)
    got = cells(out)
    assert (got[2, 2].value, got[2, 2].style) == (99.0, bold)
    assert (got[3, 3].value, got[3, 3].style) == ("x", bold)
    assert (got[9, 9].value, got[9, 9].style) == (None, bold)
    assert (got[1, 1].value, got[1, 1].style) == (None, 1)


def test_cached_results_of_formula_cells(tmp_path):
    src, out = tmp_path / "src.xlsx", tmp_path / "out.xlsx"
    with xlio.edit.open(STRINGS) as package:
        package.sheet("Data").set_formula(1, 3, "A5+1", value=2.0)
        package.save(src)
    with xlio.edit.open(src) as package:
        package.sheet("Data").set_cached(1, 3, 42.0)
        package.save(out)
    assert cells(out)[1, 3].value == 42.0


def test_the_edited_state_reads_back_and_stays_pending(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(STRINGS) as package:
        package.sheet("Data").set(1, 2, "first")
        with package.workbook() as wb:
            assert [c.value for c in wb["Data"].cells() if (c.row, c.column) == (1, 2)] == ["first"]
        package.sheet("Data").set(2, 2, "second")
        package.save(out)
    got = cells(out)
    assert (got[1, 2].value, got[2, 2].value) == ("first", "second")
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/sharedStrings.xml").count(b"<si>") == 6  # once each


def test_parts_changed_and_the_package_handed_on_as_bytes(tmp_path):
    custom = "http://example.com/relationships/note"
    with xlio.edit.open(STRINGS) as package:
        name = package.free_name("xl/notes{}.xml")
        package.add(name, b"<note/>", "application/xml")
        rid = package.relate(package.workbook_part, name, custom)
        assert package.exists(name)
        assert package.read(name) == b"<note/>"
        assert (rid, custom, name, False) in package.relationships(package.workbook_part)
        package.sheet("Data").set(1, 2, "with parts")
        buffer = io.BytesIO()
        package.save_to(buffer)
    with zipfile.ZipFile(buffer) as z:
        assert z.read("xl/notes1.xml") == b"<note/>"
        assert b'PartName="/xl/notes1.xml"' in z.read("[Content_Types].xml")
    buffer.seek(0)
    assert cells(buffer)[1, 2].value == "with parts"


def test_a_package_from_a_stream_needs_a_target():
    stream = io.BytesIO(STRINGS.read_bytes())
    with xlio.edit.open(stream) as package, pytest.raises(ValueError, match="target"):
        package.save()


def test_saving_in_place(tmp_path):
    path = tmp_path / "book.xlsx"
    path.write_bytes(STRINGS.read_bytes())
    with xlio.edit.open(path) as package:
        package.sheet("Data").set(1, 2, "in place")
        package.save()
    assert cells(path)[1, 2].value == "in place"


# Formats Excel's dialog makes: each change read back through xlio's own reader ----------------


def formatted(tmp_path: Path, change: Change) -> xlio.CellFormat:
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(STYLES) as package:
        package.sheet("Data").set_style(2, 2, package.styles.cell_format(0, change))
        package.save(out)
    with xlio.open(out) as wb:
        style = next(c.style for c in wb["Data"].cells() if (c.row, c.column) == (2, 2))
        return wb.styles.cell_formats[style]


def test_font_changes(tmp_path):
    font = formatted(tmp_path, Change(font_name="Arial", size=12.5, underline="double",
                                      strike=True, vert_align="superscript",
                                      color=xlio.Color(theme=4, tint=-0.25))).font  # fmt: skip
    assert font is not None
    assert (font.name, font.size, font.underline, font.strike) == ("Arial", 12.5, "double", True)
    assert font.vert_align == "superscript"
    assert font.color is not None
    assert (font.color.theme, font.color.tint) == (4, -8191 / 32767)  # cut as Excel cuts it


def test_fill_changes(tmp_path):
    fill = formatted(tmp_path, Change(fill_pattern="gray125", fill="#00FF00",
                                      fill_background="0000FF")).fill  # fmt: skip
    assert isinstance(fill, xlio.PatternFill)
    assert fill.pattern == "gray125"
    assert fill.foreground is not None
    assert fill.foreground.rgb == "FF00FF00"
    assert fill.background is not None
    assert fill.background.rgb == "FF0000FF"


def test_border_changes(tmp_path):
    border = formatted(tmp_path, Change(borders={"left": ("thick", "FF0000"), "diagonal": "thin"},
                                        diagonal_up=True)).border  # fmt: skip
    assert border is not None
    assert border.left is not None
    assert border.diagonal is not None
    assert border.left.style == "thick"
    assert border.left.color.rgb == "FFFF0000"
    assert (border.diagonal.style, border.diagonal_up, border.diagonal_down) == (
        "thin",
        True,
        False,
    )


def test_alignment_and_protection_changes(tmp_path):
    cell_format = formatted(tmp_path, Change(horizontal="left", indent=2, rotation=45, shrink=True,
                                             locked=False, hidden=True))  # fmt: skip
    alignment, protection = cell_format.alignment, cell_format.protection
    assert alignment is not None
    assert protection is not None
    assert (alignment.horizontal, alignment.indent, alignment.text_rotation) == ("left", 2, 45)
    assert alignment.shrink_to_fit is True
    assert (protection.locked, protection.hidden) == (False, True)


def test_a_color_that_is_not_one_is_refused():
    with xlio.edit.open(STYLES) as package, pytest.raises(ValueError, match="color"):
        package.styles.cell_format(0, Change(color="red"))


# Values an array formula fills, and shared formulas -------------------------------------------


def test_a_fill_writes_its_range_with_the_cells_set_apart_taking_precedence(tmp_path):
    out = tmp_path / "out.xlsx"
    values = {(1, 2): 1.0, (2, 2): "two", (3, 2): True, (1, 3): None, (2, 3): 5.0, (3, 3): 6.0}
    with xlio.edit.open(STRINGS) as package:
        sheet = package.sheet("Data")
        sheet.set_formula(1, 2, "SEQUENCE(3,2)", value=1.0, array_ref="B1:C3", dynamic=True)
        sheet.set_fill(xlio.ArrayFill(1, 2, 3, 3, lambda r, c: values[r, c]))
        sheet.set(3, 3, 60.0)  # set apart: taken instead of the fill's 6
        sheet.set_fill(xlio.ArrayFill(7, 1, 8, 1, lambda r, c: float(r)))  # rows the sheet lacks
        package.save(out)
    got = cells(out)
    assert (got[1, 2].formula.ref, got[1, 2].value) == ("B1:C3", 1.0)  # the master, not the fill
    assert (got[2, 2].type, got[2, 2].value) == ("str", "two")  # a cached string, as Excel
    assert got[3, 2].value is True
    assert (1, 3) not in got
    assert (got[2, 3].value, got[3, 3].value) == (5.0, 60.0)
    assert (got[7, 1].value, got[8, 1].value) == (7.0, 8.0)
    assert (got[1, 1].value, got[6, 1].value) == ("alpha", "beta")  # the cells around it kept


def test_a_fill_over_cells_the_sheet_holds_replaces_their_values(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(STRINGS) as package:
        package.sheet("Data").set_fill(xlio.ArrayFill(1, 1, 2, 1, lambda r, c: 10.0 * r))
        package.save(out)
    got = cells(out)
    assert (got[1, 1].value, got[2, 1].value) == (10.0, 20.0)
    with zipfile.ZipFile(out) as z:  # alpha's two references are gone
        assert b'count="3"' in z.read("xl/sharedStrings.xml")


SHARED = (
    b'<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f>'
    b'<v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/>'
    b'<v>4</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/>'
    b"<v>6</v></c></row>"
)


def with_shared(tmp_path: Path) -> Path:
    path = tmp_path / "shared.xlsx"
    with zipfile.ZipFile(STRINGS) as src, zipfile.ZipFile(path, "w") as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                start = data.index(b"<sheetData>") + len(b"<sheetData>")
                data = data[:start] + SHARED + data[data.index(b"</sheetData>") :]
            dst.writestr(info, data)
    return path


def test_a_shared_group_written_whole_needs_no_formula_moved(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(with_shared(tmp_path)) as package:
        sheet = package.sheet("Data")
        for row in (1, 2, 3):
            sheet.set_formula(row, 2, f"A{row}*3", value=3.0 * row)
        package.save(out)
    got = cells(out)
    assert [(got[r, 2].formula.text, got[r, 2].formula.kind) for r in (1, 2, 3)] == [
        ("A1*3", "normal"), ("A2*3", "normal"), ("A3*3", "normal"),
    ]  # fmt: skip


def test_a_shared_group_left_without_its_master_is_refused(tmp_path):
    with xlio.edit.open(with_shared(tmp_path)) as package:
        package.sheet("Data").set_formula(1, 2, "A1*3", value=3.0)
        with pytest.raises(xlio.PackageError, match="every cell of the group"):
            package.save(tmp_path / "out.xlsx")


def test_a_shared_dependent_written_alone_keeps_the_group(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(with_shared(tmp_path)) as package:
        package.sheet("Data").set(3, 2, 9.0)  # a dependent replaced: the master stays
        package.save(out)
    got = cells(out)
    assert (got[1, 2].formula.ref, got[2, 2].formula.si, got[3, 2].value) == ("B1:B3", 0, 9.0)


def test_the_date_system_is_read_as_the_edit_has_it():
    book = Path(__file__).parent / "files" / "drawings" / "chart_copy_base.xlsx"
    with xlio.edit.open(book) as package:
        assert package.date1904 is False  # left out: from 1900
        stored = package.read(package.workbook_part)
        for value, counted in ((b"1", True), (b"false", False)):
            said = b'<workbookPr date1904="' + value + b'"'
            given = stored.replace(b"<workbookPr", said, 1)
            assert given != stored
            package.set(package.workbook_part, given)
            assert package.date1904 is counted
            out = io.BytesIO()
            package.save_to(out)
            with xlio.edit.open(out) as saved:
                assert saved.date1904 is counted
