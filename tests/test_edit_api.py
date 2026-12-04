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
