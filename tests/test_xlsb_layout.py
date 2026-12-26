"""A binary workbook's layout: sizes, views, printing, protection, record by record."""

from __future__ import annotations

import base64
import io
import struct

import pytest

import xlio
from tests import biff12 as b
from xlio import PackageError

HASH = base64.b64encode(b"hash").decode()
SALT = base64.b64encode(b"salt").decode()


def opened(before: bytes = b"", cells: bytes = b"", after: bytes = b"", **book) -> xlio.Workbook:
    look = b.styles(cells=b.cell_format())
    held = b.package(b.sheet(cells, after, before), look=look, **book)
    return xlio.open(io.BytesIO(held))


def sheet(before: bytes = b"", cells: bytes = b"", after: bytes = b"") -> xlio.Sheet:
    return opened(before, cells, after)[0]


def height(number: int, twips: int, flags: bytes, style: int = 0) -> bytes:
    return b.record(0, struct.pack("<IIH", number, style, twips) + flags + b"\0" * 4)


# Sizes ------------------------------------------------------------------------------------------


def test_rows():
    rows = [
        height(0, 300, b"\0\0\0"),  # the usual height: nothing to say
        height(1, 380, b"\0\0\0"),  # fitted to its contents
        height(2, 300, b"\0\x20\0"),  # set by hand, to the usual height
        height(3, 255, b"\3\x7b\1", 1),
        height(4, 300, b"\0\0\0", 1),  # a format that does not apply
    ]
    cells = b"".join(r + b.number(0, 1.0) for r in rows) + height(9, 300, b"\0\0\0")
    found = sheet(b.usual(), cells).rows
    assert sorted(found) == [2, 3, 4, 10]
    assert (found[2].height, found[2].custom_height, found[2].raw_height) == (19.0, False, "19")
    assert (found[3].height, found[3].custom_height) == (15.0, True)
    row = found[4]
    assert (row.height, row.raw_height, row.custom_height) == (12.75, "12.75", True)
    assert (row.style, row.custom_format, row.hidden, row.phonetic) == (1, True, True, True)
    assert (row.outline_level, row.collapsed) == (3, True)
    assert (row.thick_top, row.thick_bottom) == (True, True)
    assert found[10] == xlio.RowFormat()


def test_columns_and_the_default_sizes():
    before = b.usual(480, width=3712, base=9, flags=0xF, levels=(7, 2))
    before += b.columns(
        (0, 0, 5248, 0, 0x02), (1, 2, 2773, 1, 0x1205), (16_383, 16_383, 0, 0, 0x0B)
    )
    found = sheet(before)
    usual = found.format
    assert (usual.default_col_width, usual.default_row_height, usual.base_col_width) == (
        14.5,
        24,
        9,
    )
    assert usual.custom_height
    assert usual.zero_height
    assert usual.thick_top
    assert usual.thick_bottom
    assert (usual.outline_level_row, usual.outline_level_col) == (7, 2)
    one, two, last = found.columns
    assert (one.min, one.max, one.width, one.custom_width, one.style) == (1, 1, 20.5, True, 0)
    assert (two.min, two.max, two.raw_width, two.custom_width) == (2, 3, "10.83203125", False)
    assert (two.style, two.hidden, two.best_fit) == (1, True, True)
    assert (two.outline_level, two.collapsed) == (2, True)
    assert (last.min, last.raw_width, last.hidden, last.phonetic) == (16_384, "0", True, True)


# Views ------------------------------------------------------------------------------------------


def test_a_view_as_excel_writes_it_for_a_new_sheet():
    (view,) = sheet(b.views(b.view(b.selected(3, 0, 0, b.box(0, 0, 0, 0))))).views
    assert view == xlio.SheetView()


def test_everything_a_view_says():
    before = b.views(b.view(flags=0x423, kind=2, top=(19, 3), grid=10, zooms=(75, 85, 65, 70)),
                     b.view(kind=1, window=1))  # fmt: skip
    first, second = sheet(before).views
    assert first.window_protection
    assert first.show_formulas
    assert first.right_to_left
    assert not (first.show_grid_lines)
    assert not (first.show_row_col_headers)
    assert not (first.show_zeros)
    assert not (first.show_ruler)
    assert not (first.show_outline_symbols)
    assert not (first.default_grid_color)
    assert not (first.show_white_space)
    assert not (first.tab_selected)
    assert (first.view, first.top_left_cell, first.color_id) == ("pageLayout", "D20", 10)
    assert (first.zoom_scale, first.zoom_scale_normal) == (75, 85)
    assert (first.zoom_scale_sheet_layout_view, first.zoom_scale_page_layout_view) == (65, 70)
    assert (second.view, second.workbook_view_id) == ("pageBreakPreview", 1)


@pytest.mark.parametrize(
    ("flags", "state"), [(0, "split"), (1, "frozenSplit"), (2, "frozen"), (3, "frozen")]
)  # fmt: skip
def test_panes_and_selections(flags, state):
    pane = b.record(151, struct.pack("<ddIIIB", 3.0, 4.0, 6, 4, 0, flags))
    chosen = b.selected(0, 4, 2, b.box(0, 1, 0, 1), b.box(3, 5, 2, 3), which=1)
    (view,) = sheet(b.views(b.view(pane, b.selected(1, 0, 3, b.box(0, 0, 3, 3)), chosen))).views
    assert view.pane == xlio.Pane(3.0, 4.0, "E7", "bottomRight", state)
    assert [(s.pane, s.active_cell, s.sqref) for s in view.selections] == [
        ("topRight", (1, 4), "D1"), ("bottomRight", (5, 3), "A1:B2 C4:D6")
    ]  # fmt: skip


def test_the_sheets_own_properties():
    nothing = sheet(b.sheet_properties()).properties
    assert nothing == xlio.SheetProperties()
    found = sheet(b.sheet_properties(0x10120, b.color(2, rgb="00B050"), "Mine")).properties
    assert found.tab_color.rgb == "FF00B050"
    assert (found.code_name, found.published) == ("Mine", False)
    assert found.apply_styles
    assert found.fit_to_page
    assert found.filter_mode
    assert not (found.summary_below)
    assert not (found.summary_right)
    assert not (found.show_outline_symbols)


# Printing ---------------------------------------------------------------------------------------


def test_the_page_setup():
    setup = struct.pack("<5IiIIH", 9, 80, 300, 1200, 2, -3, 2, 0, 0x7BB) + b.text(None)
    after = b.record(477, b"\x09\0") + b.record(476, struct.pack("<6d", 1, 2, 3, 4, 0.5, 0.25))
    found = sheet(after=after + b.record(478, setup)).page_setup
    assert (found.paper_size, found.scale, found.copies) == (9, 80, 2)
    assert (found.fit_to_width, found.fit_to_height) == (2, 0)
    assert (found.first_page_number, found.use_first_page_number) == (-3, True)
    assert (found.orientation, found.page_order) == ("landscape", "overThenDown")
    assert found.black_and_white
    assert found.draft
    assert (found.cell_comments, found.errors) == ("atEnd", "NA")
    assert found.margins == xlio.PageMargins(1, 2, 3, 4, 0.5, 0.25)
    assert found.options == xlio.PrintOptions(grid_lines=True, horizontal_centered=True)
    assert [found.source.get(f"{d}Dpi") for d in ("horizontal", "vertical")] == ["300", "1200"]


def test_headers_footers_and_breaks():
    texts = b"".join(b.text(t) for t in ("&L a <b> ", None, "even", None, None, "last\n"))
    after = b.record(479, b"\x03\0" + texts) + b.record(480)
    after += b.record(392, b"\2\0\0\0\2\0\0\0")
    after += b.record(396, struct.pack("<5I", 5, 0, 16_383, 1, 0))
    after += b.record(396, struct.pack("<5I", 9, 2, 4, 0, 1)) + b.record(393)
    after += b.record(394, b"\1\0\0\0\1\0\0\0")
    after += b.record(396, struct.pack("<5I", 4, 0, 1_048_575, 1, 0)) + b.record(395)
    found = sheet(after=after)
    assert found.page_setup.header_footer == xlio.HeaderFooter(
        odd_header="&L a <b> ", even_header="even", first_footer="last\n",
        different_odd_even=True, different_first=True, scale_with_doc=False,
        align_with_margins=False,
    )  # fmt: skip
    assert found.row_breaks == (
        xlio.PageBreak(5, True, 0, 16_383), xlio.PageBreak(9, False, 2, 4)
    )  # fmt: skip
    assert found.column_breaks == (xlio.PageBreak(4, True, 0, 1_048_575),)


# Protection -------------------------------------------------------------------------------------


def test_a_sheets_protection():
    assert sheet(after=b.protected(locked=0)).protection is None
    found = sheet(after=b.protected(0xCC1A, allowed=(0, 2, 10))).protection
    assert found.password == xlio.PasswordHash("legacy", "CC1A")
    # what the record allows, the attribute does not forbid
    assert (found.sheet, found.objects, found.scenarios) == (True, False, True)
    assert (found.format_cells, found.format_columns) == (False, True)
    assert (found.select_locked_cells, found.select_unlocked_cells) == (False, True)


def test_a_strong_password_comes_before_the_older_record():
    flags = struct.pack("<16I", 1, *[1] * 15)
    strong = b.record(678, struct.pack("<I", 1000) + flags + b.iso(b"hash"))
    found = sheet(after=strong + b.protected()).protection
    assert found.password == xlio.PasswordHash("SHA-512", HASH, SALT, 1000)
    assert not (found.format_cells)
    assert not (found.objects)
    assert not (found.select_locked_cells)


def test_protected_ranges_are_listed_as_an_xlsx_files_are():
    where = struct.pack("<I", 2) + b.box(0, 1, 0, 1) + b.box(3, 3, 3, 3) + b.text("A & b")
    strong = b.record(680, struct.pack("<I", 9) + where + b"\2\0\0\0ab" + b.iso(b"hash"))
    after = strong + b.record(536, b"\0\0" + where + b"\0" * 4)
    after += b.record(536, b"\xff\0" + where + b"\0" * 4)
    after += b.record(177, b"\1\0\0\0") + b.record(176, b.box(0, 1, 5, 6)) + b.record(178)
    found = sheet(after=after)
    assert found.merges == ("F1:G2",)
    said, ranges = sorted(found.unparsed, key=lambda u: -len(u.path))
    assert said.path == "worksheet/protectedRanges/protectedRange/securityDescriptor"
    assert ranges.path == "worksheet/protectedRanges"
    assert [dict(e.attrib) for e in ranges.element] == [
        {"algorithmName": "SHA-512", "hashValue": HASH, "saltValue": SALT, "spinCount": "9",
         "sqref": "A1:B2 D4", "name": "A & b"},
        {"password": "00FF", "sqref": "A1:B2 D4", "name": "A & b"},
    ]  # fmt: skip


def test_the_workbooks_windows_and_protection():
    windows = b.record(135)
    windows += b.record(158, struct.pack("<iiIIIIIB", -5, 7, 900, 800, 750, 1, 1, 0x45))
    windows += b.record(158, struct.pack("<iiIIIIIB", 0, 0, 1, 1, 600, 0, 0, 0x38)) + b.record(136)
    names = (("A", 0), ("B", 0))
    empty = b.sheet(b"")

    def book(after: bytes) -> xlio.Workbook:
        return xlio.open(io.BytesIO(b.package(empty, empty, book=b.workbook(*names, after=after))))

    wb = book(b.record(534, struct.pack("<HHH", 0xCC1A, 0, 3)) + windows)
    assert wb.protection == xlio.WorkbookProtection(xlio.PasswordHash("legacy", "CC1A"), True, True)
    first, second = wb.views
    assert (first.x_window, first.y_window, first.window_width) == (-5, 7, 900)
    assert (first.window_height, first.tab_ratio) == (800, 750)
    assert (first.first_sheet, first.active_tab, first.visibility) == (1, 1, "hidden")
    assert first.minimized
    assert first.auto_filter_date_grouping
    assert not (first.show_sheet_tabs)
    assert not (first.show_horizontal_scroll)
    assert not (first.show_vertical_scroll)
    assert second.show_sheet_tabs
    assert second.show_horizontal_scroll
    assert second.show_vertical_scroll
    assert not second.auto_filter_date_grouping
    strong = (
        struct.pack("<IIH", 1000, 0, 1) + b.iso(b"hash") + struct.pack("<II", 0, 0) + b.text(None)
    )
    wb = book(b.record(677, strong) + b.record(534, struct.pack("<HHH", 0, 0, 1)))
    assert wb.protection.password == xlio.PasswordHash("SHA-512", HASH, SALT, 1000)
    assert (wb.protection.lock_structure, wb.protection.lock_windows) == (True, False)
    assert book(b.record(534, b"\0" * 6)).protection is None


def test_a_chart_sheets_layout():
    body = b"".join((
        b.record(129), b.record(651, b"\1\0" + b.color(2, rgb="00B050") + b.text("Graph")),
        b.record(139), b.record(141, struct.pack("<HII", 1, 75, 0)), b.record(142), b.record(140),
        b.record(669, struct.pack("<HII", 0xCC1A, 1, 0)),
        b.record(652, struct.pack("<4IhH", 9, 600, 600, 1, 4, 0x11) + b.text(None)), b.record(130),
    ))  # fmt: skip
    links = b.related(
        ("rId1", "chartsheet", "worksheets/sheet1.bin"), ("rId90", "styles", "styles.bin")
    )
    data = b.package(body, parts={"xl/_rels/workbook.bin.rels": links})
    with xlio.open(io.BytesIO(data)) as wb:
        found = wb[0]
        assert found.kind == "chartsheet"
        assert (found.properties.tab_color.rgb, found.properties.code_name) == ("FF00B050", "Graph")
        assert (found.views[0].zoom_scale, found.views[0].tab_selected) == (75, True)
        assert (found.page_setup.paper_size, found.page_setup.orientation) == (9, "landscape")
        assert (found.page_setup.first_page_number, found.page_setup.use_first_page_number) == (
            4,
            True,
        )
        assert found.protection.password == xlio.PasswordHash("legacy", "CC1A")


# Refused ----------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("before", "after", "message"),
    [
        (b"", b.usual(), "out of its place"),
        (b"", b.views(b.view()), "out of its place"),
        (b.record(60, struct.pack("<IIIIH", 0, 0, 0, 0, 0)), b"", "out of its place"),
        (b.record(390), b"", "inside a list"),
        (b.record(391), b"", "not open"),
        (b.columns((1, 0, 9, 0, 0)), b"", "columns off the sheet"),
        (b.columns((0, 16_384, 9, 0, 0)), b"", "columns off the sheet"),
        (b.views(b.view(kind=3)), b"", "view 3, which there is not"),
        (b.views(b.view(b.selected(4, 0, 0, b.box(0, 0, 0, 0)))), b"", "pane 4, which there is"),
        (b.views(b.view(b.selected(3, 0, 0, b.box(1, 0, 0, 0)))), b"", "ends before it starts"),
        (b.views(b.view(b.record(152, struct.pack("<5I", 3, 0, 0, 0, 1 << 30)))), b"",
         "shorter than its fields"),
        (b.views(b.view(top=(1_048_576, 0))), b"", "a cell off the sheet"),
        (b"", b.record(476, struct.pack("<6d", float("nan"), 0, 0, 0, 0, 0)), "that is not finite"),
        (b"", b.record(392), "ends before the sheet does"),
        (b"", b.record(177) + b.record(477, b"\1\0"), "out of its place"),
    ],
)  # fmt: skip
def test_a_damaged_layout(before, after, message):
    with pytest.raises(PackageError, match=message):
        _ = sheet(before, after=after).merges


def test_a_list_of_windows_left_open_is_refused():
    with pytest.raises(PackageError, match="ends before the workbook does"):
        opened(book=b.workbook(("S", 0), after=b.record(135)))
