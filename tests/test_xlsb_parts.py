"""A binary workbook's filters, tables, notes, links and sparklines, record by record."""

from __future__ import annotations

import io
import struct
import uuid

import pytest

import xlio
from tests import biff12 as b
from xlio import PackageError

GUID = uuid.UUID("01234567-89ab-cdef-0123-456789abcdef")
LATER = b"\0" * 4


def opened(after: bytes = b"", parts=None, related=(), **options) -> xlio.Workbook:
    """A workbook of one sheet; ``related`` are the sheet's relationships."""
    held = dict(parts or {})
    if related:
        held["xl/worksheets/_rels/sheet1.bin.rels"] = b.related(*related)
    return xlio.open(io.BytesIO(b.package(b.sheet(b"", after), parts=held, **options)))


# Filters ----------------------------------------------------------------------------------------


def column(*inside: bytes, flags: int = 0) -> xlio.FilterColumn:
    found = opened(b.filtered(b.column_filter(2, *inside, flags=flags)))[0].autofilter
    assert found.ref == "A1:D10"
    (only,) = found.columns
    assert only.column_id == 2
    return only


def test_values_blanks_and_dates():
    date = struct.pack("<HHIHHHHII", 2024, 3, 5, 7, 8, 9, 0, 0, 2)
    found = column(b.record(165, b"\1\0\0\0" + LATER), b.record(167, b.text("a & b")),
                   b.record(175, date), b.record(166), flags=3)  # fmt: skip
    assert (found.values, found.blank) == (("a & b",), True)
    assert (found.hidden_button, found.show_button) == (True, False)
    assert found.date_groups == (xlio.DateGroup("day", 2024, 3, 5),)


def test_comparisons():
    def compare(kind: int, how: int, value: bytes = b"\0" * 8, more: bytes = b"") -> bytes:
        return b.record(174, bytes([kind, how]) + value + more)

    held = [compare(4, 6, struct.pack("<d", 7.5)), compare(6, 5, more=b.text("*a?")),
            compare(8, 2, b"\1" + b"\0" * 7), compare(14, 5)]  # fmt: skip
    found = column(b.record(172, b"\1\0\0\0"), *held, b.record(173))
    assert found.custom_and
    assert [(c.operator, c.value) for c in found.custom] == [
        ("greaterThanOrEqual", "7.5"), ("notEqual", "*a?"), ("equal", "1"), ("notEqual", " ")
    ]  # fmt: skip


@pytest.mark.parametrize(
    ("value", "text"),
    [(7.5, "7.5"), (3.0, "3"), (0.0, "0"), (-0.01, "-0.01"), (0.1, "0.1"), (99999.99, "99999.99"),
     (0.0001, "1E-4"), (1e15, "1000000000000000"),
     (1e16, "1E+16"), (1e-5, "1.0000000000000001E-5"), (1e100, "1E+100"),
     (0.1234567890123, "0.12345678901230001"), (-1234567.891, "-1234567.8910000001")],
)  # fmt: skip
def test_a_number_a_filter_compares_with_is_written_as_excel_writes_one(value, text):
    held = b.record(174, b"\4\2" + struct.pack("<d", value))
    (found,) = column(b.record(172, b"\0" * 4), held, b.record(173)).custom
    assert found.value == text


@pytest.mark.parametrize(
    ("record", "name", "value"),
    [
        (b.record(170, b"\5" + struct.pack("<dd", 5, 8)), "top10", xlio.Top10(True, False, 5, 8)),
        (b.record(170, b"\2" + struct.pack("<dd", 5, 8)), "top10", xlio.Top10(False, True, 5)),
        (b.record(171, struct.pack("<IBdd", 1, 1, 2.5, 0)), "dynamic",
         xlio.DynamicFilter("aboveAverage", 2.5)),
        (b.record(171, struct.pack("<IBdd", 9, 1, 2.5, 3)), "dynamic",
         xlio.DynamicFilter("today", 2.5, 3)),
        (b.record(171, struct.pack("<IBdd", 39, 0, 0, 0)), "dynamic", xlio.DynamicFilter("M12")),
        (b.record(168, struct.pack("<II", 3, 0)), "color", xlio.ColorFilter(3, False)),
        (b.record(169, struct.pack("<II", 16, 4)), "icon", xlio.IconFilter("5Quarters", 4)),
    ],
)  # fmt: skip
def test_the_other_filters(record, name, value):
    assert getattr(column(record), name) == value


def test_sorts_in_a_filter_and_outside_one():
    keys = [b.key(0, words="Mon,Tue"), b.key(1, flags=3, by=(2, 0)), b.key(2, flags=6, by=(0, 1))]
    found = opened(b.filtered(sort=b.sorted_by(*keys)) + b.sorted_by(b.key(3), flags=7))[0]
    inner = found.autofilter.sort_state
    assert (inner.ref, inner.column_sort, inner.sort_method) == ("A2:D10", False, None)
    assert inner.conditions == (
        xlio.SortCondition("A2:A10", custom_list="Mon,Tue"),
        xlio.SortCondition("B2:B10", True, "cellColor", dxf_id=2),
        xlio.SortCondition("C2:C10", False, "icon", icon_set="3Arrows", icon_id=1),
    )
    outer = found.sort_state
    assert (outer.column_sort, outer.case_sensitive, outer.sort_method) == (True, True, "stroke")


# Tables -----------------------------------------------------------------------------------------


def tables(*parts: bytes) -> tuple[xlio.Table, ...]:
    held = {f"xl/tables/table{k}.bin": data for k, data in enumerate(parts, 1)}
    links = [(f"rId{k}", "table", f"../tables/table{k}.bin") for k in range(1, len(parts) + 1)]
    listed = b"".join(b.record(661, b.text(rid)) for rid, _, _ in links)
    after = b.record(660, struct.pack("<I", len(parts))) + listed + b.record(662)
    with opened(after, held, links) as wb:
        assert all(wb.parts.content_type(t.part).endswith("table+xml") for t in wb[0].tables)
        assert wb[0].unparsed == ()
        return wb[0].tables


def test_a_table():
    left = struct.pack("<BIH", 0x4C, 0, 0xFFFF)  # the cell to the left
    columns = b.table_columns(
        b.table_column(1, "One\nline", label="All", looks=(1, 2, 3)),
        b.table_column(2, "Two", b.record(351, b"\0" + b.formula(left)),
                       b.record(352, b"\2" + b.formula(b"\x1e\5\0")), total=9),
    )  # fmt: skip
    style = b.record(513, b"\x05\0" + b.text("Mine"))
    more = b.record(35, LATER) + b.record(1111, LATER + b.text("Alt") + b.text(None)) + b.record(36)
    head = b.filtered(where=b.box(0, 2, 0, 1)) + b.sorted_by()
    (found,) = tables(b.table(head, columns, style, more, totals=1, looks=(4, 5, 6, 7, 8, 9),
                              names=("Name", "Shown", "A <note>", None, None, None)))  # fmt: skip
    assert (found.name, found.display_name, found.ref, found.id) == ("Name", "Shown", "A1:B4", 7)
    assert (found.header_row_count, found.totals_row_count) == (1, 1)
    assert (found.header_row_dxf_id, found.data_dxf_id, found.totals_row_dxf_id) == (4, 5, 6)
    assert found.source.get("comment") == "A <note>"
    one, two = found.columns
    assert (one.name, one.totals_row_label) == ("One\nline", "All")
    assert (one.header_row_dxf_id, one.data_dxf_id, one.totals_row_dxf_id) == (1, 2, 3)
    assert (two.calculated_formula, two.totals_row_function) == ("A2", "custom")
    assert two.totals_row_formula == "5"
    assert found.style == xlio.TableStyleInfo("Mine", True, False, True, False)
    assert (found.autofilter.ref, found.sort_state.ref) == ("A1:B3", "A2:D10")
    (described,) = found.unparsed
    assert described.element[0][0].get("altText") == "Alt"


def test_a_table_without_a_header_and_what_is_not_read_of_one():
    other = b.record(35, LATER) + b.record(1100) + b.record(36)
    columns = b.table_columns(b.table_column(1, "a", b.record(349, LATER) + b.record(350)))
    first, second = tables(b.table(columns, header=0, flags=4, kind=3), b.table(columns, other))
    assert (first.header_row_count, first.totals_row_shown, first.insert_row) == (0, False, True)
    assert (first.table_type, first.style) == ("queryTable", None)
    assert [u.path for u in second.unparsed] == [
        "table/tableColumns/tableColumn/xmlColumnPr", "table/extLst"
    ]  # fmt: skip


# Notes ------------------------------------------------------------------------------------------


def test_notes_with_their_authors_and_runs():
    rich = b"\1" + b.text("Ann: hi") + struct.pack("<IHHHH", 2, 0, 1, 5, 0)
    part = b.notes(("Ann", " B & c "), b.note(0, 1, rich, 0, GUID.bytes_le),
                   b.note(4, 0, b.plain("plain"), 1))  # fmt: skip
    look = b.styles(fonts=b.font("Arial"))
    with opened(b.record(551, b.text("rId2")), {"xl/comments1.bin": part, "xl/v.vml": b"<xml/>"},
                (("rId1", "comments", "../comments1.bin"), ("rId2", "vmlDrawing", "../v.vml")),
                look=look) as wb:  # fmt: skip
        first, second = wb[0].comments
        assert (first.ref, first.author, first.text.text) == ("B1", "Ann", "Ann: hi")
        assert first.uid == "{" + str(GUID).upper() + "}"
        assert first.text.runs[0].font.name == "Arial"
        assert (second.ref, second.author, second.text.text) == ("A5", " B & c ", "plain")
        assert wb[0].legacy_drawing_id == "rId2"
        assert wb.parts.content_type("xl/comments1.xml").endswith("comments+xml")


# Links to other workbooks -----------------------------------------------------------------------


def link(*records: bytes, kind: int = 0) -> bytes:
    head = b.record(360, struct.pack("<H", kind) + b.text("rId1") + b.text(None))
    return head + b"".join(records) + b.record(588)


def linked(data: bytes) -> xlio.Workbook:
    book = b.workbook(
        ("S", 0), links=b.record(353) + b.record(355, b.text("rId80")) + b.record(354)
    )
    parts = {
        "xl/externalLinks/externalLink1.bin": data,
        "xl/externalLinks/_rels/externalLink1.bin.rels": b.related(
            ("rId1", "externalLinkPath", "https://x.test/b.xlsx")),
    }  # fmt: skip
    more = (("rId80", "externalLink", "externalLinks/externalLink1.bin"),)
    return opened(parts=parts, more=more, book=book)


def test_a_link_with_its_sheets_names_and_values():
    def name(label: str, refers: bytes, scope: int = 0) -> bytes:
        held = b.record(577, b.text(label)) + b.record(585, struct.pack("<I", len(refers)) + refers)
        return held + b.record(586, struct.pack("<HIB", 0, scope, 0)) + b.record(587)

    cell = b"\x3a" + struct.pack("<hhHH", 0, 0, 1, 1)
    area = b"\x3b" + struct.pack("<hhHHHH", 0, 1, 0, 8, 0xC000, 2)
    values = b"".join((
        b.record(363, struct.pack("<IB", 0, 1)), b.record(366, struct.pack("<I", 2)),
        b.record(367, struct.pack("<I", 0)), b.record(368, struct.pack("<Id", 1, 1.5)),
        b.record(369, struct.pack("<IB", 2, 1)), b.record(370, struct.pack("<IB", 3, 0x2A)),
        b.record(472, struct.pack("<I", 4)), b.record(371, struct.pack("<I", 4) + b.text(" a&b")),
        b.record(364),
    ))  # fmt: skip
    data = link(b.record(359, struct.pack("<I", 2) + b.text("One") + b.text("It's")),
                name("Cell", cell), name("Area", area, 2), name("Gone", b"\x1c\x17"),
                name("Lost", b"\x3c" + struct.pack("<hhI", -1, -1, 0)), name("None", b""), values,
                b.record(363, struct.pack("<IB", 1, 0)), b.record(364))  # fmt: skip
    with linked(data) as wb:
        assert wb.external_books == ("https://x.test/b.xlsx",)
        (part,) = wb.external_links
        assert wb.parts.content_type(part).endswith("externalLink+xml")
        (book,) = wb.parts.xml(part)
        sheets, names, cells = book
        assert [s.get("val") for s in sheets] == ["One", "It's"]
        assert [(n.get("name"), n.get("refersTo"), n.get("sheetId")) for n in names] == [
            ("Cell", "='One'!$B$2", None), ("Area", "='One:It''s'!A1:$C$9", "1"),
            ("Gone", "=#REF!", None), ("Lost", "=#REF!", None), ("None", None, None),
        ]  # fmt: skip
        first, second = cells
        assert (first.get("refreshError"), second.get("sheetId")) == ("1", "1")
        assert [(c.get("r"), c.get("t"), c.get("vm"), "".join(c.itertext())) for c in first[0]] == [
            ("A3", None, None, ""), ("B3", None, None, "1.5"), ("C3", "b", None, "1"),
            ("D3", "e", None, "#N/A"), ("E3", "str", "4", " a&b"),
        ]  # fmt: skip


def test_a_link_to_another_program_is_listed():
    with linked(link(b.record(577, b.text("x")), kind=1)) as wb:
        (said,) = wb.parts.xml(wb.external_links[0])
        assert (said.get("path"), said.get("count")) == ("externalLink/ddeLink", "1")
        assert wb.external_books == (None,)


# Sparklines -------------------------------------------------------------------------------------


def test_sparklines():
    area = struct.pack("<BHIIHH", 0x3B, 0, 0, 7, 0, 0)

    def line(row: int) -> bytes:
        return b.record(1043, b._announced((area,), b.box(row, row, 1, 1)))

    colors = b"".join(b.color(2, rgb=c * 6) for c in "12345678")
    flags = 1 | 1 << 1 | 1 << 3 | 1 << 8 | 1 << 13 | 1 << 15
    group = b._announced((area,)) + struct.pack("<H", flags) + colors
    group += struct.pack("<dddI", 0, -5, 2.25, 1)
    lines = b.record(1056) + line(0) + line(1) + b.record(1057)
    after = b.record(35, LATER) + b.record(1058, LATER) + b.record(1041, group) + lines
    after += b.record(1042) + b.record(1059) + b.record(36)
    links = b.record(353) + b.record(357) + b.record(
        362, struct.pack("<IIii", 1, 0, 0, 0)) + b.record(354)  # fmt: skip
    (found,) = opened(after, book=b.workbook(("S", 0), links=links))[0].sparkline_groups
    assert found.sparklines == (("S!$A$1:$A$8", "B1"), ("S!$A$1:$A$8", "B2"))
    assert (found.type, found.line_weight, found.display_empty_cells_as) == ("column", 2.25, "gap")
    assert (found.date_axis, found.date_axis_formula) == (True, "S!$A$1:$A$8")
    assert (found.markers, found.negative, found.right_to_left, found.high) == (True,) * 3 + (
        False,
    )
    assert (found.max_axis_type, found.min_axis_type, found.manual_min) == ("group", "custom", -5)
    assert (found.color_series.rgb, found.color_low.rgb) == ("FF111111", "FF888888")


# What stands alone ------------------------------------------------------------------------------


def test_small_records_become_the_elements_an_xlsx_file_has():
    after = b"".join((
        b.record(663, b"\1"), b.record(537, struct.pack("<HII", 1, 2, 3)),
        b.record(605), b.record(607, struct.pack("<II", 4, 1)), b.record(606),
        b.record(648), b.record(649, struct.pack("<II", 5, 1) + b.box(0, 1, 0, 0)), b.record(650),
        b.record(552, b.text("rId9")),
    ))  # fmt: skip
    found = opened(after)[0].unparsed
    assert [u.path.partition("/")[2] for u in found] == [
        "sheetCalcPr", "phoneticPr", "cellWatches", "ignoredErrors", "legacyDrawingHF"
    ]  # fmt: skip
    assert found[1].element.attrib == {
        "fontId": "1", "type": "Hiragana", "alignment": "distributed"
    }  # fmt: skip
    assert found[2].element[0].get("r") == "B5"
    assert found[3].element[0].attrib == {
        "sqref": "A1:A2", "evalError": "1", "numberStoredAsText": "1"
    }  # fmt: skip


def test_the_styles_of_slicers_and_timelines():
    look = b"\0" * 6 + struct.pack("<HHHHH", 0, 1, 0x19, 6, 700)

    def style(kinds: tuple[int, ...], part: int) -> bytes:
        first, last, one, end, element, around = kinds
        held = b.record(one, LATER + b.text("Mine")) + b.record(around)
        held += b.record(element, LATER + struct.pack("<II", part, 0)) + b.record(around + 1)
        return b.record(first, LATER + b.text("Usual")) + held + b.record(end) + b.record(last)

    def extension(first: int, last: int, inside: bytes) -> bytes:
        return b.record(35, LATER) + b.record(first) + inside + b.record(last) + b.record(36)

    after = extension(1131, 1132, style((1142, 1143, 1128, 1129, 1130, 1144), 30))
    after += extension(1172, 1173, b.record(1171, look))
    after += extension(2096, 2097, style((2098, 2099, 2093, 2094, 2095, 2100), 40))
    after += extension(2103, 2104, b.record(2102, look))
    found = opened(look=b.styles(after=after)).styles
    for styles, default, kind in (
        (found.slicer_styles, "default_slicer_style", "selectedItemWithData"),
        (found.timeline_styles, "default_timeline_style", "selectedTimeBlock"),
    ):
        assert getattr(styles, default) == "Usual"
        ((element,),) = (s.elements for s in styles.styles)
        assert (element.type, element.dxf_id, element.dxf.font.bold) == (kind, 0, True)


# Refused ----------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("after", "message"),
    [
        (b.column_filter(0), "out of its place"),
        (b.record(161, b.box(0, 9, 0, 3)), "ends before the sheet does"),
        (b.filtered(b.column_filter(0, b.record(171, struct.pack("<IBdd", 3, 0, 0, 0)))),
         "a dynamic filter of type 3"),
        (b.filtered(b.column_filter(0, b.record(172, LATER), b.record(174, b"\1\2" + LATER * 2))),
         "a value of type 1"),
        (b.sorted_by(b.key(0, flags=8)), "sort 4, which there is not"),
        (b.filtered(b.column_filter(0, b.record(170, b"\1" + struct.pack("<dd", float("nan"), 0)))),
         "that is not finite"),
        (b.record(661, b.text("rId1")), "out of its place"),
    ],
)  # fmt: skip
def test_damaged_filters(after, message):
    with pytest.raises(PackageError, match=message):
        _ = opened(after)[0].autofilter


@pytest.mark.parametrize(
    ("part", "message"),
    [
        (b"", "before the table does"),
        (b.record(345, LATER), "before the table"),
        (b.table() + b.table(), "a second table"),
        (b.table(b.table_column(1, "a")), "outside the list"),
        (b.table(b.record(345, LATER)), "before the table does"),
        (b.table(kind=1), "a table of type 1"),
        (b.table(b.table_columns(b.table_column(1, "a", total=10))), "a total of type 10"),
        (b.table(where=b.box(3, 0, 0, 1)), "ends before it starts"),
    ],
)
def test_a_damaged_table(part, message):
    with pytest.raises(PackageError, match=message):
        tables(part)


@pytest.mark.parametrize(
    ("data", "message"),
    [
        (b"", "before the link does"),
        (link(b.record(359, struct.pack("<I", 1 << 30))), "shorter than its fields"),
        (link(b.record(363, struct.pack("<IB", 0, 0))), "before the link does"),
        (link(b.record(363, LATER + b"\0"), b.record(366, struct.pack("<I", 1 << 20)),
              b.record(367, LATER), b.record(364)), "off the sheet"),
        (link(b.record(577, b.text("n")),
              b.record(585, struct.pack("<I", 9) + b"\x3a" + b"\0" * 8)),
         "a sheet there is not"),
    ],
)  # fmt: skip
def test_a_damaged_link(data, message):
    with linked(data) as wb, pytest.raises(PackageError, match=message):
        wb.parts.xml(wb.external_links[0])
