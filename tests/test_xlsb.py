"""Binary workbooks (``.xlsb``): what each record reads as, and what is said not to be read.

The workbooks here are built record by record (``tests/biff12.py``).
"""

from __future__ import annotations

import io
import struct
import zipfile

import pytest

import xlio
import xlio.edit
from tests import biff12 as b
from xlio import ErrorCode, PackageError
from xlio._binary._markup import NotRead


def opened(data: bytes, limits: xlio.ReadLimits | None = None) -> xlio.Workbook:
    return xlio.open(io.BytesIO(data), limits=limits)


def cells(*records: bytes, **options) -> list[xlio.Cell]:
    return list(opened(b.package(b.sheet(b.row(0) + b"".join(records)), **options))[0].cells())


def left_out(items) -> dict[str, int]:
    return {u.path: int(u.element.get("count", 0)) for u in items if u.element.get("path")}


# Cells ------------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("record", "kind", "value"),
    [
        (b.cell(1, 0, style=1), "none", None),
        (b.cell(2, 0, struct.pack("<I", 7 << 2 | 2)), "n", 7.0),
        (b.cell(2, 0, struct.pack("<i", -7 << 2 | 2)), "n", -7.0),
        (b.cell(2, 0, struct.pack("<I", 1234 << 2 | 3)), "n", 12.34),
        (b.cell(2, 0, struct.pack("<I", 0x3FF80000)), "n", 1.5),
        (b.cell(2, 0, struct.pack("<I", 0x3FF80001)), "n", 0.015),
        (b.cell(3, 0, b"\x07"), "e", ErrorCode.DIV0),
        (b.cell(3, 0, b"\x2b"), "e", ErrorCode.GETTING_DATA),
        (b.cell(4, 0, b"\x01"), "b", True),
        (b.cell(4, 0, b"\x00"), "b", False),
        (b.number(0, 0.1 + 0.2), "n", 0.1 + 0.2),
        (b.number(0, 1e300), "n", 1e300),
        (b.cell(6, 0, b.text(" a <b>\r\n_x0041_\ud83d ")), "inlineStr", " a <b>\r\n_x0041_\ud83d "),
        (b.cell(7, 0, struct.pack("<I", 1)), "s", "two \U0001f600"),
        (b.cell(62, 0, b.plain("rich")), "inlineStr", "rich"),
    ],
)
def test_a_value(record, kind, value):
    look = b.styles(cells=b.cell_format())
    found = cells(record, shared=b.strings(b.plain("one"), b.plain("two \U0001f600")), look=look)
    assert [(c.row, c.column, c.type, c.value) for c in found] == [(1, 1, kind, value)]


@pytest.mark.parametrize(
    ("kind", "stored", "value"),
    [
        (8, b.text("a&b"), "a&b"),
        (8, b.text(""), ""),
        (9, struct.pack("<d", 2.5), 2.5),
        (10, b"\x01", True),
        (11, b"\x2a", ErrorCode.NA),
    ],
)
def test_a_formula_with_its_last_value(kind, stored, value):
    body = stored + struct.pack("<H", 2) + b.formula(b.ref(4, 1) + b"\x1e\x02\x00\x05")
    (found,) = cells(b.cell(kind, 0, body))
    assert found.value == value
    assert found.formula.text == "B5*2"
    assert found.formula.attributes == {"ca": "1"}


def test_a_style_a_phonetic_flag_and_metadata():
    metadata = b"".join((
        b.record(332), b.record(334, struct.pack("<I", 1)),
        b.record(335, struct.pack("<II", 0, 120000) + b.text("XLDAPR")), b.record(336),
        b.record(339, struct.pack("<I", 1) + b.text("XLDAPR")), b.record(52), b.record(35,
        b"\0" * 4),
        b.record(4096), b.record(4097, b"\1\0"), b.record(36), b.record(53), b.record(340),
        b.record(337, struct.pack("<II", 1, 1)), b.record(51, struct.pack("<III", 1, 1, 0)),
        b.record(338), b.record(333),
    ))  # fmt: skip
    data = b.package(
        b.sheet(b.row(2) + b.record(49, struct.pack("<I", 1)) + b.number(3, 1.0, 1 << 24 | 1)),
        look=b.styles(cells=b.cell_format()),
        parts={"xl/metadata.bin": metadata},
        more=(("rId92", "sheetMetadata", "metadata.bin"),),
    )
    with opened(data) as wb:
        (found,) = wb[0].cells()
        assert (found.row, found.column, found.style, found.cm, found.phonetic) == (
            3,
            4,
            1,
            1,
            True,
        )
        assert wb.cell_metadata.dynamic_arrays == {1}


def test_names_of_a_sheet_and_of_the_workbook():
    one = b"\x1e\1\0"
    book = b.workbook(
        ("Data", 0), ("TRUE", 0),
        links=b.record(353) + b.record(357)
        + b.record(362, struct.pack("<I", 1) + struct.pack("<Iii", 0, -2, -2)) + b.record(354),
        names=b.name("Both", one) + b.name("Both", one, scope=0) + b.name("There", one, scope=1),
    )  # fmt: skip
    tokens = [b"\x43" + struct.pack("<I", k) for k in (1, 2, 3)]
    tokens += [b"\x59\0\0" + struct.pack("<I", k) for k in (1, 2, 3)]
    body = b.sheet(b.row(0) + b"".join(b.computed(c, 1.0, t) for c, t in enumerate(tokens)))
    with opened(b.package(body, b.sheet(b""), book=book)) as wb:
        assert [c.formula.text for c in wb[0].cells()] == [
            "[0]!Both", "Both", "'TRUE'!There", "[0]!Both", "Data!Both", "'TRUE'!There"
        ]  # fmt: skip


def test_a_shared_formula_in_blocks():
    """Excel writes one filled down in blocks of 64 rows, each cell naming its block's first."""
    moved = struct.pack("<BIH", 0x4C, 0, 0xFFFF)  # the cell one column to the left
    rows = []
    for r in range(130):
        block = r // 64 * 64
        rows.append(b.row(r) + b.number(0, r) + b.kept_with(1, r, (block, 1)))
        if r == block:
            rows.append(b.record(427, b.box(r, min(r + 63, 129), 1, 1) + b.formula(moved)))
    with opened(b.package(b.sheet(b"".join(rows)))) as wb:
        found = [c.formula for c in wb[0].cells() if c.column == 2]
    assert [(f.text, f.ref, f.si) for f in found if f.text] == [
        ("A1", "B1:B64", 0), ("A65", "B65:B128", 1), ("A129", "B129:B130", 2)
    ]  # fmt: skip
    assert [f.si for f in found] == [r // 64 for r in range(130)]


def test_an_array_formula():
    kept = b.record(426, b.box(0, 1, 0, 0) + b"\x01" + b.formula(b.ref(0, 2) + b"\x1e\x03\x00\x05"))
    data = b.sheet(
        b.row(0) + b.kept_with(0, 1.0, (0, 0)) + kept + b.row(1) + b.kept_with(0, 2.0, (0, 0))
    )
    with opened(b.package(data)) as wb:
        first, second = wb[0].cells()
    assert (first.formula.text, first.formula.kind, first.formula.ref) == ("C1*3", "array", "A1:A2")
    assert first.formula.attributes["aca"] == "1"
    assert "ca" not in first.formula.attributes
    assert (second.value, second.formula) == (2.0, None)


def test_a_data_table():
    table = b.record(428, b.box(1, 3, 1, 1) + struct.pack("<IIIIB", 0, 5, 0, 0, 0))
    both = b.record(428, b.box(1, 3, 2, 3) + struct.pack("<IIIIB", 0, 5, 7, 8, 0x0B))
    data = b.sheet(b.row(1) + b.number(1, 4.0) + table + b.number(2, 5.0) + both)
    with opened(b.package(data)) as wb:
        found = [c.formula.attributes for c in wb[0].cells()]
    assert found == [
        {"t": "dataTable", "ref": "B2:B4", "dt2D": "0", "dtr": "0", "r1": "F1"},
        {"t": "dataTable", "ref": "C2:D4", "dt2D": "1", "dtr": "1", "r1": "F1", "del2": "1",
         "r2": "I8"},
    ]  # fmt: skip


def test_a_data_table_before_its_first_cell():
    """Where Excel writes it."""
    table = b.record(428, b.box(1, 3, 1, 1) + struct.pack("<IIIIB", 0, 5, 0, 0, 0))
    with opened(b.package(b.sheet(b.row(1) + b.number(0, 1.0) + table + b.number(1, 2.0)))) as wb:
        first, second = wb[0].cells()
    assert (first.formula, second.formula.ref) == (None, "B2:B4")
    for after in (b"", b.number(2, 2.0)):
        body = b.sheet(b.row(1) + b.number(0, 1.0) + table + after)
        with (
            opened(b.package(body)) as wb,
            pytest.raises(PackageError, match="a data table before"),
        ):
            list(wb[0].cells())


def test_rich_text_and_phonetic_guides():
    runs = struct.pack("<IHHHH", 2, 2, 1, 4, 0)
    guides = b.text("ab") + struct.pack("<IHHHHH", 1, 0, 1, 2, 1, 0x0A)
    item = b"\x03" + b.text("onetwo") + runs + guides
    data = b.package(
        b.sheet(b.row(0) + b.cell(7, 0, struct.pack("<I", 0))),
        shared=b.strings(item),
        look=b.styles(fonts=b.font("Arial", flags=2, weight=700, scheme=0, height=280)),
    )
    with opened(data) as wb:
        (found,) = wb[0].cells(rich=True)
    assert found.value == "onetwo"
    assert [r.text for r in found.rich.runs] == ["on", "et", "wo"]
    look = [r.font for r in found.rich.runs]
    assert look[0] is None
    assert (look[1].name, look[1].size, look[1].bold, look[1].italic) == ("Arial", 14.0, True, True)
    assert look[2].name == "Calibri"
    assert [(g.text, g.start, g.end) for g in found.rich.phonetic] == [("ab", 1, 3)]


def test_phonetic_guides_as_excel_writes_them():
    """Their font and look once after them all, and none for one over the whole string."""
    several = b"\2" + b.text("abcd") + b.text("xyz") + struct.pack("<I6H", 2, 0, 0, 2, 1, 3, 1)
    whole = b"\2" + b.text("ab") + b.text("xy") + struct.pack("<I", 0)
    look = struct.pack("<HH", 1, 0x3E)
    shared = b.strings(several + look, whole + look, b"\2" + b.text("ab") + b.text("") + look[:0]
                       + struct.pack("<I", 0) + look)  # fmt: skip
    body = b.sheet(b.row(0) + b"".join(b.cell(7, k, struct.pack("<I", k)) for k in range(3)))
    with opened(b.package(body, shared=shared)) as wb:
        first, second, third = (c.rich for c in wb[0].cells(rich=True))
    assert [(p.text, p.start, p.end) for p in first.phonetic] == [("x", 0, 2), ("yz", 3, 4)]
    assert [(p.text, p.start, p.end) for p in second.phonetic] == [("xy", 0, 2)]
    assert second.phonetic_properties.type == "Hiragana"
    assert second.phonetic_properties.alignment == "distributed"
    assert third is None or third.phonetic == ()


# The workbook -----------------------------------------------------------------------------------


def test_sheets_names_and_settings():
    area = struct.pack("<BHIIHH", 0x3B, 0, 0, 3, 0, 1)
    book = b.workbook(
        ("Data & more", 0), ("Off", 1), ("Deep", 2),
        properties=1,
        links=b.record(353) + b.record(357)
        + b.record(362, struct.pack("<I", 1) + struct.pack("<Iii", 0, 0, 0)) + b.record(354),
        names=b.name("_xlfn.XLOOKUP", b.ERROR_NAME, flags=0x2000B)
        + b.name("Block", area, comment="a <note>")
        + b.name("ATable", b"")
        + b.name("Local", b"\x1f" + struct.pack("<d", 3.5), scope=1, flags=1)
        + b.name("Print_Area", area, scope=0, flags=0x20),
    )  # fmt: skip
    empty = b.sheet(b"")
    with opened(b.package(empty, empty, empty, book=book)) as wb:
        assert [(s.name, s.state) for s in wb] == [
            ("Data & more", "visible"), ("Off", "hidden"), ("Deep", "veryHidden")
        ]  # fmt: skip
        assert wb.date1904
        assert wb.calc.calc_id == 191029
        assert [(n.name, n.text, n.sheet, n.hidden) for n in wb.defined_names] == [
            ("Block", "'Data & more'!$A$1:$B$4", None, False),
            ("Local", "3.5", 1, True),
            ("_xlnm.Print_Area", "'Data & more'!$A$1:$B$4", 0, False),
        ]
        assert wb.workbook_part == "xl/workbook.xml"
        assert wb.kind == "workbook"


def test_merges_dimension_and_formats():
    after = b.record(177, struct.pack("<I", 2)) + b.record(176, b.box(0, 1, 0, 2)) + b.record(
        176, b.box(4, 5, 1, 1)) + b.record(178)  # fmt: skip
    look = b.styles(
        fonts=b.font("Arial", weight=700, color=b"\x05\xff\x00\x40\xff\x00\x00\xff", scheme=0),
        formats=b.record(44, struct.pack("<H", 164) + b.text('0.0 "x"')),
        cells=b.cell_format(number=164, font=1, applied=3, bits=0x9010),
    )
    body = b.sheet(b.row(0) + b.number(0, 1.0, 1), after, b.record(148, b.box(0, 0, 0, 0)))
    with opened(b.package(body, look=look)) as wb:
        assert wb[0].merges == ("A1:C2", "B5:B6")
        assert wb[0].dimension == "A1"
        (found,) = wb[0].cells()
        look = wb.styles.cell_formats[found.style]
        assert (look.number_format, look.font.name, look.font.bold) == ('0.0 "x"', "Arial", True)
        assert look.font.color.rgb == "FFFF0000"
        assert look.font.color.tint == pytest.approx(0.5, abs=1e-4)
        assert look.quote_prefix


def styled(**parts) -> xlio.Styles:
    with opened(b.package(b.sheet(b""), look=b.styles(**parts))) as wb:
        return wb.styles


def test_fills():
    theme, window = b.color(3, 4, tint=0.4), b.color(1, 0x41)
    stops = [(b.color(3, 0), 0.0), (b.color(2, rgb="0000FF"), 1.0)]
    found = styled(after=b"".join((
        b.record(603), b.fill(0), b.fill(1, b.color(2, rgb="FFFF00"), window),
        b.fill(14, theme, b.color(1, 13)), b.fill(0x28, stops=stops, angle=45.0),
        b.fill(0x28, stops=stops, path=True, edges=(0.5, 0.5, 0.25, 0.75)), b.record(604),
    ))).fills  # fmt: skip
    assert [f.pattern for f in found[:3]] == ["none", "solid", "lightUp"]
    assert found[0].foreground is found[0].background is None
    assert (found[1].foreground.rgb, found[1].background) == ("FFFFFF00", None)
    assert (found[2].foreground.theme, found[2].background.indexed) == (4, 13)
    assert found[2].foreground.tint == pytest.approx(0.4, abs=1e-4)
    line, path = found[3:]
    assert (line.type, line.degree) == ("linear", 45.0)
    assert [(s.position, s.color.theme, s.color.rgb) for s in line.stops] == [
        (0.0, 0, None), (1.0, None, "FF0000FF")
    ]  # fmt: skip
    assert (path.type, path.left, path.right, path.top, path.bottom) == (
        "path",
        0.5,
        0.5,
        0.25,
        0.75,
    )


def test_borders():
    red = b.color(2, rgb="FF0000")
    (found,) = styled(after=b.border(3, top=(1, red), bottom=(6, b.color(0)), left=(13, red),
                                     diagonal=(7, b.color(3, 5)))).borders  # fmt: skip
    sides = [found.top, found.bottom, found.left, found.right, found.diagonal]
    assert [s.style for s in sides] == ["thin", "double", "slantDashDot", "none", "hair"]
    assert (found.top.color.rgb, found.bottom.color.auto, found.right.color) == (
        "FFFF0000", True, None
    )  # fmt: skip
    assert (found.diagonal_up, found.diagonal_down, found.vertical) == (True, True, None)


def test_alignment_protection_and_named_styles():
    style = b"\x03\0\0\0\x05\0\x1a\0" + b.text("Good")
    level = b"\0\0\0\0\x03\0\x01\x02" + b.text("RowLevel_3")
    bits = 2 | 1 << 3 | 1 << 6 | 1 << 7 | 1 << 8 | 2 << 10 | 1 << 13
    found = styled(cells=b.cell_format(bits=bits, applied=0x24, rotation=45, indent=2, fill=3,
    border=4),
                   after=b.record(619) + b.record(48, style) + b.record(48,
                   level) + b.record(620))  # fmt: skip
    usual, look = found.cell_formats
    assert (usual.alignment, usual.protection) == (None, None)
    a = look.alignment
    assert (a.horizontal, a.vertical, a.text_rotation, a.indent) == ("center", "center", 45, 2)
    assert (a.wrap_text, a.justify_last_line, a.shrink_to_fit, a.reading_order) == (
        True, True, True, 2
    )  # fmt: skip
    assert (look.protection.locked, look.protection.hidden) == (False, True)
    assert (look.fill_id, look.border_id) == (3, 4)
    assert (look.apply_alignment, look.apply_protection, look.apply_font) == (True, True, None)
    assert [(s.name, s.xf_id, s.builtin_id, s.hidden,
    s.custom_builtin) for s in found.cell_styles] == [
        ("Good", 3, 26, False, True), ("RowLevel_3", 0, 1, True, False)
    ]  # fmt: skip


def test_differential_formats():
    blue = b.color(2, rgb="0000FF")
    look = b.differential(
        (0x19, struct.pack("<H", 400)), (0x1C, b"\1"), (0x1D, b"\0"), (0x1A, b"\x22\0"),
        (0x1B, b"\1\0"), (0x24, struct.pack("<I", 210)), (0x18, b"\2\0A\0b\0"), (0x05, blue),
        (0x25, b"\1"), (0x22, b"\2"), (0x23, b"\3"), (0x00, b"\1"), (0x02, blue),
        (0x06, blue + b"\1\0"), (0x0B, blue + b"\7\0"), (0x0D, b"\1"), (0x0F, b"\2"), (0x12,
        b"\3\0"),
        (0x2A, b"\xff\xff"), (0x2B, b"\0"), (0x26, b"\1\x000\0"), (0x29, b"\xa4\0"),
    )  # fmt: skip
    steps = b.differential(
        (0x03, struct.pack("<Iddddd", 0, 90.0, 0, 0, 0, 0)),
        (0x04, b"\0\0" + struct.pack("<d", 0.0) + blue), (0x04, b"\0\0" + struct.pack("<d",
        1.0) + blue),
    )  # fmt: skip
    first, second = styled(after=b.record(505) + look + steps + b.record(506)).differential_formats
    f = first.font
    assert (f.bold, f.italic, f.strike, f.underline, f.vert_align) == (
        False, True, False, "doubleAccounting", "superscript"
    )  # fmt: skip
    assert (f.size, f.name, f.color.rgb, f.scheme, f.charset, f.family) == (
        10.5, "Ab", "FF0000FF", "major", 2, 3
    )  # fmt: skip
    assert (first.fill.pattern, first.fill.foreground, first.fill.background.rgb) == (
        "solid", None, "FF0000FF"
    )  # fmt: skip
    assert (first.border.top.style, first.border.vertical.style, first.border.left) == (
        "thin", "hair", None
    )  # fmt: skip
    assert first.border.diagonal_up
    a = first.alignment
    assert (a.horizontal, a.vertical, a.indent, a.relative_indent) == ("center", None, 3, -1)
    assert (first.protection.locked, first.protection.hidden) == (False, False)
    assert (first.number_format_id, first.number_format) == (164, "0")
    assert (second.fill.degree, [s.position for s in second.fill.stops]) == (90.0, [0.0, 1.0])
    assert (second.font, second.border, second.alignment, second.protection) == (None,) * 4


def test_a_differential_format_written_for_two_versions_is_one():
    def alternate(record: bytes) -> bytes:
        return b.record(37, struct.pack("<HI", 1, 0x0E02)) + record + b.record(38)

    old, new, own = (b.differential((0x1C, bytes([k]))) for k in (0, 1, 0))
    found = styled(after=b.record(505) + alternate(old) + alternate(new) + own + b.record(506))
    assert [d.font.italic for d in found.differential_formats] == [True, False]


def test_table_styles_and_colors():
    head = struct.pack("<I", 1) + b.text("Mine") + b.text(None)
    style = b"\x04\0" + struct.pack("<I", 2) + b.text("Mine")
    look = b.record(505) + b.differential((0x1C, b"\1")) + b.record(506) + b.record(508, head)
    look += b.record(510, style) + b.record(512, struct.pack("<III", 5, 2, 0))
    look += b.record(512, struct.pack("<III", 27, 1, b.NONE)) + b.record(511) + b.record(509)
    look += b.record(473) + b.record(565) + b.record(475, b"\x11\x22\x33\0") + b.record(566)
    look += b.record(569) + b.record(572, b.color(2, rgb="445566")) + b.record(570) + b.record(474)
    found = styled(after=look)
    assert found.table_styles.default_table_style == "Mine"
    (mine,) = found.table_styles.styles
    assert (mine.name, mine.pivot, mine.table) == ("Mine", False, True)
    assert [(e.type, e.size, e.dxf_id) for e in mine.elements] == [
        ("firstRowStripe", 2, 0), ("pageFieldValues", 1, None)
    ]  # fmt: skip
    assert found.indexed_colors == ("00112233",)
    assert [c.rgb for c in found.mru_colors] == ["FF445566"]
    assert found.unparsed == ()


@pytest.mark.parametrize(
    ("record", "message"),
    [
        (b.fill(19), "fill 19"),
        (b.fill(1, b.color(5)), "color of kind 5"),
        (
            b.record(45, struct.pack("<I", 0x28) + b"\0" * 60 + b"\xff" * 4),
            "gradient of 4294967295",
        ),
        (b.border(0, top=(14, b.color(0))), "line 14"),
        (b.differential((0x7F, b"")), "property of type 127"),
        (b.differential((0x1A, b"\5\0")), "property of 5"),
        (b.record(507, b"\0\0\0\0\1\0\x1c\0\3\0"), "shorter than its fields"),
        (b.record(507, b"\0\0\0\0\xff\xff"), "shorter than its fields"),
        (b.record(512, b"\0" * 12), "outside a style"),
        (b.record(47, b"\0" * 16), "outside its list"),
        (b.record(617) + b.cell_format(bits=0x1028) + b.record(618), "alignment 5"),
    ],
)
def test_a_damaged_style(record, message):
    with pytest.raises(PackageError, match=message):
        styled(after=record)


def test_the_package_gives_its_parts_as_an_xlsx_file_has_them():
    data = b.package(b.sheet(b.row(0) + b.number(0, 1.0)), parts={"xl/theme/theme1.xml": b"<a/>"},
                     more=(("rId93", "theme", "theme/theme1.xml"),))  # fmt: skip
    with opened(data) as wb:
        assert sorted(wb.parts) == [
            "[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels", "xl/styles.xml",
            "xl/theme/theme1.xml", "xl/workbook.xml", "xl/worksheets/_rels/sheet1.xml.rels",
            "xl/worksheets/sheet1.xml",
        ]  # fmt: skip
        for part in wb.parts:
            assert wb.parts.size(part) == len(wb.parts.read(part))
        assert wb.parts.content_type("xl/worksheets/sheet1.xml").endswith("worksheet+xml")
        assert wb.parts.read("xl/theme/theme1.xml") == b"<a/>"
    xlio.check(io.BytesIO(data))


def test_a_workbook_part_may_have_any_name():
    data = b.package(
        b.sheet(b""),
        parts={
            "_rels/.rels": b.related(("rId1", "officeDocument", "/xl/Book.BIN")),
            "xl/Book.BIN": b.workbook(("S", 0)),
            "xl/_rels/Book.BIN.rels": b.related(("rId1", "worksheet", "worksheets/sheet1.bin")),
        },
    )
    assert [s.name for s in opened(data)] == ["S"]


def test_a_part_is_found_whatever_the_case_of_its_ascii_letters():
    data = b.package(
        b.sheet(b.row(0) + b.number(0, 1.0)),
        parts={"xl/_rels/workbook.bin.rels": b.related(
            ("rId1", "worksheet", "Worksheets/SHEET1.BIN"), ("rId2", "styles", "styles.bin"))},
    )  # fmt: skip
    with opened(data) as wb:
        assert [c.value for c in wb[0].cells()] == [1.0]
        assert wb.parts.read("XL/Worksheets/sheet1.xml") == wb.parts.read(
            "xl/worksheets/sheet1.xml"
        )


# What is not read -------------------------------------------------------------------------------


def test_what_a_sheet_has_that_is_not_read_is_listed():
    after = b"".join((
        b.record(500), b.record(502), b.record(501), b.record(422), b.record(425), b.record(422),
        b.record(425), b.record(625), b.record(625), b.record(638), b.record(639), b.record(639),
        b.record(640), b.record(643), b.record(644), b.record(644), b.record(644), b.record(645),
        b.record(35, b"\0" * 4), b.record(1100), b.record(35, b"\0" * 4), b.record(36),
        b.record(176), b.record(36), b.record(9999), b.record(535, b"\0" * 66),
    ))  # fmt: skip
    body = b.sheet(b.row(0) + b.number(0, 1.0) + b.row(1), after)
    data = b.package(
        body,
        parts={
            "xl/worksheets/_rels/sheet1.bin.rels": b.related(
                ("rId1", "queryTable", "../queryTable1.bin"), ("rId2", "hyperlink", "https://x.test/"),
                ("rId4", "printerSettings", "../p.bin"),
                ("rId5", "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex",
                 "binaryIndex1.bin"),
            ),
            **dict.fromkeys(("xl/queryTable1.bin", "xl/p.bin", "xl/worksheets/binaryIndex1.bin"),
                            b""),
        },
    )  # fmt: skip
    with opened(data) as wb:
        assert left_out(wb[0].unparsed) == {
            "worksheet/queryTable": 1,
            "worksheet/scenarios": 1, "worksheet/customSheetViews": 2,
            "worksheet/customProperties": 2, "worksheet/oleObjects": 2, "worksheet/controls": 3,
            "worksheet/extLst": 1,
            "worksheet/record": 1,
        }  # fmt: skip
        assert [(r.id, r.target) for r in wb[0].relationships] == [
            ("rId2", "https://x.test/"), ("rId4", "../p.bin")
        ]  # fmt: skip


def test_what_the_workbook_and_the_styles_have_that_is_not_read_is_listed():
    after = b.record(664) + b.record(665) + b.record(666) + b.record(397)
    after += b.record(35, b"\0" * 4) + b.record(1100) + b.record(36)
    book = b.workbook(("S", 0), after=after)
    look = b.record(35, b"\0" * 4) + b.record(1100) + b.record(36) + b.record(9999)
    with opened(b.package(b.sheet(b""), book=book, look=b.styles(after=look))) as wb:
        assert left_out(wb.unparsed) == {
            "workbook/functionGroups": 1, "workbook/customWorkbookViews": 1, "workbook/extLst": 1
        }  # fmt: skip
        assert left_out(wb.styles.unparsed) == {"styleSheet/extLst": 1, "styleSheet/record": 1}


def test_a_formula_that_is_not_read_is_listed_and_its_value_kept():
    command = b"\x42\x00\x05\x80"  # a command of the macro language
    kept = b.record(427, b.box(0, 1, 1, 1) + b.formula(command))
    body = b.sheet(b.row(0) + b.computed(0, 7.0, command) + b.kept_with(1, 8.0, (0, 1)) + kept
                   + b.row(1) + b.kept_with(1, 9.0, (0, 1)))  # fmt: skip
    book = b.workbook(("S", 0), names=b.name("Odd", command) + b.name("Even", b"\x1e\x02\x00"))
    with opened(b.package(body, book=book)) as wb:
        assert [(c.value, c.formula) for c in wb[0].cells()] == [
            (7.0, None),
            (8.0, None),
            (9.0, None),
        ]
        assert left_out(wb[0].unparsed) == {"worksheet/sheetData/row/c/f": 3}
        assert wb[0].unparsed[0].element.get("sqref") == "A1 B1:B2"
        assert [n.name for n in wb.defined_names] == ["Even"]
        assert left_out(wb.unparsed) == {"workbook/definedNames/definedName": 1}


def test_an_extension_that_is_not_read_comes_with_its_record_and_its_uri():
    def later(kind: int) -> bytes:
        return b.record(35, b"\0" * 4) + b.record(kind) + b.record(36)

    after = b"".join(later(kind) for kind in (1169, 9999, 1169, 1103))
    book = b.workbook(("S", 0), after=later(2091))
    look = b.styles(after=later(9998))
    with opened(b.package(b.sheet(b"", after), book=book, look=look)) as wb:
        assert [
            [
                (u.path, *map(u.element.get, ("count", "record", "uri")))
                for u in held
                if u.path.endswith("extLst")
            ]
            for held in (wb[0].unparsed, wb.unparsed, wb.styles.unparsed)
        ] == [
            [
                ("worksheet/extLst", "2", "1169", "{01252117-D84E-4E92-8308-4BE1C098FCBB}"),
                ("worksheet/extLst", "1", "9999", None),
                ("worksheet/extLst", "1", "1103", "{FC87AEE6-9EDD-4A0A-B7FB-166176984837}"),
            ],
            [("workbook/extLst", "1", "2091", "{140A7094-0E35-4892-8432-C4D2E57EDEB5}")],
            [("styleSheet/extLst", "1", "9998", None)],
        ]


def test_the_cells_listed_are_bounded_and_all_are_counted(monkeypatch):
    monkeypatch.setattr(NotRead, "MOST_RANGES", 2)
    out = NotRead("worksheet")
    for row, column in ((0, 0), (0, 2), (0, 4), (1, 0), (1, 4)):
        out.add_cell("f", row, column)
    assert 'count="5" sqref="A1:A2 C1"' in out.xml()


def test_the_format_is_told_by_the_content(tmp_path):
    named = tmp_path / "binary.xlsx"
    named.write_bytes(b.package(b.sheet(b"")))
    with xlio.open(named) as wb:
        assert wb.format == "xlsb"
        with zipfile.ZipFile(tmp_path / "xml.xlsb", "w") as out:
            for part in wb.parts:
                out.writestr(part, wb.parts.read(part))
    with xlio.open(tmp_path / "xml.xlsb") as wb:
        assert wb.format == "xlsx"
    with xlio.read_csv(io.BytesIO(b"1,2")) as wb:
        assert wb.format == "xlsx"


def test_nothing_is_listed_of_a_sheet_that_has_nothing_more():
    with opened(b.package(b.sheet(b.row(0) + b.number(0, 1.0)))) as wb:
        assert wb[0].unparsed == ()
        assert left_out(wb.unparsed) == {}
        assert wb.styles.unparsed == ()


# Refused ----------------------------------------------------------------------------------------


def test_a_binary_workbook_is_not_edited_or_patched(tmp_path):
    source = tmp_path / "a.xlsb"
    source.write_bytes(b.package(b.sheet(b.row(0) + b.number(0, 1.0))))
    with (
        pytest.raises(PackageError, match=r"\.xlsb.*reads.*does not change"),
        xlio.edit.open(source),
    ):
        pass
    with pytest.raises(PackageError, match=r"\.xlsb.*does not change"):
        xlio.patch(source, tmp_path / "b.xlsx", full_calc_on_load=True)
    assert not (tmp_path / "b.xlsx").exists()


@pytest.mark.parametrize(
    ("body", "message"),
    [
        (b.sheet(b.number(0, 1.0)), "a cell in no row"),
        (b.sheet(b"", b.row(0)), "outside the sheet's cells"),
        (b.sheet(b.row(1_048_576)), "row 1048577 is off the sheet"),
        (b.sheet(b.row(0) + b.number(16_384, 1.0)), "column 16385 is off the sheet"),
        (b.sheet(b.row(0) + b.number(0, float("nan"))), "a number that is not finite"),
        (b.sheet(b.row(0) + b.cell(3, 0, b"\x63")), "error 99"),
        (b.sheet(b.row(0) + b.cell(7, 0, b"\0\0\0\0")), "no shared string"),
        (b.sheet(b.row(0) + b.number(0, 1.0, 9)), "past its table"),
        (b.sheet(b.row(0) + b.kept_with(0, 1.0, (0, 0))), "a cell that holds none"),
        (b.sheet(b.row(0) + b.record(427, b.box(0, 0, 0, 0) + b.formula(b"\x16"))),
         "after none of"),
        (b.sheet(b.row(0) + b.computed(0, 1.0, b"\x03")), "shorter than what it holds"),
        (b.sheet(b.row(0) + b.computed(0, 1.0, b"")), "a formula of 0 bytes"),
        (b.sheet(b.row(0) + b.computed(0, 1.0, b"\x43" + b"\x01\0\0\0")),
         "name 1, which there is not"),
        (b.sheet(b.row(0) + b.computed(0, 1.0, b"\x5a" + b"\0" * 8)), "link 0, which there is not"),
        (b.sheet(b"", b.record(176, b.box(0, 1, 0, 1))), "outside the list"),
        (b.sheet(b"", b.record(177) + b.record(176, b.box(1, 0, 0, 1))), "a range off the sheet"),
        (b.sheet(b"", b.record(500)), "ends before the sheet does"),
        (b.record(129) + b.record(145) + b.record(146), "ends before the sheet does"),
        (b.sheet(b.record(146)), "the cells end before they start"),
    ],
)  # fmt: skip
def test_a_damaged_sheet(body, message):
    with opened(b.package(body)) as wb, pytest.raises(PackageError, match=message):
        list(wb[0].cells()), wb[0].merges


def test_limits_count_what_is_read_and_what_it_becomes():
    long = b.text("n" * 255)
    book = b.workbook(("S", 0), names=b.record(
        39, struct.pack("<IBI", 0, 0,
        b.NONE) + long + b.formula(b"\x1e\0\0") + b.text(None)))  # fmt: skip
    one = b"\x43\x01\0\0\0"
    tokens = one * 200 + b"\x42\xc8\x04\0"  # SUM of the name, 200 times: 1 KB that says 51 KB
    body = b.sheet(b.row(0) + b"".join(b.computed(c, 0.0, tokens) for c in range(40)))
    data = b.package(body, book=book)
    assert len(body) < 60_000
    with opened(data) as wb:
        assert sum(len(c.formula.text) for c in wb[0].cells()) > 2_000_000
    for limits, message in (
        (xlio.ReadLimits(max_part_bytes=1_000_000), r"sheet1\.xml: more than 1000000 bytes"),
        (xlio.ReadLimits(max_total_bytes=1_000_000), "in all"),
    ):
        with opened(data, limits) as wb, pytest.raises(xlio.LimitError, match=message):
            list(wb[0].cells())
    with opened(data, xlio.ReadLimits(max_cells=39)) as wb, pytest.raises(xlio.LimitError):
        list(wb[0].cells())
