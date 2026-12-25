"""Binary workbooks cut short and altered: each reads, or is refused as a package is.

A workbook that holds every record xlio converts is damaged one record at a time. Nothing may
come out but a value or a ``PackageError``, within the watchdog's memory and time.
"""

from __future__ import annotations

import io
import struct
import zipfile

import pytest

import xlio
from tests import biff12 as b
from tests.watchdog import bounded
from xlio import PackageError
from xlio._binary._records import MAX_RECORD, records


def _look() -> bytes:
    """The styles' further records: fills, borders, named styles, formats, table styles, colors."""
    blue = b.color(2, rgb="0000FF")
    real = struct.pack("<d", 0.5)
    formats = b.differential(
        (0x00, b"\1"), (0x01, blue), (0x02, blue), (0x05, blue), (0x06, blue + b"\1\0"), (0x0D,
        b"\1"),
        (0x0E, b"\1"), (0x0F, b"\2"), (0x12, b"\3\0"), (0x17, b"\1"), (0x18, b"\1\0A\0"),
        (0x19, b"\xbc\2"), (0x1A, b"\1\0"), (0x1B, b"\1\0"), (0x1C, b"\1"), (0x22, b"\1"), (0x23,
        b"\1"),
        (0x24, b"\xdc\0\0\0"), (0x25, b"\1"), (0x26, b"\1\0A\0"), (0x29, b"\xa4\0"), (0x2A,
        b"\1\0"),
        (0x2B, b"\0"), (0x2C, b"\1"),
    ) + b.differential((0x03, b"\0" * 4 + real * 5), (0x04, b"\0\0" + real + blue))  # fmt: skip
    return b"".join((
        b.record(603), b.fill(3, blue, blue), b.fill(0x28, stops=[(blue, 0.0), (blue, 1.0)]),
        b.record(604), b.record(613), b.border(1, top=(1, blue)), b.record(614), b.record(619),
        b.record(48, b"\0" * 4 + b"\1\0\1\2" + b.text("Level")), b.record(620), b.record(505),
        formats,
        b.record(506), b.record(508, struct.pack("<I", 1) + b.text("T") + b.text(None)),
        b.record(510, b"\6\0" + struct.pack("<I", 1) + b.text("T")),
        b.record(512, struct.pack("<III", 5, 2, 0)), b.record(511), b.record(509), b.record(473),
        b.record(565), b.record(475, b"\1\2\3\0"), b.record(566), b.record(569), b.record(572,
        blue),
        b.record(570), b.record(474),
    ))  # fmt: skip


def _layout() -> tuple[bytes, bytes, bytes]:
    """The records of a sheet's layout, before its cells and after, and the workbook's."""
    pane = b.record(151, struct.pack("<ddIIIB", 1.0, 2.0, 2, 1, 0, 2))
    before = b.sheet_properties(0x5021, b.color(2, rgb="0000FF"), "Code")
    before += b.record(148, b.box(0, 5, 0, 9))
    before += b.views(
        b.view(pane, b.selected(0, 3, 3, b.box(3, 4, 3, 3), b.box(9, 9, 0, 0)), kind=2,
               flags=0x43, top=(1, 1), grid=5, zooms=(75, 80, 85, 90)))  # fmt: skip
    before += b.usual(310, width=2560, base=9, flags=0xF, levels=(1, 2))
    before += b.columns((0, 1, 2600, 1, 0x1207), (3, 3, 0, 0, 1))
    hashed = b.iso(b"hash")
    flags = struct.pack("<16I", 1, *[0, 1] * 7, 0)
    named = struct.pack("<I", 1) + b.box(0, 1, 0, 1) + b.text("Open")
    after = b.record(678, struct.pack("<I", 9) + flags + hashed) + b.protected()
    after += b.record(680, struct.pack("<I", 9) + named + b"\2\0\0\0ab" + hashed)
    after += b.record(536, b"\0\0" + named + b"\0" * 4)
    after += b.record(536, b"\x1a\xcc" + named + b"\0" * 4)
    after += b.record(477, b"\x0f\0") + b.record(476, struct.pack("<6d", *[0.5] * 6))
    after += b.record(
        478, struct.pack("<5IiIIH", 9, 80, 300, 300, 2, -1, 2, 0, 0x3BB) + b.text("rId1")
    )
    headers = b"".join(b.text(t) for t in ("&Ca", None, "b", "", "c", "d"))
    after += b.record(479, b"\3\0" + headers) + b.record(480)
    for kind in (392, 394):
        after += b.record(kind, b"\1\0\0\0" * 2)
        after += b.record(396, struct.pack("<5I", 5, 1, 9, 1, 1)) + b.record(kind + 1)
    windows = b.record(677, struct.pack("<IIH", 9, 9, 7) + hashed * 2)
    windows += b.record(534, struct.pack("<HHH", 1, 2, 7)) + b.record(135)
    windows += b.record(158, struct.pack("<iiIIIIIB", -5, 5, 900, 800, 500, 0, 0, 0x07))
    return before, after, windows + b.record(136)


def _rules() -> bytes:
    """Conditional formats of both versions, validations of both, hyperlinks."""
    one, two = b"\x1e\1\0", b.ref(0, 0)
    where, guid = b.box(4, 8, 3, 3) + b.box(0, 0, 0, 0), bytes(range(16))
    red = b.color(2, rgb="FF0000")
    later = b"\0" * 4
    joined = b.record(35, later) + b.record(1146, later + guid) + b.record(36)
    scale = b.record(469) + b.value(2) + b.value(7, formula=two) + b.record(564, red) * 2
    bar = b.record(467, b"\5\x50\0") + b.value(1, -1.5) + b.value(3) + b.record(564, red)
    icons = b.record(465, struct.pack("<IH", 8, 6)) + b.value(4, 33, above=True)
    out = b.formats(
        where, b.rule(0, value=1, formulas=(one, two)), b.rule(8, words="a", formulas=(two,)),
        b.rule(15, formulas=(one,)), b.rule(5, value=5, flags=0x18), b.rule(30, flags=4),
        b.rule(2, inside=scale + b.record(470)), b.rule(3, inside=bar + b.record(468) + joined),
        b.rule(4, inside=icons + b.record(466)),
    )  # fmt: skip
    texts = ("t", "u", None, "")
    out += b.record(573, b"\1\0" + b"\1\0\0\0" * 4) + b.check(0x11C1411, where, texts, one, two)
    out += b.record(574) + b.record(494, where[:16] + b"".join(b.text(t) for t in "abcd"))
    colors = b.record(1055, later + red)
    bar = b.record(1051, later + b"\5\x50\0\1\1\x0d\0") + b.value14(8)
    bar += b.value14(7, formula=two) + colors * 5 + b.record(1156)
    icons = b.record(1052, later + struct.pack("<IH", 17, 7)) + b.value14(4, 33, above=True)
    icons += b.record(1112, later + struct.pack("<II", 19, 4)) + b.record(1155)
    scale = b.record(1157) + b.value14(2) + colors + b.record(1158)
    look = b"\0" * 6 + struct.pack("<HHHHH", 0, 1, 0x19, 6, 700)
    look = b.record(505, later) + b.record(507, look) + b.record(506)
    out += b.extension(b.formats14(
        where, b.rule14(3, priority=-1, guid=guid, inside=bar), b.rule14(4, inside=icons),
        b.rule14(2, inside=scale), b.rule14(8, words="a", formulas=(one, two), inside=look),
    ))  # fmt: skip
    announced = struct.pack("<IIII", 6, 1, 2, 2) + where + struct.pack("<I", 2)
    announced += b"".join(struct.pack("<III", 2, len(t), 0) + t for t in (one, two))
    held = struct.pack("<I", 0x3101411) + b"".join(b.text(t) for t in texts)
    out += b.record(35, later) + b.record(1054, later + b"\1\0" + b"\1\0\0\0" * 4)
    return out + b.record(1053, announced + held) + b.record(1154) + b.record(36)


def whole() -> dict[str, bytes]:
    """A workbook's parts, with every record that is converted and most kinds of token."""
    area = struct.pack("<BHIIHH", 0x3B, 0, 0, 3, 0, 1)
    far = struct.pack("<BHIIHH", 0x3B, 1, 0, 3, 0, 1)
    column = b"\x18\x19" + struct.pack("<HHIHH", 0, 1, 7, 1, 0)
    links = b"".join((
        b.record(353), b.record(357), b.record(355, b.text("rId80")), b.record(667),
        b.record(361, b.text("ADDIN")), b.record(358), b.record(361, b.text("Here")),
        b.record(362, struct.pack("<I", 4) + struct.pack("<Iii", 0, 0, 0)
                 + struct.pack("<Iii", 1, 0, 0) + struct.pack("<Iii", 2, -2, -2)
                 + struct.pack("<Iii", 1, -2, -2)),
        b.record(354),
    ))  # fmt: skip
    names = (
        b.name("_xlfn.XLOOKUP", b.ERROR_NAME, flags=0x2000B)
        + b.name("Block", area, comment="note") + b.name("Local", area, scope=0)
        + b.name("Mac", area, flags=8)
    )  # fmt: skip
    call = b"\x23\x01\0\0\0" + b.ref(0, 1) + b"\x42\x02\xff\0"
    array = struct.pack("<II", 1, 2) + b"\0" + struct.pack("<d", 1.0) + b"\x01\x01\0x\0"
    moved = struct.pack("<BIH", 0x4C, 0xFFFFFFFF, 0xC001)
    kept = b.record(427, b.box(1, 2, 0, 0) + b.formula(moved))
    several = b.record(426, b.box(1, 2, 1, 1) + b"\0" + b.formula(area))
    first = b"".join((
        b.row(0), b.cell(1, 0, style=1), b.cell(2, 1, struct.pack("<I", 7)), b.cell(3, 2, b"\x07"),
        b.cell(4, 3, b"\x01"), b.number(4, 1.5), b.cell(6, 5, b.text("inline")),
        b.cell(7, 6, struct.pack("<I", 1)), b.cell(62, 7, b"\0" + b.text("rich")),
        b.cell(8, 8, b.text("t") + b"\0\0" + b.formula(call)), b.computed(9, 1.0, far),
        b.cell(10, 10, b"\1\0\0" + b.formula(b"\x17\x02\0a\0b\0")),
        b.cell(11, 11, b"\x2a\0\0" + b.formula(b"\x43\x03\0\0\0")),
        b.computed(12, 1.0, b"\x60" + b"\0" * 14, array), b.computed(13, 1.0, column),
        b.computed(14, 1.0, b"\x59\x02\0\x01\0\0\0" + b.ref(0, 0) + b"\x42\x02\xff\0"),
        b.computed(15, 1.0, b"\x59\x03\0\x01\0\0\0"),
        b.record(49, struct.pack("<I", 1)), b.number(16, 2.0),
    ))  # fmt: skip
    second = b"".join((
        b.row(1), b.kept_with(0, 1.0, (1, 0)), kept, b.kept_with(1, 1.0, (1, 1)), several,
        b.number(2, 1.0), b.record(428, b.box(1, 2, 2, 2) + struct.pack("<IIIIB", 0, 5, 0, 6, 3)),
        b.row(2), b.kept_with(0, 1.0, (1, 0)), b.kept_with(1, 1.0, (1, 1)),
    ))  # fmt: skip
    after = b.record(177, struct.pack("<I", 1)) + b.record(176, b.box(4, 5, 0, 1)) + b.record(178)
    sheet = b.sheet(first + second, after)
    rich = b"\x03" + b.text("onetwo") + struct.pack("<IHHHH", 2, 2, 1, 4, 0)
    rich += b.text("ab") + struct.pack("<IHHHHH", 1, 0, 1, 2, 1, 0x0A)
    look = b.styles(
        fonts=b.font("Arial"), formats=b.record(44, struct.pack("<H", 164) + b.text("0.0")),
        cells=b.record(37, struct.pack("<HIH", 1, 15, 0)[:6]) + b.record(38)
        + b.cell_format(number=164, font=1, applied=3), after=_look(),
    )  # fmt: skip
    metadata = b"".join((
        b.record(332), b.record(334, struct.pack("<I", 2)),
        b.record(335, struct.pack("<II", 0, 0) + b.text("XLDAPR")),
        b.record(335, struct.pack("<II", 0, 0) + b.text("XLRICHVALUE")), b.record(336),
        b.record(339, struct.pack("<I", 1) + b.text("XLDAPR")), b.record(52), b.record(35,
        b"\0" * 4),
        b.record(4096), b.record(4097, b"\1\0"), b.record(36), b.record(53), b.record(340),
        b.record(339, struct.pack("<I", 1) + b.text("XLRICHVALUE")), b.record(52),
        b.record(5002), b.record(5003, b"\0" * 8), b.record(53), b.record(340),
        b.record(337, struct.pack("<II", 1, 1)), b.record(51, struct.pack("<III", 1, 1, 0)),
        b.record(338), b.record(333),
    ))  # fmt: skip
    external = b.record(360, b"\0\0" + b.text("rId1") + b.text(None))
    external += b.record(359, struct.pack("<I", 1) + b.text("Far")) + b.record(577, b.text("Name"))
    listed = b.record(
        343, b"\0" * 20 + struct.pack("<I", 7) + b"\0" * 40 + b.text(None) + b.text("T")
    )
    for column_name in ("k", "v"):
        listed += b.record(347, b"\0" * 24 + b.text(None) + b.text(column_name))
    data = b.package(
        sheet,
        book=b.workbook(("S", 0), links=links, names=names),
        shared=b.strings(b.plain("one"), rich),
        look=look,
        parts={
            "xl/externalLinks/externalLink1.bin": external + b.record(588),
            "xl/tables/table1.bin": listed + b.record(344),
            "xl/metadata.bin": metadata,
            "xl/worksheets/_rels/sheet1.bin.rels": b.related(
                ("rId1", "table", "../tables/table1.bin")),
        },
        more=(("rId80", "externalLink", "externalLinks/externalLink1.bin"),
              ("rId81", "sheetMetadata", "metadata.bin")),
    )  # fmt: skip
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n: z.read(n) for n in z.namelist()}


def _beside() -> dict[str, bytes]:
    """The parts beside a sheet: a table, notes, and a link to another workbook."""
    one, later = b"\x1e\1\0", b"\0" * 4
    values = b.column_filter(0, b.record(165, b"\1" + b"\0" * 7), b.record(167, b.text("a")),
                             b.record(175, struct.pack("<HHIHHHHII", 2024, 3, 5, 7, 8, 9, 0, 0, 5)),
                             b.record(166), flags=3)  # fmt: skip
    compared = b.column_filter(1, b.record(172, b"\1\0\0\0"),
                               b.record(174, b"\4\6" + struct.pack("<d", 7.5)),
                               b.record(174, b"\6\5" + b"\0" * 8 + b.text("*")),
                               b.record(174, b"\x08\2\1" + b"\0" * 7), b.record(173))  # fmt: skip
    others = [b.record(168, struct.pack("<II", 1, 0)), b.record(169, struct.pack("<II", 3, 1)),
              b.record(170, b"\7" + struct.pack("<dd", 5, 8)),
              b.record(171, struct.pack("<IBdd", 9, 1, 2.5, 3))]  # fmt: skip
    sort = b.sorted_by(b.key(0, words="x,y"), b.key(1, flags=3, by=(1, 0)),
                       b.key(2, flags=6, by=(3, 1)), flags=7)  # fmt: skip
    filtered = b.filtered(values, compared, *(b.column_filter(2, o) for o in others), sort=sort)
    columns = b.table_columns(
        b.table_column(1, "a", total=6, looks=(0, 0, 0)),
        b.table_column(2, "b", b.record(351, b"\0" + b.formula(one)),
                       b.record(352, b"\2" + b.formula(one)), total=9, label="L"),
    )  # fmt: skip
    ending = b.record(513, b"\x0f\0" + b.text("Mine"))
    ending += b.record(35, later) + b.record(1111, later + b.text("A") + b.text("B")) + b.record(36)
    rich = b"\1" + b.text("Ann: hi") + struct.pack("<IHHHH", 2, 0, 0, 5, 0)
    names = b"".join((
        b.record(577, b.text("Cell")),
        b.record(585, struct.pack("<IBhhHH", 9, 0x3A, 0, 0, 1, 1)),
        b.record(586, struct.pack("<HIB", 0, 1, 0)), b.record(587), b.record(577, b.text("Area")),
        b.record(585, struct.pack("<IBhhHHHH", 13, 0x3B, 0, 1, 0, 8, 0xC000, 2)), b.record(587),
    ))  # fmt: skip
    cells = b"".join((
        b.record(363, struct.pack("<IB", 0, 1)), b.record(366, struct.pack("<I", 2)),
        b.record(367, struct.pack("<I", 0)), b.record(368, struct.pack("<Id", 1, 1.5)),
        b.record(369, struct.pack("<IB", 2, 1)), b.record(370, struct.pack("<IB", 3, 0x2A)),
        b.record(472, struct.pack("<I", 4)), b.record(371, struct.pack("<I", 4) + b.text("a")),
        b.record(364),
    ))  # fmt: skip
    link = b.record(360, b"\0\0" + b.text("rId1") + b.text(None))
    link += b.record(359, struct.pack("<I", 2) + b.text("One") + b.text("Two"))
    return {
        "xl/tables/table1.bin": b.table(filtered, columns, ending, totals=1, flags=0x1F,
                                        looks=(0, 0, 0, 0, 0, 0)),
        "xl/comments1.bin": b.notes(("Ann", "Ben"), b.note(0, 1, rich, 1), b.note(1, 1, rich)),
        "xl/externalLinks/externalLink1.bin": link + names + cells + b.record(588),
        "xl/worksheets/_rels/sheet1.bin.rels": b.related(
            ("rId1", "table", "../tables/table1.bin"), ("rId2", "comments", "../comments1.bin")),
        "xl/externalLinks/_rels/externalLink1.bin.rels": b.related(
            ("rId1", "externalLinkPath", "https://x.test/b.xlsx")),
    }  # fmt: skip


def _small() -> bytes:
    """What stands alone after a sheet's cells, its filter, its sort and its sparklines."""
    later = b"\0" * 4
    group = struct.pack("<IH", 0, 0x93FB) + b.color(2, rgb="FF0000") * 8
    group += struct.pack("<dddI", 9, -5, 2.25, 1)
    lines = b.record(1056) + b.record(1043, struct.pack("<IIII", 2, 1, 2, 1) + b.box(0, 0, 1, 1))
    return b"".join((
        b.record(663, b"\1"), b.filtered(b.column_filter(0)), b.sorted_by(b.key(0)),
        b.record(537, struct.pack("<HII", 0, 2, 3)), b.record(605),
        b.record(607, struct.pack("<II", 4, 1)), b.record(606), b.record(648),
        b.record(649, struct.pack("<II", 0x1FF, 1) + b.box(0, 1, 0, 0)), b.record(650),
        b.record(660, struct.pack("<I", 1)), b.record(661, b.text("rId1")), b.record(662),
        b.record(35, later), b.record(1058, later), b.record(1041, group), lines, b.record(1057),
        b.record(1042), b.record(1059), b.record(36),
    ))  # fmt: skip


def _shown() -> bytes:
    """The styles of slicers and timelines, with their formats."""
    later = b"\0" * 4
    look = b"\0" * 6 + struct.pack("<HHHHH", 0, 1, 0x19, 6, 700)
    out = b""
    for first, last, held in (
        (1131, 1132, (1142, 1128, 1144, 1130, 1145, 1129, 1143)),
        (2096, 2097, (2098, 2093, 2100, 2095, 2101, 2094, 2099)),
    ):
        data = {held[0]: later + b.text("U"), held[1]: later + b.text("M"),
                held[3]: later + struct.pack("<II", 30 if first == 1131 else 40, 0)}  # fmt: skip
        inside = b"".join(b.record(k, data.get(k, b"")) for k in held)
        out += b.record(35, later) + b.record(first) + inside + b.record(last) + b.record(36)
    for first, last, kind in ((1172, 1173, 1171), (2103, 2104, 2102)):
        out += b.record(35, later) + b.record(first) + b.record(kind, look) + b.record(last)
        out += b.record(36)
    return out


def rules() -> dict[str, bytes]:
    """A second workbook: a sheet's layout, its rules, and the workbook's windows."""
    before, after, windows = _layout()
    merged = b.record(177, struct.pack("<I", 1)) + b.record(176, b.box(4, 5, 0, 1))
    row = b.row(0, b"\3\x7b\1") + b.number(0, 1.0)
    after += merged + b.record(178) + _rules() + _small()
    later = b"\0" * 4
    windows += b.record(676, struct.pack("<IH", 9, 1) + b.text("Ann") + b.iso(b"hash"))
    windows += b.record(548, struct.pack("<HH", 1, 1) + b.text("Ann"))
    windows += b.record(549, b.box(0, 1, 0, 1)) + b.record(35, later) + b.record(5095)
    windows += b.record(5097, later + b.text("feature")) + b.record(5096) + b.record(36)
    links = b.record(353) + b.record(355, b.text("rId80")) + b.record(354)
    data = b.package(
        b.sheet(row, after, before),
        look=b.styles(cells=b.cell_format(), fonts=b.font("Arial"), after=_shown()),
        book=b.workbook(("S", 0), links=links, after=windows), parts=_beside(),
        more=(("rId80", "externalLink", "externalLinks/externalLink1.bin"),),
    )  # fmt: skip
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n: z.read(n) for n in z.namelist()}


def read_all(parts: dict[str, bytes]) -> xlio.Workbook:
    """Everything of the workbook that comes from a converted part."""
    wb = xlio.open(io.BytesIO(b.packed(parts)), limits=xlio.ReadLimits.UNTRUSTED)
    _ = wb.views, wb.protection
    _ = wb.styles, wb.unparsed, wb.cell_metadata, wb.defined_names, wb.rich_strings
    for part in wb.external_links:
        wb.parts.xml(part)
    for sheet in wb.sheets:
        _ = sheet.unparsed, sheet.merges, sheet.views, sheet.relationships
        _ = sheet.page_setup, sheet.protection, sheet.row_breaks, sheet.rows, sheet.columns
        _ = sheet.autofilter, sheet.sort_state, sheet.tables, sheet.comments, sheet.sparkline_groups
        _ = sheet.conditional_formats, sheet.data_validations, sheet.hyperlinks
        for _ in sheet.cells(rich=True):
            pass
        for _ in sheet.formulas():
            pass
    return wb


PARTS = [(whole, n) for n in sorted(whole()) if n.endswith(".bin")]
PARTS += [(rules, n) for n in sorted(rules()) if n.endswith(".bin")]
damaged = pytest.mark.parametrize(
    ("book", "part"), PARTS, ids=[f"{make.__name__}-{n[3:-4]}" for make, n in PARTS]
)


def split(data: bytes) -> list[tuple[int, bytes]]:
    return list(records(io.BytesIO(data), "part"))


def test_the_workbook_reads_whole_before_it_is_damaged():
    wb = read_all(whole())
    formulas = [c.formula.text for c in wb[0].cells() if c.formula and c.formula.text]
    assert formulas == [
        "_xlfn.XLOOKUP(B1)", "[1]Far!$A$1:$B$4", '"ab"', "Local", '{1,"x"}', "T[v]", "ADDIN(A1)",
        "[1]!Name", "B1", "S!$A$1:$B$4",
    ]  # fmt: skip
    assert wb.cell_metadata.dynamic_arrays == {1}
    sheet = read_all(rules())[0]
    base, own = sheet.conditional_formats
    assert (len(base.rules), len(own.rules)) == (8, 3)
    assert base.rules[6].x14 is not None
    assert (len(sheet.data_validations), len(sheet.hyperlinks)) == (2, 1)
    assert (len(sheet.tables), len(sheet.comments), len(sheet.sparkline_groups)) == (1, 2, 1)
    assert len(sheet.tables[0].autofilter.columns) == 6
    assert (len(sheet.views), len(sheet.columns), len(sheet.row_breaks)) == (1, 2, 1)


def outcome(parts: dict[str, bytes]) -> str:
    try:
        read_all(parts)
    except PackageError:
        return "refused"
    return "read"


@damaged
@bounded
def test_a_part_cut_short(book, part):
    parts = book()
    data = parts[part]
    # an external workbook's part and a table's are read for the names they hold, to their end
    names_only = book is whole and ("external" in part or "table" in part)
    for end in range(len(data)):
        found = outcome({**parts, part: data[:end]})
        assert found == "refused" or names_only, end


@damaged
@bounded
def test_a_record_cut_short_or_emptied(book, part):
    parts = book()
    held = split(parts[part])
    refused = 0
    for k, (kind, data) in enumerate(held):
        for size in range(len(data)):
            changed = [*held[:k], (kind, data[:size]), *held[k + 1 :]]
            body = b"".join(b.record(*r) for r in changed)
            refused += outcome({**parts, part: body}) == "refused"
    assert refused


@pytest.mark.parametrize("share", range(4))  # a quarter of the records each
@damaged
@bounded
def test_a_record_with_a_byte_altered(book, part, share):
    parts = book()
    held = split(parts[part])
    for k, (kind, data) in list(enumerate(held))[share::4]:
        for at in range(len(data)):
            for value in (0x00, 0x7F, 0xFF, data[at] ^ 0x01, data[at] ^ 0x80):
                if value == data[at]:
                    continue
                altered = data[:at] + bytes([value]) + data[at + 1 :]
                changed = [*held[:k], (kind, altered), *held[k + 1 :]]
                outcome({**parts, part: b"".join(b.record(*r) for r in changed)})


@damaged
@bounded
def test_a_record_left_out_given_twice_or_of_another_type(book, part):
    parts = book()
    held = split(parts[part])
    for k, (kind, data) in enumerate(held):
        for instead in (
            [], [held[k]] * 2, [(kind ^ 1, data)], [(kind + 1, data)], [(0, data)], [(35, data)],
            [(16_383, data)], [*held[k : k + 2][::-1]],
        ):  # fmt: skip
            rest = (
                held[k + 2 :]
                if instead and instead[0] is not held[k] and len(instead) == 2
                else held[k + 1 :]
            )
            changed = [*held[:k], *instead, *rest]
            outcome({**parts, part: b"".join(b.record(*r) for r in changed)})


@bounded
def test_sizes_a_record_only_claims():
    for book, part in PARTS:
        parts = book()
        for head in (
            b"\x01\xff\xff\xff\x7f",
            b"\x27\x80\x80\x80\x08",
            b"\x01\xff\xff\xff\xff",
            b"\x81",
        ):
            for at in (0, len(parts[part]) // 2):
                body = parts[part][:at] + head + parts[part][at:]
                outcome({**parts, part: body})
    parts = whole()
    sheet = parts["xl/worksheets/sheet1.bin"]
    long = sheet[:3] + b"\x93\x01\xff\xff\xff\x7f" + b"\0" * (MAX_RECORD + 9)
    with pytest.raises(PackageError, match="longer than any there is"):
        read_all({**parts, "xl/worksheets/sheet1.bin": long})


@bounded
def test_a_part_of_empty_records_is_read_in_little_memory():
    """32 MiB of records that say nothing: what they cost is time, by the byte."""
    parts = whole()
    many = b.record(1024) * (8 << 20 >> 2) + b.sheet(b.row(0) + b.number(0, 1.0))[3:]
    wb = read_all({**parts, "xl/worksheets/sheet1.bin": b.record(129) + many})
    assert [c.value for c in wb[0].cells()] == [1.0]
