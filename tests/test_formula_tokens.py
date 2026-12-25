"""A parsed formula's tokens as text, in the layouts of both binary formats."""

from __future__ import annotations

import struct

import pytest

from tests.watchdog import bounded
from xlio import PackageError
from xlio._binary._functions import ARGUMENTS, FUNCTIONS
from xlio._binary._tokens import BIFF8, BIFF12, MAX_TEXT, Decoder, UnreadError, letters


class Names:
    """A workbook of a few names."""

    def sheets(self, link: int) -> str:
        return ("Data!", "'A b'!", "#REF!")[link]

    def name(self, index: int, sheet: int | None) -> str:
        return ("Rate", "_xlfn.XLOOKUP", "_xlfn.IFERROR", "n" * 255)[index - 1]

    def name_elsewhere(self, link: int, index: int, sheet: int | None) -> str:
        return f"[1]!Name{index}"

    def pivot_name(self, index: int) -> str:
        return ("Price", "Region['New York']")[index]

    def table(self, number: int) -> tuple[str, tuple[str, ...]]:
        return "T1", ("k", "it's [#1]", "z")


WIDE, NARROW = Decoder(BIFF12, Names()), Decoder(BIFF8, Names())
ONE, TWO = b"\x1e\x01\x00", b"\x1e\x02\x00"
SPACE = b"\x19\x40"


def cell(row: int, column: int, token: int = 0x44) -> bytes:
    return struct.pack("<BIH", token, row, column)


def area(first: int, last: int, left: int, right: int, token: int = 0x25) -> bytes:
    return struct.pack("<BIIHH", token, first, last, left, right)


def table(flags: int, first: int = 0, last: int = 0) -> bytes:
    return b"\x18\x19" + struct.pack("<HHIHH", 0, flags, 1, first, last)


REL = 0xC000


@pytest.mark.parametrize(
    ("tokens", "expected"),
    [
        (cell(0, 0 | REL), "A1"),
        (cell(1, 27), "$AB$2"),
        (cell(1, 1 | 0x4000), "B$2"),
        (cell(1, 1 | 0x8000), "$B2"),
        (area(0, 9, 0 | REL, 2 | REL), "A1:C10"),
        (area(0, 1_048_575, 0 | 0x4000, 0 | 0x4000), "A:A"),
        (area(0, 1_048_575, 0, 2), "$A:$C"),
        (area(1, 1, 0 | 0x8000, 16_383 | 0x8000), "2:2"),
        (area(1, 4, 0, 16_383), "$2:$5"),
        (area(0, 1_048_575, 0, 16_383), "$1:$1048576"),
        (area(0, 1_048_575, 0 | REL, 2 | REL), "A:C"),
        (area(0, 0, 0 | REL, 16_383 | REL), "1:1"),
        (ONE + TWO + b"\x03" + b"\x15" + TWO + b"\x05", "(1+2)*2"),
        (ONE + b"\x13" + b"\x14", "-1%"),
        (ONE + b"\x12", "+1"),
        (ONE + SPACE + b"\0\x01" + TWO + SPACE + b"\0\x02" + b"\x03", "1  + 2"),
        (SPACE + b"\x01\x02" + ONE, "\n\n1"),
        (ONE + SPACE + b"\x02\x01" + SPACE + b"\x04\x02" + b"\x15", " (1  )"),
        (b"\x17\x03\x00" + 'a"b'.encode("utf-16-le"), '"a""b"'),
        (b"\x1c\x2a", "#N/A"),
        (b"\x1d\x01" + b"\x1d\x00" + b"\x0b", "TRUE=FALSE"),
        (b"\x1f" + struct.pack("<d", 0.1), "0.1"),
        (b"\x1f" + struct.pack("<d", 1e20), "100000000000000000000"),
        (b"\x1f" + struct.pack("<d", -1.5e21), "-1.5E+21"),
        (b"\x1f" + struct.pack("<d", 1e15), "1000000000000000"),
        (b"\x1f" + struct.pack("<d", 1.23456789012345e-6), "1.23456789012345E-06"),
        (b"\x1f" + struct.pack("<d", 1.5e-10), "0.00000000015"),
        (ONE + b"\x19\x10\0\0", "SUM(1)"),
        (ONE + SPACE + b"\x04\x01" + b"\x19\x10\0\0", "SUM(1 )"),
        (ONE + SPACE + b"\x04\x01" + b"\x42\x01\x04\0", "SUM(1 )"),
        (ONE + b"\x19\x04\x01\0\0\0\0\0" + TWO + b"\x42\x02\x64\0", "CHOOSE(1,2)"),
        (ONE + b"\x16" + b"\x42\x02\x01\0", "IF(1,)"),
        (b"\x41\x13\0", "PI()"),
        (ONE + TWO + b"\x41\xe0\x01", "IFERROR(1,2)"),
        (b"\x23\x02\0\0\0" + ONE + b"\x42\x02\xff\0", "_xlfn.XLOOKUP(1)"),
        (b"\x23\x03\0\0\0" + ONE + b"\x42\x02\xff\0", "IFERROR(1)"),
        (b"\x23\x01\0\0\0", "Rate"),
        (b"\x59\0\0\x02\0\0\0", "[1]!Name2"),
        (b"\x5a\x01\0" + cell(0, 0)[1:], "'A b'!$A$1"),
        (b"\x5b\0\0" + area(0, 1, 0, 1)[1:], "Data!$A$1:$B$2"),
        (b"\x5c\0\0" + b"\0" * 6, "Data!#REF!"),
        (b"\x5d\0\0" + b"\0" * 12, "Data!#REF!"),
        (b"\x4a" + b"\0" * 6 + b"\x4b" + b"\0" * 12 + b"\x10", "#REF!,#REF!"),
        (b"\x29\x0b\0" + ONE + TWO + b"\x11", "1:2"),
        (b"\x18\x1d\0\0\0\0\x18\x1d\x01\0\0\0\x03", "Price+Region['New York']"),
        (table(0), "T1[]"),
        (table(1, 2), "T1[z]"),
        (table(1, 1), "T1['it''s '['#1']]".replace("['it", "[it")),
        (table(2, 0, 2), "T1[[k]:[z]]"),
        (table(0x10 << 2 | 1, 0), "T1[[#This Row],[k]]"),
        (table(0x06 << 2), "T1[[#Headers],[#Data]]"),
        (table(0x01 << 2), "T1[#All]"),
        (table(0x01 << 2 | 1 | 0x180, 0), "T1[ [#All], [k] ]"),
        (table(0x1000), "#REF!"),
    ],
)  # fmt: skip
def test_tokens(tokens, expected):
    assert WIDE.text(tokens) == expected


def test_array_constants_and_the_areas_of_a_union():
    array = struct.pack("<II", 2, 2) + b"\0" + struct.pack("<d", 1.0) + b"\x01\x01\0x\0"
    array += b"\x02\x01" + b"\x04\x2a\0\0\0"
    union = struct.pack("<I", 1) + b"\0" * 16
    tokens = b"\x26" + b"\0" * 6 + b"\x60" + b"\0" * 14
    assert WIDE.text(tokens, union + array) == '{1,"x";TRUE,#N/A}'


def test_relative_references_count_from_the_cell_and_wrap():
    back = struct.pack("<BiH", 0x4C, -1, 0x3FFF | REL)
    assert WIDE.text(back, base=(4, 1)) == "A4"
    assert WIDE.text(back, base=(0, 0)) == "XFD1048576"
    assert WIDE.text(struct.pack("<BiHiH"[:4], 0x4C, 2, 3), base=(4, 1)) == "$D$3"
    areas = struct.pack("<BiiHH", 0x4D, 0, 1, 0 | REL, 0 | REL)
    assert WIDE.text(areas, base=(4, 1)) == "B5:B6"
    assert WIDE.text(b"\x5a\0\0" + back[1:], elsewhere=(0, 0)) == "Data!XFD1048576"


def test_the_older_format():
    assert NARROW.text(struct.pack("<BHH", 0x44, 4, 1 | REL)) == "B5"
    assert NARROW.text(struct.pack("<BHHHH", 0x25, 0, 65_535, 0, 0)) == "$A:$A"
    assert NARROW.text(struct.pack("<BHHHH", 0x25, 1, 1, 0, 255)) == "$2:$2"
    assert NARROW.text(struct.pack("<BHH", 0x4C, 0xFFFF, 0xFF | REL), base=(4, 1)) == "A4"
    assert NARROW.text(b"\x17\x02\x00a\xe9") == '"a\xe9"'
    assert NARROW.text(b"\x17\x01\x01\x3a\x04") == '"\u043a"'
    array = b"\x01\0\0" + b"\x01" + struct.pack("<d", 2.0) + b"\x02\x01\0\0y"
    assert NARROW.text(b"\x60" + b"\0" * 7, array) == '{2,"y"}'
    array = b"\x02\0\0" + b"\x04\x01" + b"\0" * 7 + b"\x10\x07" + b"\0" * 7 + b"\0" * 9
    assert NARROW.text(b"\x60" + b"\0" * 7, array) == "{TRUE,#DIV/0!,}"
    assert NARROW.text(b"\x26" + b"\0" * 6 + ONE, b"\x01\0" + b"\0" * 8) == "1"


@pytest.mark.parametrize(
    ("tokens", "message"),
    [
        (b"", "0 bytes"),
        (b"\x1e\0\0" * 5462, "16386 bytes"),
        (ONE + ONE, "leaves 2 operands"),
        (b"\x03", "shorter"),
        (b"\x24\0\0", "shorter"),
        (b"\x17\xff\0a\0", "shorter"),
        (b"\x42\x05\x04\0", "shorter"),
        (b"\x42\0\xff\0", "shorter"),
        (ONE + b"\x19\x04\xff\xff", "shorter"),
        (b"\x41\x04\0", "without its count"),
        (b"\x42\0\xff\x01", "which there is not"),
        (b"\x01\0\0\0\0", "points to another"),
        (b"\x3f", "which there is not"),
        (b"\x24" + b"\xff\xff\xff\xff\0\0", "off the sheet"),
        (cell(0, 0, 0x4C), "in a formula of one cell"),
        (table(3), "rows or columns"),
        (table(1, 9), "past the columns"),
        (b"\x60" + b"\0" * 14, "shorter"),
    ],
)
def test_damaged_tokens(tokens, message):
    with pytest.raises(PackageError, match=message):
        WIDE.text(tokens)


@pytest.mark.parametrize(
    "tokens",
    [b"\x42\0\x05\x80", table(0x2000), b"\x1c\x99", b"\x18\x01\0\0\0\0", SPACE + b"\x09\0"],
)
def test_what_is_not_turned_into_text(tokens):
    with pytest.raises(UnreadError):
        WIDE.text(tokens)


@bounded
def test_what_a_formula_costs_is_bounded_by_its_bytes():
    deep = ONE + b"\x15" * 16_381
    assert WIDE.text(deep).startswith("(((")
    assert len(WIDE.text(ONE + (ONE + b"\x03") * 4000)) == 8001
    for dims in ((0xFFFFFFFF, 0xFFFFFFFF), (0xFFFFFFFF, 0), (0, 5), (1 << 31, 1)):
        with pytest.raises(PackageError):
            WIDE.text(b"\x60" + b"\0" * 14, struct.pack("<II", *dims) + b"\x02\x01" * 9)
    with pytest.raises(PackageError):
        WIDE.text(b"\x26" + b"\0" * 6 + ONE, b"\xff" * 4)
    with pytest.raises(PackageError, match=f"more than {MAX_TEXT} characters"):
        WIDE.text((b"\x23\x04\0\0\0" * 200 + b"\x42\xc8\x04\0") * 2 + b"\x03")
    with pytest.raises(PackageError, match=f"more than {MAX_TEXT} characters"):
        WIDE.text((SPACE + b"\0\xff") * 1000 + ONE)


def test_the_functions():
    assert len(FUNCTIONS) == 476
    assert set(ARGUMENTS) < set(FUNCTIONS)
    by_name = {FUNCTIONS[n]: count for n, count in ARGUMENTS.items()}
    assert (by_name["EXACT"], by_name["LENB"], by_name["PERCENTILE"], by_name["CONVERT"]) == (
        2, 1, 2, 3
    )  # fmt: skip


def test_letters():
    assert [letters(c) for c in (0, 25, 26, 701, 702, 16_383)] == [
        "A", "Z", "AA", "ZZ", "AAA", "XFD"
    ]  # fmt: skip
