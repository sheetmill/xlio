"""A binary workbook's conditional formats, data validation and hyperlinks, record by record."""

from __future__ import annotations

import io
import struct
import uuid

import pytest

import xlio
from tests import biff12 as b
from xlio import PackageError

GUID = uuid.UUID("01234567-89ab-cdef-0123-456789abcdef")
ID = "{01234567-89AB-CDEF-0123-456789ABCDEF}"
ONE, TWO = b"\x1e\1\0", b"\x1e\2\0"
LEFT = struct.pack("<BIH", 0x4C, 0, 0xC000 | 0x3FFF)  # the cell to the left


def sheet(after: bytes) -> xlio.Sheet:
    look = b.styles(after=b.record(505) + b.differential((0x19, b"\xbc\2")) + b.record(506))
    data = b.package(b.sheet(b"", after), look=look)
    return xlio.open(io.BytesIO(data))[0]


def formats(where: bytes, *rules: bytes) -> tuple[xlio.ConditionalFormat, ...]:
    return sheet(b.formats(where, *rules)).conditional_formats


A1, D5 = b.box(0, 0, 0, 0), b.box(4, 8, 3, 3)


@pytest.mark.parametrize(
    ("template", "options", "expected"),
    [
        (0, {"value": 1, "formulas": (ONE, TWO)}, {"operator": "between", "formulas": ("1", "2")}),
        (0, {"value": 8, "formulas": (ONE,)}, {"operator": "lessThanOrEqual", "formulas": ("1",)}),
        (1, {"formulas": (LEFT,), "flags": 2}, {"formulas": ("C5",), "stop_if_true": True}),
        (5, {"value": 10}, {"type": "top10", "rank": 10, "percent": False, "bottom": False}),
        (5, {"value": 5, "flags": 0x18}, {"rank": 5, "percent": True, "bottom": True}),
        (7, {}, {"type": "uniqueValues"}),
        (8, {"value": 1, "words": "a&b", "formulas": (ONE,)},
         {"type": "notContainsText", "operator": "notContains", "text": "a&b"}),
        (8, {"value": 3, "words": "z", "formulas": (ONE,)}, {"type": "endsWith", "text": "z"}),
        (10, {"formulas": (ONE,)}, {"type": "notContainsBlanks", "formulas": ("1",)}),
        (18, {"value": 2, "formulas": (ONE,)}, {"type": "timePeriod", "time_period": "last7Days"}),
        (25, {"value": 2, "flags": 4}, {"type": "aboveAverage", "std_dev": 2}),
        (30, {}, {"above_average": False, "equal_average": True, "std_dev": None}),
        (27, {}, {"type": "duplicateValues"}),
    ],
)  # fmt: skip
def test_a_rule(template, options, expected):
    ((rule,),) = (c.rules for c in formats(D5, b.rule(template, **options)))
    assert {k: getattr(rule, k) for k in expected} == expected
    assert (rule.priority, rule.dxf_id) == (1, 0)
    assert rule.dxf.font.bold


def test_several_ranges_and_a_pivot_tables_format():
    first = b.record(461, struct.pack("<III", 1, 1, 2) + D5 + A1) + b.rule(1, formulas=(LEFT,))
    (found,) = sheet(first + b.record(462)).conditional_formats
    assert (found.sqref, found.pivot) == ("D5:D9 A1", True)
    # counted from the corner of them all, A1
    assert found.rules[0].formulas == ("XFD1",)


def test_scales_bars_and_icons():
    red = b.record(564, b.color(2, rgb="FF0000"))
    blue = b.record(564, b.color(3, 4, tint=0.4))
    scale = b.record(469) + b.value(2) + b.value(7, formula=b.ref(0, 0, relative=False))
    scale += red + blue + b.record(470)
    bar = b.record(467, b"\0\x64\0") + b.value(1, -1.5) + b.value(5, 90) + red + b.record(468)
    icons = b.record(465, struct.pack("<IH", 8, 6))
    icons += b.value(4, 0) + b.value(4, 33, above=True) + b.record(466)
    (found,) = formats(D5, b.rule(2, inside=scale), b.rule(3, inside=bar),
                       b.rule(4, inside=icons))  # fmt: skip
    one, two, three = (r.color_scale or r.data_bar or r.icon_set for r in found.rules)
    assert [(v.type, v.value) for v in one.cfvos] == [("min", None), ("formula", "$A$1")]
    assert one.colors[0].rgb == "FFFF0000"
    assert (one.colors[1].theme, round(one.colors[1].tint, 3)) == (4, 0.4)
    assert (two.min_length, two.max_length, two.show_value) == (0, 100, False)
    assert [(v.type, v.value) for v in two.cfvos] == [("num", "-1.5"), ("percentile", "90")]
    assert (three.icon_set, three.show_value, three.reverse) == ("4Arrows", False, True)
    assert [(v.value, v.gte) for v in three.cfvos] == [("0", True), ("33", False)]


def test_a_data_bar_and_what_its_extension_says():
    joined = b.record(35, b"\0" * 4) + b.record(1146, b"\0" * 4 + GUID.bytes_le) + b.record(36)
    bar = b.record(467, b"\x0a\x5a\1") + b.value(2) + b.value(3) + b.record(468)
    colors = [b.record(1055, b"\0" * 4 + b.color(2, rgb=c * 6)) for c in "123"]
    more = b.record(1051, b"\0" * 4 + b"\0\x64\1\2\1" + b"\x05\0") + b.value14(8) + b.value14(9)
    more += b"".join(colors) + b.record(1156)
    later = b.extension(b.formats14(D5, b.rule14(3, priority=-1, guid=GUID.bytes_le, inside=more)))
    (found,) = sheet(b.formats(D5, b.rule(3, look=b.NONE, inside=bar + joined)) + later
                     ).conditional_formats  # fmt: skip
    assert not found.extension
    (rule,) = found.rules
    assert (rule.id, rule.dxf_id) == (ID, None)
    held = rule.x14.data_bar
    assert rule.x14.priority is None
    assert (held.min_length, held.max_length, held.direction) == (0, 100, "rightToLeft")
    assert (held.axis_position, held.border, held.gradient) == ("middle", True, False)
    assert [v.type for v in held.cfvos] == ["autoMin", "autoMax"]
    # the fill's color is the base rule's; those that follow are named by what the bar has
    assert held.border_color.rgb == "FF111111"
    assert held.negative_fill_color.rgb == "FF222222"
    assert held.axis_color.rgb == "FF333333"
    assert held.negative_bar_border_color_same_as_positive


def test_rules_only_the_extension_has():
    icons = b.record(1052, b"\0" * 4 + struct.pack("<IH", 0x11, 1)) + b.value14(4, 0)
    icons += b.value14(7, formula=ONE, above=True)
    icons += b.record(1112, b"\0" * 4 + struct.pack("<II", 19, 4))
    icons += b.record(1112, b"\0" * 4 + struct.pack("<II", b.NONE, b.NONE)) + b.record(1155)
    look = b"\0" * 6 + struct.pack("<HH", 0, 1) + struct.pack("<HHH", 0x19, 6, 700)
    differ = b.rule14(1, formulas=(LEFT,), priority=2, inside=b.record(1171, look))
    later = b.extension(b.formats14(D5, b.rule14(4, inside=icons)) + b.formats14(A1 + D5, differ))
    first, second = sheet(later).conditional_formats
    held = first.rules[0].icon_set
    assert (first.sqref, first.extension) == ("D5:D9", True)
    assert (held.icon_set, held.custom, held.icons) == (
        "3Stars",
        True,
        (("5Boxes", 4), ("NoIcons", 0)),
    )
    assert [(v.value, v.gte) for v in held.cfvos] == [("0", True), ("1", False)]
    assert second.sqref == "A1 D5:D9"
    assert second.rules[0].formulas == ("XFD1",)
    assert second.rules[0].dxf.font.bold
    listed = b.record(505, b"\0" * 4) + b.record(507, look) + b.record(506)
    differ = b.rule14(1, formulas=(ONE,), inside=listed)
    (found,) = sheet(b.extension(b.formats14(D5, differ))).conditional_formats
    assert found.rules[0].dxf.font.bold


def test_extensions_that_are_not_read_are_listed_beside_those_that_are():
    later = b.extension(b.formats14(D5, b.rule14(1, formulas=(ONE,))))
    other = b.record(35, b"\0" * 4) + b.record(1100) + b.record(35, b"\0" * 4) + b.record(36)
    other += b.record(1101) + b.record(36)
    for after in (later + other, other + later):
        found = sheet(after)
        assert len(found.conditional_formats) == 1
        ((path, count),) = ((u.path, u.element.get("count")) for u in found.unparsed)
        assert (path, count) == ("worksheet/extLst", "1")


# Data validation --------------------------------------------------------------------------------


def test_data_validation():
    texts = ("No", "a < b", None, "Pick\none")
    listed = b"\x17\x03\0a\0,\0b\0"
    after = b.record(573, b"\1\0" + struct.pack("<IIII", 100, 200, 0, 2))
    after += b.check(1 | 1 << 4 | 1 << 8 | 1 << 18 | 1 << 19, A1 + D5, texts, ONE, TWO)
    after += b.check(3 | 1 << 9 | 4 << 10 | 2 << 20, D5, (None,) * 4, listed)
    after += b.check(2 | 4 << 20, D5, (None,) * 4, LEFT) + b.check(0, A1, (None,) * 4)
    first, second, third, last = sheet(after + b.record(574)).data_validations
    assert (first.type, first.operator, first.sqref) == ("whole", None, "A1 D5:D9")
    assert (first.formula1, first.formula2, first.error_style) == ("1", "2", "warning")
    assert (first.error_title, first.error, first.prompt) == ("No", "a < b", "Pick\none")
    assert (first.allow_blank, first.show_input_message, first.show_error_message) == (True,) * 3
    assert (second.type, second.formula1, second.show_drop_down) == ("list", '"a,b"', True)
    assert (second.ime_mode, second.operator) == ("hiragana", None)
    assert (third.operator, third.formula1) == ("greaterThan", "C5")
    assert (last.type, last.formula1) == ("none", None)


def test_a_validation_only_the_extension_has():
    head = struct.pack("<IIII", 6, 1, 2, 1) + D5 + struct.pack("<I", 2)
    for tokens in (ONE, TWO):
        head += struct.pack("<III", 2, len(tokens), 0) + tokens
    flags = struct.pack("<I", 6 | 1 << 20 | 3 << 24)
    checks = b.record(1054, b"\0" * 22) + b.record(1053, head + flags + b.text(None) * 4)
    (found,) = sheet(
        b.record(35, b"\0" * 4) + checks + b.record(1154) + b.record(36)
    ).data_validations
    assert (found.type, found.operator, found.sqref) == ("textLength", "notBetween", "D5:D9")
    assert (found.formula1, found.formula2, found.extension) == ("1", "2", True)


def test_hyperlinks():
    def link(where: bytes, *texts: str) -> bytes:
        return b.record(494, where + b"".join(b.text(t) for t in texts))

    after = link(D5, "rId1", "part", "A <tip>", "") + link(A1, "", "'Two words'!A1", "", "There")
    after += b.record(477, b"\1\0")
    data = b.package(b.sheet(b"", after), parts={"xl/worksheets/_rels/sheet1.bin.rels": b.related(
        ("rId1", "hyperlink", "https://x.test/"))})  # fmt: skip
    with xlio.open(io.BytesIO(data)) as wb:
        first, second = wb[0].hyperlinks
        assert (first.ref, first.target, first.location) == ("D5:D9", "https://x.test/", "part")
        assert (first.tooltip, first.display) == ("A <tip>", None)
        assert (second.ref, second.target, second.location) == ("A1", None, "'Two words'!A1")
        assert second.display == "There"
        assert wb[0].page_setup.options.horizontal_centered


def test_a_formula_that_is_not_read_is_listed_with_its_rule():
    command = b"\x42\x00\x05\x80"
    found = sheet(b.formats(D5, b.rule(1, formulas=(command,)))
                  + b.record(573, b"\0" * 18) + b.check(7, D5, (None,) * 4, command)
                  + b.record(574))  # fmt: skip
    assert found.conditional_formats[0].rules[0].formulas == ()
    assert [u.path for u in found.unparsed] == [
        "worksheet/conditionalFormatting/cfRule/formula",
        "worksheet/dataValidations/dataValidation/formula1",
    ]
    assert [u.element.get("sqref") for u in found.unparsed] == ["D5:D9", "D5:D9"]


@pytest.mark.parametrize(
    ("after", "message"),
    [
        (b.rule(1), "out of its place"),
        (b.formats(D5, b.rule(13)), "a rule of template 13"),
        (b.formats(D5, b.rule(0, value=9)), "comparison 9, which there is not"),
        (b.formats(D5, b.rule(8, value=4)), "a rule of template 8"),
        (b.formats(D5, b.rule(4, inside=b.record(465, struct.pack("<IH", 20, 0)))), "icon set 20"),
        (b.formats(D5, b.rule(2, inside=b.record(469) + b.value(6))), "a value of kind 6"),
        (b.formats(D5, b.rule(2, inside=b.record(469) + b.value(1, float("inf")))), "that is none"),
        (b.formats(b.box(5, 4, 0, 0)), "ends before it starts"),
        (b.record(461, struct.pack("<III", 1, 0, 1) + D5), "ends before the sheet does"),
        (b.record(462), "not open"),
        (b.record(573, b"\0" * 18) + b.check(8, D5, (None,) * 4), "validation 8"),
        (b.record(573, b"\0" * 18) + b.check(1 | 9 << 20, D5, (None,) * 4), "comparison 10"),
        (b.record(35, b"\0" * 4), "ends before the sheet does"),
        (b.formats(D5, b.record(476, b"\0" * 48)), "out of its place"),
    ],
)  # fmt: skip
def test_damaged_rules(after, message):
    with pytest.raises(PackageError, match=message):
        _ = sheet(after).conditional_formats
