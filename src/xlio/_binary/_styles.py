"""An ``.xlsb``'s styles part as the XML an xlsx file holds ([MS-XLSB] 2.1.7.50).

What Excel leaves out of an xlsx file is left out here too: a fill's colors where they are the
window's own, an alignment's parts where they are the usual ones, an alignment with none left.
"""

from __future__ import annotations

from collections.abc import Callable, Iterator
from typing import ClassVar

from xlio._binary._kinds import kinds, opened, within
from xlio._binary._markup import (
    HEAD,
    NAMESPACES,
    CellFormat,
    Color,
    Font,
    NotRead,
    alignment_xml,
    attribute,
    border_xml,
    gradient_xml,
    pattern_xml,
    protection_xml,
)
from xlio._binary._records import Fields, double, limited
from xlio._package import PackageError

__all__ = ["font", "read_color", "styles_xml"]

_OWN = 0xFFFF  # the parent of a style's own format, which has none
_NONE = 0xFFFFFFFF
_GRADIENT = 0x28
_NEWER = 0x1000  # a version of alternate content past Excel 2013's
_MOST_STOPS = 256
_WINDOW_TEXT, _WINDOW = 0x40, 0x41  # the palette's entries a fill's colors have when none is given
_SIDES = ("top", "bottom", "left", "right", "diagonal")

_APPLIED = ("applyNumberFormat", "applyFont", "applyAlignment", "applyBorder", "applyFill",
            "applyProtection")  # fmt: skip
_WRITTEN = ("applyNumberFormat", "applyFont", "applyFill", "applyBorder", "applyAlignment",
            "applyProtection")  # fmt: skip

ELEMENTS = (
    "wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe",
    "secondRowStripe", "firstColumnStripe", "secondColumnStripe", "firstHeaderCell",
    "lastHeaderCell", "firstTotalCell", "lastTotalCell", "firstSubtotalColumn",
    "secondSubtotalColumn", "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow",
    "thirdSubtotalRow", "blankRow", "firstColumnSubheading", "secondColumnSubheading",
    "thirdColumnSubheading", "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading",
    "pageFieldLabels", "pageFieldValues",
)  # fmt: skip
"""A table style's elements, by the number they have in the format ([MS-XLSB] 2.5.150)."""


def read_color(f: Fields) -> Color | None:
    """A color's 8 bytes (``BrtColor``, ``XFPropColor``); ``None`` where none is set."""
    kind = f.u8() >> 1
    index = f.u8()
    tint = f.i16() / 0x7FFF
    red, green, blue, alpha = f.take(4)
    if kind == 0:
        return Color("auto", "1", tint)
    if kind == 1:
        return Color("indexed", str(index), tint)
    if kind == 2:
        return Color("rgb", f"{alpha:02X}{red:02X}{green:02X}{blue:02X}", tint)
    if kind == 3:
        return Color("theme", str(index), tint)
    if kind == 4:
        return None
    raise PackageError(f"{f.part}: a color of kind {kind}")


def font(data: bytes, part: str) -> Font:
    """A font (``BrtFont``)."""
    f = Fields(data, part)
    height, flags, weight, raised = f.u16(), f.u16(), f.u16(), f.u16()
    underline, family, charset = f.u8(), f.u8(), f.u8()
    f.skip(1)
    color = read_color(f)
    if color is not None and color.kind == "auto":
        color = None  # Excel writes no color for a font in the automatic one
    scheme = f.u8()
    return Font(
        limited(f.text(), part, "a font's name"), height / 20, weight >= 700, bool(flags & 0x02),
        bool(flags & 0x08), bool(flags & 0x10), bool(flags & 0x20), bool(flags & 0x40),
        bool(flags & 0x80), underline, raised, family, charset, scheme, color,
    )  # fmt: skip


def _gradient(f: Fields, stops: list[tuple[float, Color | None]]) -> str:
    """A gradient fill's type, angle and inner rectangle, and its stops."""
    kind = f.u32()
    angle, left, right, top, bottom = (_real(f) for _ in range(5))
    return gradient_xml(kind == 1, angle, (left, right, top, bottom), stops)


def _real(f: Fields) -> float:
    value = f.f64()
    double(value, f.part)
    return value


def _fill(data: bytes, part: str) -> str:
    f = Fields(data, part)
    pattern = f.u32()
    front, back = read_color(f), read_color(f)
    if pattern != _GRADIENT:
        if front == Color("indexed", str(_WINDOW_TEXT)):
            front = None
        if back == Color("indexed", str(_WINDOW)):
            back = None
        return pattern_xml(pattern, front, back, part)
    head = Fields(data, part, f.at)
    f.skip(44)
    count = f.u32()
    if count > _MOST_STOPS:
        raise PackageError(f"{part}: a gradient of {count} stops")
    stops = []
    for _ in range(count):
        color = read_color(f)
        stops.append((_real(f), color))
    return _gradient(head, stops)


def _border(data: bytes, part: str) -> str:
    f = Fields(data, part)
    lines = f.u8()
    sides = {}
    for side in _SIDES:
        style = f.u16() & 0xFF
        sides[side] = style, read_color(f)
    return border_xml(sides, up=bool(lines & 2), down=bool(lines & 1), part=part)


def _cell_format(data: bytes, part: str) -> CellFormat:
    f = Fields(data, part)
    parent, number, font_, fill, border = f.u16(), f.u16(), f.u16(), f.u16(), f.u16()
    rotation, indent = f.u8(), f.u8()
    bits, set_bits = f.u16(), f.u16()
    own = parent == _OWN  # a style's own format, where a set bit leaves a part out
    applied = {
        name: not own for k, name in enumerate(_APPLIED) if set_bits >> k & 1
    }  # what an xlsx file writes too: in a cell's format "1", in a style's "0"
    place = {
        "horizontal": bits & 7, "vertical": bits >> 3 & 7, "textRotation": rotation,
        "wrapText": bits >> 6 & 1, "indent": indent, "justifyLastLine": bits >> 7 & 1,
        "shrinkToFit": bits >> 8 & 1, "readingOrder": bits >> 10 & 3,
    }  # fmt: skip
    usual = {"horizontal": 0, "vertical": 2}
    kept = {k: v for k, v in place.items() if v != usual.get(k, 0)}
    locked, hidden = bits >> 12 & 1, bits >> 13 & 1
    return CellFormat(
        number, font_, None if own else parent,
        tuple((name, applied[name]) for name in _WRITTEN if name in applied),
        bool(bits & 0x8000), bool(bits & 0x4000), fill, border,
        (alignment_xml(kept, part) if kept else "")
        + (protection_xml(None if locked else 0, hidden or None)),
    )  # fmt: skip


def _named_style(data: bytes, part: str) -> str:
    f = Fields(data, part)
    own, flags = f.u32(), f.u16()
    number, level = f.u8(), f.u8()
    out = f'<cellStyle name="{attribute(limited(f.text(), part, "a style name"))}" xfId="{own}"'
    if flags & 1:
        out += f' builtinId="{number}"'
        if number in (1, 2):
            out += f' iLevel="{level}"'
    if flags & 2:
        out += ' hidden="1"'
    if flags & 4:
        out += ' customBuiltin="1"'
    return out + "/>"


# Differential formats ----------------------------------------------------------------------------

_SWITCHES = {
    0x1C: "i", 0x1D: "strike", 0x20: "condense", 0x21: "extend", 0x1E: "outline", 0x1F: "shadow",
}  # fmt: skip
_PLACES = {
    0x0F: "horizontal", 0x10: "vertical", 0x11: "textRotation", 0x12: "indent",
    0x13: "readingOrder", 0x14: "wrapText", 0x15: "justifyLastLine", 0x16: "shrinkToFit",
    # by the specification, not captured: a relative indent in a differential format
    0x2A: "relativeIndent",
}  # fmt: skip
_EDGES = {
    0x06: "top", 0x07: "bottom", 0x08: "left", 0x09: "right", 0x0A: "diagonal", 0x0B: "vertical",
    0x0C: "horizontal",
}  # fmt: skip
_UNDERLINES = {0: "none", 1: "single", 2: "double", 0x21: "singleAccounting",
               0x22: "doubleAccounting"}  # fmt: skip
_RAISED = {0: "baseline", 1: "superscript", 2: "subscript"}
_SCHEMES = {0: "none", 1: "major", 2: "minor"}
# the order of a font's elements in the file
_FONT_ORDER = ("b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign",
               "sz", "color", "name", "family", "charset", "scheme")  # fmt: skip


def _choice(names: dict[int, str], value: int, part: str) -> str:
    try:
        return names[value]
    except KeyError:
        raise PackageError(f"{part}: a format property of {value}") from None


def differential(data: bytes, part: str, at: int = 2) -> str:
    """A differential format's elements, from its list of properties (``XFProps``)."""
    f = Fields(data, part, at)
    f.skip(2)
    look: dict[str, str] = {}
    place: dict[str, int] = {}
    sides: dict[str, tuple[int, Color | None]] = {}
    stops: list[tuple[float, Color | None]] = []
    gradient: Fields | None = None
    pattern: int | None = None
    front = back = None
    filled = up = down = False
    code: str | None = None
    number = locked = hidden = None
    for _ in range(f.u16()):
        kind, size = f.u16(), f.u16()
        if size < 4:
            raise f.short()
        p = Fields(f.take(size - 4), part)
        if kind == 0x00:
            pattern, filled = p.u8(), True
        elif kind == 0x01:
            front, filled = read_color(p), True
        elif kind == 0x02:
            back, filled = read_color(p), True
        elif kind == 0x03:
            gradient = p
        elif kind == 0x04:
            p.skip(2)
            position = _real(p)
            stops.append((position, read_color(p)))
        elif kind == 0x05:
            color = read_color(p)
            if color is not None:
                look["color"] = color.xml()
        elif kind in _EDGES:
            color = read_color(p)
            sides[_EDGES[kind]] = p.u16(), color
        elif kind == 0x0D:
            up = bool(p.u8())
        elif kind == 0x0E:
            down = bool(p.u8())
        elif kind in _PLACES:
            place[_PLACES[kind]] = p.i16() if kind == 0x2A else p.u16() if kind == 0x12 else p.u8()
        elif kind == 0x18:
            name = limited(p.short_text(), part, "a font's name")
            look["name"] = f'<name val="{attribute(name)}"/>'
        elif kind == 0x19:
            look["b"] = "<b/>" if p.u16() >= 700 else '<b val="0"/>'
        elif kind == 0x1A:
            look["u"] = f'<u val="{_choice(_UNDERLINES, p.u16(), part)}"/>'
        elif kind == 0x1B:
            look["vertAlign"] = f'<vertAlign val="{_choice(_RAISED, p.u16(), part)}"/>'
        elif kind in _SWITCHES:
            tag = _SWITCHES[kind]
            look[tag] = f"<{tag}/>" if p.u8() else f'<{tag} val="0"/>'
        elif kind == 0x22:
            look["charset"] = f'<charset val="{p.u8()}"/>'
        elif kind == 0x23:
            look["family"] = f'<family val="{p.u8()}"/>'
        elif kind == 0x24:
            look["sz"] = f'<sz val="{p.u32() / 20:g}"/>'
        elif kind == 0x25:
            look["scheme"] = f'<scheme val="{_choice(_SCHEMES, p.u8(), part)}"/>'
        elif kind == 0x26:
            code = p.short_text()
        elif kind == 0x29:
            number = p.u16()
        elif kind == 0x2B:
            locked = p.u8()
        elif kind == 0x2C:
            hidden = p.u8()
        elif kind != 0x17:  # 0x17: the cell is merged, which an xlsx file does not say
            raise PackageError(f"{part}: a format property of type {kind}")
    out = []
    if look:
        out.append("<font>" + "".join(look[k] for k in _FONT_ORDER if k in look) + "</font>")
    if code is not None or number is not None:
        shown = "" if code is None else f' formatCode="{attribute(code)}"'
        out.append(f'<numFmt numFmtId="{number or 0}"{shown}/>')
    if gradient is not None:
        out.append(f"<fill>{_gradient(gradient, stops)}</fill>")
    elif filled:
        out.append(f"<fill>{pattern_xml(pattern, front, back, part)}</fill>")
    if place:
        out.append(alignment_xml(place, part))
    if sides or up or down:
        out.append(border_xml(sides, up=up, down=down, part=part))
    out.append(protection_xml(locked, hidden))
    return "".join(out)


# The part ----------------------------------------------------------------------------------------


def _table_styles(data: bytes, part: str) -> str:
    f = Fields(data, part)
    f.skip(4)
    out = ""
    for name in ("defaultTableStyle", "defaultPivotStyle"):
        text = limited(f.text(), part, "a table style's name")
        if text:
            out += f' {name}="{attribute(text)}"'
    return out


def _table_style(data: bytes, part: str) -> str:
    f = Fields(data, part)
    flags = f.u16()
    f.skip(4)
    name = attribute(limited(f.text(), part, "a table style's name"))
    pivot = "" if flags & 2 else ' pivot="0"'
    table = "" if flags & 4 else ' table="0"'
    return f'name="{name}"{pivot}{table}'


def _element(data: bytes, part: str) -> str:
    f = Fields(data, part)
    kind, size, number = f.u32(), f.u32(), f.u32()
    if kind >= len(ELEMENTS):
        raise PackageError(f"{part}: a table style's element {kind}")
    band = f' size="{size}"' if 5 <= kind <= 8 and size != 1 else ""
    look = "" if number == _NONE else f' dxfId="{number}"'
    return f'<tableStyleElement type="{ELEMENTS[kind]}"{band}{look}/>'


def styles_xml(stream: Iterator[tuple[int, bytes]], part: str) -> Iterator[str]:
    """The styles part, from its records."""
    out = NotRead("styleSheet")
    blocks, single, silent = kinds("styleSheet")
    formats: dict[int, str] = {}
    lists: dict[str, list[str]] = {name: [] for name in (
        "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs",
        "indexedColors", "mruColors")}  # fmt: skip
    readers: dict[int, tuple[str, Callable[[bytes, str], str]]] = {
        43: ("fonts", lambda d, p: f"<font>{font(d, p).xml()}</font>"),
        45: ("fills", lambda d, p: f"<fill>{_fill(d, p)}</fill>"),
        46: ("borders", _border),
        48: ("cellStyles", _named_style),
        475: ("indexedColors", _indexed),
        572: ("mruColors", _recent),
    }
    tables: list[tuple[str, list[str]]] = []
    defaults = ""
    cells = ""  # the list of cell formats that is open
    alternate = newer = False  # inside alternate content, and of a version past Excel 2013
    older = False  # the last differential format is what earlier versions read
    ended = False
    inside: tuple[int, int, int] | None = None
    shown = _Shown(part, out)
    later = False
    extended = 0
    for kind, data in stream:
        if inside is not None:
            inside = within(inside, kind)
        elif later and kind not in _Shown.OPENING:
            later = False
            inside = within(opened(blocks, 35, out), kind)
        elif kind == 35:
            later = True
        elif kind == 36 and extended:
            extended -= 1
        elif kind in _Shown.KINDS or shown.open:
            extended += later
            later = False
            shown.take(kind, data)
        elif kind in readers:
            name, read = readers[kind]
            lists[name].append(read(data, part))
        elif kind == 47:
            if not cells:
                raise PackageError(f"{part}: a cell format outside its list")
            lists[cells].append(_cell_format(data, part).xml())
        elif kind == 44:
            f = Fields(data, part)
            number, code = f.u16(), f.text()
            if not newer or number not in formats:
                formats[number] = code
        elif kind == 507:
            made = f"<dxf>{differential(data, part)}</dxf>"
            if alternate and older:
                lists["dxfs"][-1] = made
                older = False
            else:
                lists["dxfs"].append(made)
                older = alternate
        elif kind in (617, 626):
            cells = "cellXfs" if kind == 617 else "cellStyleXfs"
        elif kind in (618, 627):
            cells = ""
        elif kind == 508:
            defaults = _table_styles(data, part)
        elif kind == 510:
            tables.append((_table_style(data, part), []))
        elif kind == 512:
            if not tables:
                raise PackageError(f"{part}: a table style's element outside a style")
            tables[-1][1].append(_element(data, part))
        elif kind == 37:
            f = Fields(data, part)
            # by the specification, not captured: a differential format written twice
            newer = any(f.u32() & 0xFFFF > _NEWER for _ in range(f.u16()))
            alternate = True
        elif kind == 38:
            alternate = newer = False
        elif kind == 279:
            ended = True
        elif kind in blocks:
            inside = opened(blocks, kind, out)
        elif kind in single:
            out.add(single[kind])
        elif kind not in silent:
            out.add("record")
    if not ended or later or shown.open or inside is not None:
        raise PackageError(f"{part}: the part ends before the styles do")
    yield f"{HEAD}<styleSheet {NAMESPACES}>"
    if formats:
        yield f'<numFmts count="{len(formats)}">'
        for number, code in formats.items():
            yield f'<numFmt numFmtId="{number}" formatCode="{attribute(code)}"/>'
        yield "</numFmts>"
    for name in ("fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs"):
        yield f'<{name} count="{len(lists[name])}">'
        yield from lists[name]
        yield f"</{name}>"
    yield f'<tableStyles count="{len(tables)}"{defaults}>'
    for head, elements in tables:
        yield f'<tableStyle {head} count="{len(elements)}">'
        yield from elements
        yield "</tableStyle>"
    yield "</tableStyles>"
    colors = [n for n in ("indexedColors", "mruColors") if lists[n]]
    if colors:
        yield "<colors>"
        for name in colors:
            yield f"<{name}>"
            yield from lists[name]
            yield f"</{name}>"
        yield "</colors>"
    yield shown.xml() + out.xml() + "</styleSheet>"


class _Shown:
    """The slicers' and the timelines' styles, and the formats they use: the part's extensions."""

    OPENING = frozenset({1131, 1172, 2096, 2103})
    KINDS = OPENING | {1132, 1173, 2097, 2104}
    _EXTENSIONS: ClassVar[dict[int, tuple[str, str, str, int]]] = {
        1172: ("{46F421CA-312F-682f-3DD2-61675219B42D}", "x14", "dxfs", 1173),
        1131: ("{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}", "x14", "slicerStyles", 1132),
        2103: ("{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}", "x15", "dxfs", 2104),
        2096: ("{9260A510-F301-46a8-8635-F512D64BE5F5}", "x15", "timelineStyles", 2097),
    }  # fmt: skip
    _SPACES: ClassVar[dict[str, str]] = {
        "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
        "x15": "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
    }

    def __init__(self, part: str, left_out: NotRead) -> None:
        self._part = part
        self._left_out = left_out
        self._out: list[str] = []
        self.open = 0  # the record that closes the extension that is open
        self._style = False
        self._space = ""
        self._tag = ""

    def take(self, kind: int, data: bytes) -> None:
        f = Fields(data, self._part)
        if kind in self._EXTENSIONS:
            if self.open:
                raise PackageError(f"{self._part}: an extension inside another")
            uri, self._space, self._tag, self.open = self._EXTENSIONS[kind]
            self._out.append(f'<ext xmlns:{self._space}="{self._SPACES[self._space]}" uri="{uri}">')
            if self._tag == "dxfs":
                self._out.append(f"<{self._space}:dxfs>")
        elif not self.open:
            raise PackageError(f"{self._part}: a record of type {kind} out of its place")
        elif kind == self.open:
            if self._style:
                raise PackageError(f"{self._part}: a style that does not end")
            end = "</x14:dxfs>" if self._space == "x14" else "</x15:dxfs>"
            self._out.append((end if self._tag == "dxfs" else "") + "</ext>")
            self.open = 0
        elif self._tag == "dxfs":
            if kind not in (507, 1171, 2102):
                self._left_out.add("record")
                return
            self._out.append(f"<dxf>{differential(data, self._part, 6)}</dxf>")
        else:
            self._styles(kind, f)

    def _styles(self, kind: int, f: Fields) -> None:
        """The styles of slicers, or of timelines, whose records come in the same order."""
        what = self._tag[:-6]  # slicer, timeline
        space = self._space
        first = 1142 if what == "slicer" else 2098
        one = 1128 if what == "slicer" else 2093
        element = 1130 if what == "slicer" else 2095
        if kind in (first, one):
            f.skip(4)
            name = attribute(limited(f.text(), f.part, "a style's name"))
            if kind == first:
                default = f"default{what.title()}Style"
                self._out.append(f'<{space}:{what}Styles {default}="{name}">')
            else:
                self._style = True
                head = f'<{space}:{what}Style name="{name}">'
                self._out.append(f"{head}<{space}:{what}StyleElements>")
        elif kind == first + 1:
            self._out.append(f"</{space}:{what}Styles>")
        elif kind == one + 1:
            self._style = False
            self._out.append(f"</{space}:{what}StyleElements></{space}:{what}Style>")
        elif kind == element:
            f.skip(4)
            part, look = f.u32(), f.u32()
            names = _SLICER_PARTS if what == "slicer" else _TIMELINE_PARTS
            if part not in names:
                raise PackageError(f"{f.part}: a style's element {part}")
            shown = "" if look == _NONE else f' dxfId="{look}"'
            self._out.append(f'<{space}:{what}StyleElement type="{names[part]}"{shown}/>')
        elif kind not in (1144, 1145, 2100, 2101, 3072):
            self._left_out.add("record")

    def xml(self) -> str:
        """The part's ``extLst``."""
        return f"<extLst>{''.join(self._out)}</extLst>" if self._out else ""


# by the specification, not captured: slicer style elements without data or under the pointer
_SLICER_PARTS = {28 + k: name for k, name in enumerate((
    "unselectedItemWithData", "unselectedItemWithNoData", "selectedItemWithData",
    "selectedItemWithNoData", "hoveredUnselectedItemWithData", "hoveredSelectedItemWithData",
    "hoveredUnselectedItemWithNoData", "hoveredSelectedItemWithNoData"))}  # fmt: skip
_TIMELINE_PARTS = {36 + k: name for k, name in enumerate((
    "selectionLabel", "timeLevel", "periodLabel1", "periodLabel2", "selectedTimeBlock",
    "unselectedTimeBlock", "selectedTimeBlockSpace"))}  # fmt: skip


def _indexed(data: bytes, part: str) -> str:
    red, green, blue, _ = Fields(data, part).take(4)
    return f'<rgbColor rgb="00{red:02X}{green:02X}{blue:02X}"/>'


def _recent(data: bytes, part: str) -> str:
    color = read_color(Fields(data, part))
    return "<color/>" if color is None else color.xml()
