"""Cell formats applied to cells: records added to ``styles.xml`` as Excel adds them (private).

What Excel does when a format is applied, then saved (capture ``style_apply``): a font, fill,
border or number format the workbook already holds, record for record, is reused, and so is a
cell format (``xf``) identical to one it holds; anything new is appended to its list, a custom
number format taking the next id from 164. A new font is the cell's font with the change made;
a new ``xf`` the cell's with the changed ids and their ``apply*`` flags, its attributes in
Excel's order. Excel also drops records no cell uses any more when it saves, renumbering the
rest (case ``restyle``); this writer keeps them, since renumbering would rewrite every sheet, and
Excel drops them at its next save.

Every field of :class:`Change` is written as Excel writes it (captures ``style_apply`` and
``style_more``, the rotations and the palette and automatic colors on Windows alone). Excel drops
the theme font scheme of a font chosen by name, cuts a tint to 32767ths, writes a pattern without
colors as an empty element, left-aligns a cell it indents (and keeps it so when the indent goes),
and leaves out an alignment or protection value set to its default
(``tests/captures/windows/style_remove.tsv``). An automatic color is written where it goes as
Excel writes it: no ``color`` in a font, the default ``indexed="64"`` on a border, a solid fill's
color as ``indexed="65"``, and no pattern color or color behind a pattern.

Every change is a byte-level insertion into ``styles.xml``: what it does not touch, the
differential formats it holds (a conditional format's are appended), ``extLst`` and unknown
elements included, stays as written.
"""

from __future__ import annotations

import os
import re
import unicodedata
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from typing import Any, Literal

import xlio
from xlio._book import Book
from xlio._edit import unprefixed
from xlio._package import ReadLimits
from xlio._styles import (
    Border,
    BorderSide,
    BorderStyle,
    DifferentialFormat,
    Font,
    PatternFill,
    PatternType,
    Underline,
)
from xlio._types import Color
from xlio._write import Restyle, write

__all__ = [
    "PIVOT_PART",
    "Change",
    "StyleChange",
    "StylesEdit",
    "as_stored",
    "color_element",
    "pivot_renumbered",
    "restyle",
]

# Built-in number formats that do not depend on the locale (ECMA-376 Part 1, 18.8.30, whose
# "mmss.0" for 47 Excel takes as a custom code: tests/captures/windows/style_builtin.tsv). Excel
# writes no numFmt for one of these (captured for 0.00%, capture style_apply).
BUILTIN_FORMATS = {
    "General": 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10,
    "0.00E+00": 11, "# ?/?": 12, "# ??/??": 13, "#,##0 ;(#,##0)": 37,
    "#,##0 ;[Red](#,##0)": 38, "#,##0.00;(#,##0.00)": 39, "#,##0.00;[Red](#,##0.00)": 40,
    "mm:ss": 45, "[h]:mm:ss": 46, "mm:ss.0": 47, "##0.0E+0": 48, "@": 49,
}  # fmt: skip
# Built-in formats whose code depends on the locale, as Excel for en-US writes them: by id and,
# for these, with a numFmt record giving the code, kept in id order before the custom ones;
# 37 to 40 by id alone (tests/captures/windows/style_builtin.tsv).
RECORDED_FORMATS = {
    5: '"$"#,##0_);\\("$"#,##0\\)', 6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
    7: '"$"#,##0.00_);\\("$"#,##0.00\\)', 8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
    41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
}  # fmt: skip
_BY_ID_ONLY = {"#,##0_);(#,##0)": 37, "#,##0_);[Red](#,##0)": 38, "#,##0.00_);(#,##0.00)": 39,
               "#,##0.00_);[Red](#,##0.00)": 40}  # fmt: skip
# A built-in format in a differential format (dxf): Excel gives it an id of its own and writes
# its code as it formats it, the same on both platforms and through a calculated column's data
# format or a conditional format's (captures table_calc, dxf_ids and dxf_ids_rest): built-in
# id -> (the dxf's id, its code). 14 and 22 depend on the platform (m/d/yy on the Mac): the code
# given is written, its space escaped as Excel writes it.
DXF_FORMATS: dict[int, tuple[int, str | None]] = {
    0: (0, "General"), 1: (1, "0"), 2: (2, "0.00"), 3: (3, "#,##0"), 4: (4, "#,##0.00"),
    5: (9, '"$"#,##0_);\\("$"#,##0\\)'), 6: (10, '"$"#,##0_);[Red]\\("$"#,##0\\)'),
    7: (11, '"$"#,##0.00_);\\("$"#,##0.00\\)'), 8: (12, '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)'),
    9: (13, "0%"), 10: (14, "0.00%"), 11: (15, "0.00E+00"), 12: (17, "#\\ ?/?"),
    13: (18, "#\\ ??/??"), 14: (19, None), 15: (20, "d\\-mmm\\-yy"), 16: (21, "d\\-mmm"),
    17: (22, "mmm\\-yy"), 18: (23, "h:mm\\ AM/PM"), 19: (24, "h:mm:ss\\ AM/PM"), 20: (25, "h:mm"),
    21: (26, "h:mm:ss"), 22: (27, None), 37: (5, "#,##0_);\\(#,##0\\)"),
    38: (6, "#,##0_);[Red]\\(#,##0\\)"), 39: (7, "#,##0.00_);\\(#,##0.00\\)"),
    40: (8, "#,##0.00_);[Red]\\(#,##0.00\\)"),
    41: (33, '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'),
    42: (32, '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)'),
    43: (35, '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'),
    44: (34, '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'),
    45: (28, "mm:ss"), 46: (31, "[h]:mm:ss"), 47: (29, "mm:ss.0"), 48: (16, "##0.0E+0"),
    49: (30, "@"),
}  # fmt: skip
# The codes that name a built-in format, as a caller may give them: the tables above, Excel's
# dxf codes, and en-US's codes of the formats that depend on the locale (both platforms').
_LOCALE_CODES = {
    "m/d/yyyy": 14, "m/d/yy": 14, "d-mmm-yy": 15, "d-mmm": 16, "mmm-yy": 17, "h:mm AM/PM": 18,
    "h:mm:ss AM/PM": 19, "h:mm": 20, "h:mm:ss": 21, "m/d/yyyy h:mm": 22, "m/d/yy h:mm": 22,
    "m/d/yyyy\\ h:mm": 22, "m/d/yy\\ h:mm": 22,
}  # fmt: skip
_LAST_BUILTIN = 81  # the last id ECMA-376 lists, East Asian formats included
_FONT_ORDER = ("b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign",
               "sz", "color", "name", "family", "charset", "scheme")  # fmt: skip
_XF_ORDER = ("numFmtId", "fontId", "fillId", "borderId", "xfId", "quotePrefix", "pivotButton",
             "applyNumberFormat", "applyFont", "applyFill", "applyBorder", "applyAlignment",
             "applyProtection")  # fmt: skip
_SIDES = ("left", "right", "top", "bottom", "diagonal")
# CT_CellAlignment's attributes in the schema's order (ECMA-376 Part 1, 18.8.1).
_ALIGN_ORDER = ("horizontal", "vertical", "textRotation", "wrapText", "indent", "relativeIndent",
                "justifyLastLine", "shrinkToFit", "readingOrder")  # fmt: skip
# Alignment and protection values Excel leaves out as the defaults they are, even when set: the
# element goes when nothing is left, the apply flag stays (tests/captures/windows/style_remove.tsv).
_DEFAULTS = {"horizontal": "general", "vertical": "bottom", "textRotation": "0", "wrapText": "0",
             "indent": "0", "shrinkToFit": "0", "locked": "1", "hidden": "0"}  # fmt: skip
_LISTS = {"numFmts": "numFmt", "fonts": "font", "fills": "fill", "borders": "border",
          "cellStyleXfs": "xf", "cellXfs": "xf", "cellStyles": "cellStyle",
          "dxfs": "dxf"}  # fmt: skip
# Where a list Excel writes goes when the part lacks it: before the first of these.
_AFTER = {"numFmts": ("fonts", "fills", "borders", "cellStyleXfs", "cellXfs"),
          "cellStyleXfs": ("cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"),
          "cellStyles": ("dxfs", "tableStyles", "colors", "extLst"),
          "dxfs": ("tableStyles", "colors", "extLst")}  # fmt: skip
_ATTR = re.compile(r'([\w:]+)="([^"]*)"')


ColorSpec = str | Color
"""A color: ``"RRGGBB"`` (or ``"#RRGGBB"``, ``"AARRGGBB"``), or an :class:`xlio.Color`: a theme
color with its tint, a palette index, or automatic."""
SideSpec = BorderStyle | tuple[BorderStyle, ColorSpec | None]
"""A border side: a line style, or a line style and its color (``None``: the default color)."""


@dataclass(frozen=True, kw_only=True)
class Change:
    """What to change in cells' formats; ``None`` leaves that part of each cell's format as it is.

    A change is merged into each cell's own format, as Excel's Format Cells dialog merges it: a
    font, fill or border the workbook holds, record for record, is reused, and so is an
    identical cell format; anything else is appended (capture ``style_apply``).

    Attributes:
        number_format: The number format code (``"0.00%"``, ``"yyyy-mm-dd"``): a built-in code
            takes its id, any other a custom format from id 164. Or a built-in format's id, 0
            to 81 (14 is the short date, 20 to 22 times), written with no format record, as
            Excel writes one (``tests/captures/windows/style_builtin.tsv``); the codes of 14 to
            22 depend on the locale (ECMA-376 Part 1, 18.8.30).
        font_name: The font's name (``"Arial"``).
        size: The font size in points.
        bold: Bold: ``True`` sets it, ``False`` removes it from a cell's font; in a
            conditional format's differential format ``False`` is written ``<b val="0"/>``,
            turning bold off over the cell's own. ``italic`` and ``strike`` likewise.
        italic: Italic.
        underline: The underline (``"single"``, ``"double"``, ...; ``"none"`` removes it, in a
            differential format written ``<u val="none"/>``).
        strike: Struck through.
        color: The font color.
        vert_align: ``"superscript"``, ``"subscript"``, or ``"baseline"`` (neither).
        fill: The fill's color: the pattern's color, a solid fill when the cell has none.
        fill_pattern: The fill's pattern (``"solid"``, ``"gray125"``, ...); ``"none"`` removes
            the fill.
        fill_background: The color behind the pattern.
        borders: Sides (``left``, ``right``, ``top``, ``bottom``, ``diagonal``) to their line
            style (``"thin"``; ``"none"`` removes the line), or a line style and color.
        diagonal_up: The diagonal line from bottom left to top right is drawn.
        diagonal_down: The diagonal line from top left to bottom right is drawn.
        horizontal: Horizontal alignment (``"center"``, ``"left"``, ...).
        vertical: Vertical alignment (``"top"``, ``"center"``, ...).
        wrap: Wrap text.
        shrink: Shrink to fit.
        indent: Indent level.
        rotation: Text rotation as the file stores it: 0 to 90 degrees up, 91 to 180 for 1 to 90
            down, 255 for vertical text.
        locked: Locked (applies once the sheet is protected).
        hidden: Formula hidden (applies once the sheet is protected).
        quote_prefix: The cell's text was entered after an apostrophe (``'=A1``), so Excel
            keeps it text when it is edited again: ``quotePrefix="1"``, with no ``apply`` flag,
            as Excel writes it (``tests/captures/windows/quote_prefix.tsv``).
    """

    number_format: str | int | None = None
    font_name: str | None = None
    size: float | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: Underline | None = None
    strike: bool | None = None
    color: ColorSpec | None = None
    vert_align: Literal["superscript", "subscript", "baseline"] | None = None
    fill: ColorSpec | None = None
    fill_pattern: PatternType | None = None
    fill_background: ColorSpec | None = None
    borders: Mapping[str, SideSpec] | None = None
    diagonal_up: bool | None = None
    diagonal_down: bool | None = None
    horizontal: str | None = None
    vertical: str | None = None
    wrap: bool | None = None
    shrink: bool | None = None
    indent: int | None = None
    rotation: int | None = None
    locked: bool | None = None
    hidden: bool | None = None
    quote_prefix: bool | None = None


StyleChange = Change  # the name the editing layer's modules use


def tint_text(tint: float) -> str:
    """A tint as Excel writes it: cut toward zero to 32767ths, 17 significant digits.

    Excel stores a tint of 0.4 as ``0.39997558519241921``, 13106/32767 (capture ``style_more``,
    case ``theme color tint``).
    """
    return format(int(tint * 32767) / 32767, ".17g")


def color_element(name: str, color: ColorSpec) -> str:
    """``<name .../>`` for a color, as Excel writes one (``rgb`` in ``AARRGGBB``)."""
    if isinstance(color, str):
        text = color.lstrip("#").upper()
        if not re.fullmatch(r"[0-9A-F]{6}|[0-9A-F]{8}", text):
            raise ValueError(f"not a color RRGGBB: {color!r}")
        return f'<{name} rgb="{text if len(text) == 8 else "FF" + text}"/>'
    if color.auto:
        return f'<{name} auto="1"/>'
    if color.theme is not None:
        tint = f' tint="{tint_text(color.tint)}"' if color.tint else ""
        return f'<{name} theme="{color.theme}"{tint}/>'
    if color.indexed is not None:
        return f'<{name} indexed="{color.indexed}"/>'
    if color.rgb is not None:
        return f'<{name} rgb="{color.rgb}"/>'
    raise ValueError(f"a color with nothing set: {color!r}")


def _auto(color: ColorSpec | None) -> bool:
    return isinstance(color, Color) and color.auto


def _children(record: str) -> list[tuple[str, str]]:
    """A flat record's children as (name, element), in order (``<b/>``, ``<sz val="11"/>``)."""
    inner = re.match(r"<\w+\b[^>]*>(.*)</\w+>$", record, re.S)
    if inner is None:
        return []
    return [(m[1], m[0]) for m in re.finditer(r"<(\w+)\b[^>]*?(?:/>|>.*?</\1>)", inner[1], re.S)]


_CODE_TOKEN = re.compile(r'"([^"]*)"|\\(.)|([_*].|\[[^\]]*\])|([ ()-])|(.)', re.S)


def as_stored(code: str) -> str:
    """A currency format's code as Excel spells it in a file.

    Excel shows a code (``NumberFormat``) with its spaces, signs and parentheses bare; in a file
    each has a backslash, and a currency's sign quotes (captures ``currency_ids_de`` and
    ``currency_ids_en``).
    """
    out = ""
    for m in _CODE_TOKEN.finditer(code):
        if m[4]:
            out += "\\" + m[4]
        elif m[5] and unicodedata.category(m[5]) == "Sc":
            out += f'"{m[5]}"'
        else:
            out += m[0]
    return out


def same_code(one: str, other: str) -> bool:
    """Whether two codes are one format, however each writes its literal characters."""

    def told(code: str) -> list[str]:
        out: list[str] = []
        for m in _CODE_TOKEN.finditer(as_stored(code)):
            literal = m[1] if m[1] is not None else m[2]
            out += [f"'{c}" for c in literal] if literal is not None else [m[0]]
        return out

    return one == other or told(one) == told(other)


def _builtin_code(code: str) -> int | None:
    """The built-in format ``code`` names, or ``None`` for a custom one."""
    if code in BUILTIN_FORMATS:
        return BUILTIN_FORMATS[code]
    if code in _BY_ID_ONLY:
        return _BY_ID_ONLY[code]
    if code in _LOCALE_CODES:
        return _LOCALE_CODES[code]
    for number, (_, dxf_code) in DXF_FORMATS.items():
        if code == dxf_code or code == RECORDED_FORMATS.get(number):
            return number
    return None


def _builtin_id(value: object) -> int:
    """A built-in number format's id, checked: 0 to 81 (ECMA-376 Part 1, 18.8.30)."""
    if type(value) is not int or not 0 <= value <= _LAST_BUILTIN:
        raise ValueError(f"not a built-in number format id (0 to {_LAST_BUILTIN}): {value!r}")
    return value


def _number(value: float) -> str:
    return str(int(value)) if value == int(value) else repr(value)


class StylesEdit:
    """``styles.xml`` with records appended; :meth:`data` gives the part as edited."""

    def __init__(
        self,
        data: bytes,
        recorded: Mapping[int, str] = RECORDED_FORMATS,
        moved: Callable[[int, int], None] | None = None,
    ) -> None:
        self.recorded = recorded
        """The code written beside each id of :data:`RECORDED_FORMATS`."""
        self._moved = moved  # told of an id whose code took another: what else names it follows
        self._stored = data
        self._text = unprefixed(data).decode("utf-8")
        self.records: dict[str, list[str]] = {}
        for name, tag in _LISTS.items():
            m = re.search(rf"<{name}\b[^>]*?(?:/>|>(.*?)</{name}>)", self._text, re.S)
            body = (m[1] or "") if m else ""
            self.records[name] = re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", body,
                                            re.S)  # fmt: skip
        self._added: dict[str, list[str]] = {name: [] for name in _LISTS}
        self._whole: set[str] = set()  # lists written again, a record of theirs changed
        self._sorted: set[str] = set()  # lists written again in order (numFmts by id,
        # cellStyles by name)

    # Finding or adding one record ------------------------------------------------------------

    def _index(self, name: str, record: str, start: int = 0) -> int:
        """The index of ``record`` in list ``name`` from ``start`` on, appended if not there."""
        records = self.records[name]
        if record in records[start:]:
            return records.index(record, start)
        records.append(record)
        self._added[name].append(record)
        return len(records) - 1

    def add_dxf(self, record: str) -> int:
        """Append a differential format, identical to one the list holds or not; its index.

        Excel gives each conditional format's rule its own (capture ``add_parts``).
        """
        self.records["dxfs"].append(record)
        self._added["dxfs"].append(record)
        return len(self.records["dxfs"]) - 1

    def copy_format(self, index: int) -> int:
        """A new cell format identical to ``index``, appended even though the list holds it.

        Excel does so for the cells of a range it merges (capture ``layout_apply``, case
        ``merge``).
        """
        xfs = self.records["cellXfs"]
        record = xfs[index] if index < len(xfs) else xfs[0]
        xfs.append(record)
        self._added["cellXfs"].append(record)
        return len(xfs) - 1

    def first_identical(self, index: int) -> int:
        """The first cell format identical, record for record, to ``index``."""
        xfs = self.records["cellXfs"]
        return xfs.index(xfs[index]) if index < len(xfs) else 0

    def number_format_id(self, code: str) -> int:
        """The id of ``code``: built-in, a custom one the part holds, or a new one from 164."""
        if code in BUILTIN_FORMATS:
            return BUILTIN_FORMATS[code]
        if code in _BY_ID_ONLY:
            return _BY_ID_ONLY[code]
        for number, recorded in self.recorded.items():
            if code == recorded:
                return self.builtin(number)
        ids = []
        for record in self.records["numFmts"]:
            attrs = dict(_ATTR.findall(record))
            number = int(attrs.get("numFmtId", "0"))
            ids.append(number)
            if _unescape(attrs.get("formatCode", "")) == code:
                return self._make_way(number, code) if number in self.recorded else number
        new = max([163, *ids]) + 1
        self._index("numFmts", f'<numFmt numFmtId="{new}" formatCode="{_escape(code)}"/>')
        return new

    def dxf_number_format(self, code: str) -> tuple[int, str]:
        """A differential format's number format: its id and code, as Excel writes them.

        A built-in format takes Excel's own id and code in a dxf (:data:`DXF_FORMATS`); a
        custom code the part holds its id; another custom code a new id from 164, past every
        id the part's formats and dxfs use, not added to ``numFmts`` (capture ``dxf_ids``,
        case ``cf 0.000``).
        """
        number = self.builtin_code(code)
        if number is not None and number in DXF_FORMATS:
            dxf_id, dxf_code = DXF_FORMATS[number]
            if number in self.recorded and self.recorded[number] != RECORDED_FORMATS[number]:
                dxf_code = self.recorded[number]  # another region's (its id not captured)
            if dxf_code is None:  # the platform's code, as Excel formats it: a space escaped
                dxf_code = re.sub(r"(?<!\\) ", r"\\ ", code)
            return dxf_id, dxf_code
        ids = []
        for record in self.records["numFmts"]:
            attrs = dict(_ATTR.findall(record))
            ids.append(int(attrs.get("numFmtId", "0")))
            if _unescape(attrs.get("formatCode", "")) == code:
                return int(attrs["numFmtId"]), code
        for dxf in self.records["dxfs"]:
            ids.extend(int(n) for n in re.findall(r'<numFmt\b[^>]*?numFmtId="(\d+)"', dxf))
        return max([163, *ids]) + 1, code

    def builtin_code(self, code: str) -> int | None:
        """The built-in format ``code`` names here, or ``None`` for a custom one."""
        for number, recorded in self.recorded.items():
            if code == recorded:
                return number
        found = _builtin_code(code)
        if (
            found is not None
            and found in self.recorded
            and self.recorded[found] != RECORDED_FORMATS[found]
        ):
            return None  # en-US's code, where the id has another region's
        return found

    def _make_way(self, number: int, code: str) -> int:
        """Give ``code``, which the part holds beside the built-in id ``number``, an id of its own.

        The cell formats that name ``number`` go with it, so what they show stays, as Excel does
        with a code that is not its region's (captures ``currency_ids_de``, ``currency_ids_en``).
        """
        ids = [_record_id(r) for r in self.records["numFmts"]]
        new = next(
            (_record_id(r) for r in self.records["numFmts"] if _record_id(r) != number
             and _unescape(dict(_ATTR.findall(r)).get("formatCode", "")) == code),
            None,
        )  # fmt: skip
        held = [r for r in self.records["numFmts"] if _record_id(r) != number]
        if new is None:
            new = max([163, *ids]) + 1
            held.append(f'<numFmt numFmtId="{new}" formatCode="{_escape(code)}"/>')
        self.records["numFmts"][:] = held
        for name in ("cellStyleXfs", "cellXfs"):
            self.records[name][:] = [
                re.sub(rf'^(<xf\b[^>]*?\snumFmtId=)"{number}"', rf'\g<1>"{new}"', r)
                for r in self.records[name]
            ]
        self._whole |= {"numFmts", "cellStyleXfs", "cellXfs"}
        if self._moved is not None:
            self._moved(number, new)
        return new

    def builtin(self, number: int) -> int:
        """A built-in format's id, its ``numFmt`` record added where Excel writes one.

        A code the part holds beside the id that is not the one written makes way for it.
        """
        code = self.recorded.get(number)
        if code is not None:
            held = {
                _record_id(r): _unescape(dict(_ATTR.findall(r)).get("formatCode", ""))
                for r in self.records["numFmts"]
            }
            if not same_code(held.get(number, code), code):
                self._make_way(number, held.pop(number))
            if number not in held:
                self._index(
                    "numFmts", f'<numFmt numFmtId="{number}" formatCode="{_escape(code)}"/>'
                )
                self._sorted.add("numFmts")
        return number

    def _font(self, font_id: int, change: Change) -> int:
        children = dict(_children(self.records["fonts"][font_id]))
        for name, on in (("b", change.bold), ("i", change.italic), ("strike", change.strike)):
            if on is True:
                children[name] = f"<{name}/>"
            elif on is False:
                children.pop(name, None)
        if change.underline is not None:
            if change.underline == "none":
                children.pop("u", None)
            else:
                value = "" if change.underline == "single" else f' val="{change.underline}"'
                children["u"] = f"<u{value}/>"
        if change.vert_align is not None:
            if change.vert_align == "baseline":
                children.pop("vertAlign", None)
            else:
                children["vertAlign"] = f'<vertAlign val="{change.vert_align}"/>'
        if change.size is not None:
            children["sz"] = f'<sz val="{_number(change.size)}"/>'
        if isinstance(change.color, Color) and change.color.auto:
            children.pop("color", None)  # automatic: no color (capture style_more, font automatic)
        elif change.color is not None:
            children["color"] = color_element("color", change.color)
        if change.font_name is not None:
            children["name"] = f'<name val="{_escape(change.font_name)}"/>'
            children.pop("scheme", None)  # a font chosen by name leaves the theme's (capture
            # style_more, case font name)
        body = "".join(children[n] for n in _FONT_ORDER if n in children)
        body += "".join(v for n, v in children.items() if n not in _FONT_ORDER)
        return self._index("fonts", f"<font>{body}</font>")

    def _fill(self, fill_id: int, change: Change) -> int:
        old = self.records["fills"][fill_id] if fill_id < len(self.records["fills"]) else ""
        pattern_m = re.search(r'patternType="([^"]*)"', old)
        pattern = change.fill_pattern or (pattern_m[1] if pattern_m else "none")
        if change.fill_pattern is None and change.fill is not None and pattern == "none":
            pattern = "solid"
        if pattern == "none":
            return self._index("fills", '<fill><patternFill patternType="none"/></fill>')
        fg = re.search(r"<fgColor\b[^>]*/>", old)
        bg = re.search(r"<bgColor\b[^>]*/>", old)
        # An automatic color is left out, but a solid fill's own color, which Excel writes as the
        # system's window color, indexed 65 (capture style_more, cases fill automatic, pattern
        # color automatic, pattern background automatic).
        if _auto(change.fill):
            fg_xml = '<fgColor indexed="65"/>' if pattern == "solid" else ""
        elif change.fill is not None:
            fg_xml = color_element("fgColor", change.fill)
        else:
            fg_xml = fg[0] if fg else ""
        if _auto(change.fill_background):
            bg_xml = '<bgColor indexed="64"/>' if pattern == "solid" else ""
        elif change.fill_background is not None:
            bg_xml = color_element("bgColor", change.fill_background)
        else:
            bg_xml = bg[0] if bg else ('<bgColor indexed="64"/>' if pattern == "solid" else "")
        colors = fg_xml + bg_xml
        body = (
            f'<patternFill patternType="{pattern}">{colors}</patternFill>'
            if colors
            else f'<patternFill patternType="{pattern}"/>'
        )  # capture style_more, pattern
        return self._index("fills", f"<fill>{body}</fill>")

    def _border(self, border_id: int, change: Change) -> int:
        record = self.records["borders"][border_id]
        head = re.match(r"<border\b([^>]*?)/?>", record)
        attrs = dict(_ATTR.findall(head[1])) if head else {}
        for key, on in (("diagonalUp", change.diagonal_up), ("diagonalDown", change.diagonal_down)):
            if on is True:
                attrs[key] = "1"
            elif on is False:
                attrs.pop(key, None)
        sides = change.borders or {}
        children = dict(_children(record if not record.endswith("/>") else "<border></border>"))
        for name, spec in sides.items():
            if name not in _SIDES:
                raise ValueError(f"not a border side: {name!r}")
            style, color = (spec, None) if isinstance(spec, str) else spec
            if style == "none":
                children[name] = f"<{name}/>"
            else:
                # The default color and the automatic one are both indexed 64 (capture
                # style_more, case border automatic).
                inner = (
                    color_element("color", color)
                    if color is not None and not _auto(color)
                    else '<color indexed="64"/>'
                )
                children[name] = f'<{name} style="{style}">{inner}</{name}>'
        body = "".join(children.get(n, f"<{n}/>") for n in _SIDES)
        body += "".join(v for n, v in children.items() if n not in _SIDES)
        start = "<border" + "".join(f' {k}="{v}"' for k, v in attrs.items()) + ">"
        return self._index("borders", f"{start}{body}</border>")

    def cell_format(self, base: int, change: Change) -> int:
        """The cell format (``xf`` index) of a cell in format ``base`` with ``change`` made."""
        record = self.records["cellXfs"][base] if base < len(self.records["cellXfs"]) else None
        record = record or self.records["cellXfs"][0]
        head = re.match(r"<xf\b([^>]*?)/?>", record)
        assert head is not None
        attrs = dict(_ATTR.findall(head[1]))
        inner = dict(_children(record if not record.endswith("/>") else "<xf></xf>"))
        if isinstance(change.number_format, str):
            attrs["numFmtId"] = str(self.number_format_id(change.number_format))
            attrs["applyNumberFormat"] = "1"
        elif change.number_format is not None:
            attrs["numFmtId"] = str(self.builtin(_builtin_id(change.number_format)))
            attrs["applyNumberFormat"] = "1"
        font_fields = (change.bold, change.italic, change.size, change.color, change.font_name,
                       change.underline, change.strike, change.vert_align)  # fmt: skip
        if any(v is not None for v in font_fields):
            attrs["fontId"] = str(self._font(int(attrs.get("fontId", "0")), change))
            attrs["applyFont"] = "1"
        if any(v is not None for v in (change.fill, change.fill_pattern, change.fill_background)):
            attrs["fillId"] = str(self._fill(int(attrs.get("fillId", "0")), change))
            attrs["applyFill"] = "1"
        if change.borders or change.diagonal_up is not None or change.diagonal_down is not None:
            attrs["borderId"] = str(self._border(int(attrs.get("borderId", "0")), change))
            attrs["applyBorder"] = "1"
        align = dict(_ATTR.findall(inner.get("alignment", "")))
        for key, value in (
            ("horizontal", change.horizontal),
            ("vertical", change.vertical),
            ("textRotation", None if change.rotation is None else str(change.rotation)),
            ("wrapText", None if change.wrap is None else str(int(change.wrap))),
            ("indent", None if change.indent is None else str(change.indent)),
            ("shrinkToFit", None if change.shrink is None else str(int(change.shrink))),
        ):
            if value is not None:
                align[key] = value
                attrs["applyAlignment"] = "1"
                if _DEFAULTS.get(key) == value:
                    del align[key]  # fmt: skip
        if change.indent and align.get("horizontal", "general") == "general":
            align["horizontal"] = "left"  # as Excel indents (capture style_more, case indent)
        if not align:
            inner.pop("alignment", None)
        else:
            keys = [k for k in _ALIGN_ORDER if k in align] + [
                k for k in align if k not in _ALIGN_ORDER
            ]
            inner["alignment"] = "<alignment" + "".join(f' {k}="{align[k]}"' for k in keys) + "/>"
        if change.quote_prefix is True:
            attrs["quotePrefix"] = "1"
        elif change.quote_prefix is False:
            attrs.pop("quotePrefix", None)
        if change.locked is not None or change.hidden is not None:
            protection = dict(_ATTR.findall(inner.get("protection", "")))
            for key, on in (("locked", change.locked), ("hidden", change.hidden)):
                if on is not None:
                    protection[key] = str(int(on))
                    if _DEFAULTS[key] == protection[key]:
                        del protection[key]
            if protection:
                inner["protection"] = (
                    "<protection" + "".join(f' {k}="{v}"' for k, v in protection.items()) + "/>"
                )
            else:
                inner.pop("protection", None)
            attrs["applyProtection"] = "1"
        ordered = [k for k in _XF_ORDER if k in attrs] + [k for k in attrs if k not in _XF_ORDER]
        start = "<xf" + "".join(f' {k}="{attrs[k]}"' for k in ordered)
        body = "".join(inner[k] for k in ("alignment", "protection", "extLst") if k in inner)
        return self._index("cellXfs", start + (f">{body}</xf>" if body else "/>"))

    # The part ----------------------------------------------------------------------------------

    def data(self) -> bytes:
        """The part with the added records at the end of their lists, and the counts updated."""
        if not any(self._added.values()) and not self._whole:
            return self._stored
        text = self._text
        for name, added in self._added.items():
            if not added and name not in self._whole:
                continue
            total = len(self.records[name])
            m = re.search(rf"<(\w+:)?{name}\b([^>]*?)(/?)>", text)
            if name in self._sorted:
                added = sorted(added, key=_SORT_KEYS[name])
            if m is None:
                at = min(
                    (i for after in _AFTER.get(name, ()) if (i := text.find(f"<{after}")) >= 0),
                    default=text.rindex("</"),
                )
                made = f'<{name} count="{total}">{"".join(added)}</{name}>'
                text = text[:at] + made + text[at:]
                continue
            p = m[1] or ""
            attrs = re.sub(r'\bcount="\d*"', f'count="{total}"', m[2])
            if "count=" not in attrs:
                attrs += f' count="{total}"'
            if m[3]:  # <list/>
                text = (
                    text[: m.start()]
                    + f"<{p}{name}{attrs}>{''.join(added)}</{p}{name}>"
                    + text[m.end() :]
                )
                continue
            close = text.index(f"</{p}{name}>", m.end())
            head = f"<{p}{name}{attrs}>"
            if name in self._sorted:  # every record again, in order
                body = "".join(sorted(self.records[name], key=_SORT_KEYS[name]))
                text = text[: m.start()] + head + body + text[close:]
                continue
            if name in self._whole:
                body = "".join(self.records[name])
                text = text[: m.start()] + head + body + text[close:]
                continue
            text = text[: m.start()] + head + text[m.end() : close] + "".join(added) + text[close:]
        return text.encode("utf-8")


def _record_id(record: str) -> int:
    return int(dict(_ATTR.findall(record)).get("numFmtId", "0"))


PIVOT_PART = re.compile(r"(?:^|/)pivot(?:Table|CacheDefinition)[^/]*\.xml$")
"""The names of the parts whose fields name number formats."""


def pivot_renumbered(part: bytes, old: int, new: int) -> bytes:
    """A pivot table's or cache's part whose fields name the number format ``new``, not ``old``."""
    return re.sub(
        rb'(<(?:\w+:)?(?:pivotField|dataField|cacheField)\b[^>]*?\snumFmtId=)"%d"' % old,
        rb'\g<1>"%d"' % new,
        part,
    )


def _style_name(record: str) -> str:
    return _unescape(dict(_ATTR.findall(record)).get("name", "")).casefold()


_SORT_KEYS: dict[str, Callable[[str], Any]] = {"numFmts": _record_id, "cellStyles": _style_name}


def _escape(text: str) -> str:
    return text.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;")


def _unescape(text: str) -> str:
    return (
        text.replace("&quot;", '"').replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
    )


def restyle(
    source: str | os.PathLike[str],
    target: str | os.PathLike[str],
    changes: Mapping[str, Mapping[tuple[int, int], StyleChange]],
    *,
    limits: ReadLimits | None = None,
) -> int:
    """Write ``source`` to ``target`` with cells' formats changed; returns the cells changed.

    ``changes`` maps sheet names to (row, column), 1-based, to the change. Each cell keeps its
    content; ``styles.xml`` gains the records the changes need (or reuses the ones it holds)
    and every other part, the workbook part included, is copied as stored.
    """
    with Book(source, limits) as book:
        rels = book.package.relationships(book.workbook_part)
        part = next(t for typ, t, ext in rels.values() if typ.endswith("/styles") and not ext)
        styles = StylesEdit(book.package.read(part))
    current: dict[str, dict[tuple[int, int], int]] = {}
    with xlio.open(source, limits=limits) as wb:
        for name, cells in changes.items():
            wanted = set(cells)
            found = current.setdefault(name, {})
            for cell in wb[name].cells():
                if (cell.row, cell.column) in wanted:
                    found[cell.row, cell.column] = cell.style
    edits = {
        name: {at: Restyle(styles.cell_format(current[name].get(at, 0), change))
               for at, change in cells.items()}
        for name, cells in changes.items()
    }  # fmt: skip
    return write(source, target, {}, edits=edits, full_calc_on_load=None, limits=limits,
                 replace={part: styles.data()})  # fmt: skip


def _as_color(color: ColorSpec) -> Color:
    """A color given as ``RRGGBB`` text or a :class:`Color`, as a :class:`Color`."""
    if isinstance(color, Color):
        return color
    text = color.lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}|[0-9A-F]{8}", text):
        raise ValueError(f"not a color RRGGBB: {color!r}")
    return Color(rgb=text if len(text) == 8 else "FF" + text)


def differential(change: Change) -> DifferentialFormat:
    """The differential format of the parts ``change`` sets, as a conditional format's.

    As Excel's Format Cells writes one for a rule: a solid fill with no pattern named, its color
    the background (captures ``add_parts`` and ``cf_ui``); a pattern with its color and the color
    behind it.
    """
    font = None
    font_parts = (change.bold, change.italic, change.underline, change.strike, change.color,
                  change.vert_align, change.size, change.font_name)  # fmt: skip
    if any(v is not None for v in font_parts):
        font = Font(
            name=change.font_name,
            size=change.size,
            bold=change.bold,
            italic=change.italic,
            underline=change.underline,
            strike=change.strike,
            color=_as_color(change.color) if change.color is not None else None,
            vert_align=None if change.vert_align == "baseline" else change.vert_align,
        )
    fill = None
    if change.fill is not None or change.fill_pattern not in (None, "none"):
        pattern = change.fill_pattern
        if pattern in (None, "solid"):
            fill = PatternFill(None, None, _as_color(change.fill) if change.fill else None)
        else:
            fill = PatternFill(
                pattern,
                _as_color(change.fill) if change.fill is not None else None,
                _as_color(change.fill_background) if change.fill_background else None,
            )
    border = None
    if change.borders:
        sides: dict[str, BorderSide] = {}
        for name, spec in change.borders.items():
            style, color = spec if isinstance(spec, tuple) else (spec, None)
            sides[name] = BorderSide(style, _as_color(color) if color is not None else None)
        border = Border(**sides)  # type: ignore[arg-type]
    code = None
    if isinstance(change.number_format, str):
        code = change.number_format
    elif change.number_format is not None:  # a built-in format's id: its code, Excel's id later
        number_id = _builtin_id(change.number_format)
        code = next((c for c, n in BUILTIN_FORMATS.items() if n == number_id), None)
        if code is None:
            raise ValueError(f"no code for the built-in number format {number_id}")
    return DifferentialFormat(font=font, number_format=code, fill=fill, border=border)
