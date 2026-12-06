"""A table style laid over a table's cells: its elements' regions, and the format of each cell.

A table style's elements apply to regions of a table (ECMA-376 Part 1, 18.8.41): the whole table,
row and column stripes over the data rows, the first and last column, the header and totals
rows and their corner cells, stacked in that order, a later element's part winning over an
earlier one's. An element's outer sides lie on its region's outline and its ``horizontal`` and
``vertical`` sides between the region's rows and columns.

Placed per cell as Excel's Convert to Range writes them (capture ``table_convert``, both
platforms): a line two cells share goes to the later of them, the lower cell's ``top`` or the
right cell's ``left``, a later element's line replacing an earlier one's whatever its weight; a
``bottom`` or ``right`` only along the table's last row or column. Into a cell's own format
(:func:`table_change`) the style goes beneath: the cell's own fill, font color, bold, italic,
underline, strikethrough, number format, alignment and border sides win; the style's fill is
written solid, its color as both pattern and background color.
"""

from __future__ import annotations

import itertools
import re
import xml.etree.ElementTree as ET
from collections.abc import Collection
from typing import TYPE_CHECKING, Any

from xlio._restyle import Change
from xlio._styles import Alignment, Border, BorderSide, DifferentialFormat, Font, PatternFill
from xlio._tables import TableStyle, TableStyleElementType
from xlio._types import Color, cell_ref, local

if TYPE_CHECKING:
    from xlio._restyle import StylesEdit
    from xlio._tables import Table

__all__ = ["ELEMENT_ORDER", "Box", "cell_formats", "style_regions", "table_change"]

Box = tuple[int, int, int, int]
"""A rectangle: first row, first column, last row, last column, 1-based."""
ELEMENT_ORDER: tuple[TableStyleElementType, ...] = (
    "wholeTable", "firstColumnStripe", "secondColumnStripe", "firstRowStripe", "secondRowStripe",
    "lastColumn", "firstColumn", "headerRow", "totalRow", "firstHeaderCell", "lastHeaderCell",
    "firstTotalCell", "lastTotalCell",
)  # fmt: skip
"""The elements that apply to a table, in the order that stacks them."""
_ROW_STRIPES: tuple[TableStyleElementType, ...] = ("firstRowStripe", "secondRowStripe")
_COLUMN_STRIPES: tuple[TableStyleElementType, ...] = ("firstColumnStripe", "secondColumnStripe")
_FONT_TAGS = {"b": "bold", "i": "italic", "u": "underline", "strike": "strike", "color": "color",
              "vertAlign": "vert_align", "sz": "size", "name": "name"}  # fmt: skip


def _box(ref: str) -> Box:
    first, _, last = ref.partition(":")
    a, b = cell_ref(first), cell_ref(last or first)
    if a is None or b is None:
        raise ValueError(f"a table's range is not a range: {ref!r}")
    return min(a.row, b.row), min(a.column, b.column), max(a.row, b.row), max(a.column, b.column)


def _bands(indexes: list[int], first: int, second: int) -> list[tuple[int, int]]:
    """The bands over ``indexes``, ``first`` and ``second`` of them by turns: (first, last)."""
    bands: list[tuple[int, int]] = []
    at, sizes = 0, (first, second)
    while at < len(indexes):
        band = indexes[at : at + sizes[len(bands) % 2]]
        bands.append((band[0], band[-1]))
        at += len(band)
    return bands


def style_regions(
    table: Table,
    style: TableStyle,
    *,
    hidden_rows: Collection[int] = (),
    hidden_columns: Collection[int] = (),
) -> tuple[tuple[TableStyleElementType, Box], ...]:
    """Each element of ``style`` that applies to ``table``, with its regions, in stacking order."""
    info = table.style
    if info is None:
        return ()
    r1, c1, r2, c2 = _box(table.ref)
    data_top, data_bottom = r1 + table.header_row_count, r2 - table.totals_row_count
    found: dict[TableStyleElementType, list[Box]] = {}

    def size(kind: TableStyleElementType) -> int:
        element = style.element(kind)
        return max(1, element.size) if element is not None else 1

    if data_top <= data_bottom:
        if info.show_column_stripes:
            columns = [c for c in range(c1, c2 + 1) if c not in hidden_columns]
            bands = _bands(columns, size("firstColumnStripe"), size("secondColumnStripe"))
            for kind, (low, high) in zip(itertools.cycle(_COLUMN_STRIPES), bands):
                found.setdefault(kind, []).append((data_top, low, data_bottom, high))
        if info.show_row_stripes:
            rows = [r for r in range(data_top, data_bottom + 1) if r not in hidden_rows]
            bands = _bands(rows, size("firstRowStripe"), size("secondRowStripe"))
            for kind, (low, high) in zip(itertools.cycle(_ROW_STRIPES), bands):
                found.setdefault(kind, []).append((low, c1, high, c2))
    found["wholeTable"] = [(r1, c1, r2, c2)]
    if info.show_last_column:
        found["lastColumn"] = [(r1, c2, r2, c2)]
    if info.show_first_column:
        found["firstColumn"] = [(r1, c1, r2, c1)]
    if table.header_row_count > 0:
        bottom = r1 + table.header_row_count - 1
        found["headerRow"] = [(r1, c1, bottom, c2)]
        if info.show_first_column:
            found["firstHeaderCell"] = [(r1, c1, bottom, c1)]
        if info.show_last_column:
            found["lastHeaderCell"] = [(r1, c2, bottom, c2)]
    if table.totals_row_count > 0:
        top = r2 - table.totals_row_count + 1
        found["totalRow"] = [(top, c1, r2, c2)]
        if info.show_first_column:
            found["firstTotalCell"] = [(top, c1, r2, c1)]
        if info.show_last_column:
            found["lastTotalCell"] = [(top, c2, r2, c2)]
    return tuple(
        (kind, region)
        for kind in ELEMENT_ORDER
        if style.element(kind) is not None
        for region in found.get(kind, ())
    )


def _font_parts(font: Font) -> dict[str, Any]:
    """The parts a differential format's font sets, by the elements it holds."""
    tags = {local(c.tag) for c in font.source} if font.source is not None else None
    values = {"bold": font.bold, "italic": font.italic, "underline": font.underline,
              "strike": font.strike, "color": font.color, "vert_align": font.vert_align,
              "size": font.size, "name": font.name}  # fmt: skip
    parts = {}
    for tag, name in _FONT_TAGS.items():
        value = values[name]
        if (tag in tags) if tags is not None else value not in (None, False):
            parts[name] = value
    return parts


def _side(side: BorderSide | None) -> BorderSide | None:
    return side if side is not None and side.style != "none" else None


class _Cell:
    __slots__ = ("alignment", "fill", "font", "number_format", "protection")

    def __init__(self) -> None:
        self.font: dict[str, Any] = {}
        self.fill: PatternFill | Any = None
        self.number_format: tuple[int | None, str | None] | None = None
        self.alignment: Alignment | None = None
        self.protection: Any = None


def cell_formats(
    table: Table,
    style: TableStyle,
    *,
    hidden_rows: Collection[int] = (),
    hidden_columns: Collection[int] = (),
) -> dict[tuple[int, int], DifferentialFormat]:
    """Each cell of ``table`` to the format ``style`` gives it; cells it leaves alone left out."""
    r1, c1, r2, c2 = _box(table.ref)
    cells: dict[tuple[int, int], _Cell] = {}
    above: dict[tuple[int, int], BorderSide] = {}  # the line along a cell's top
    left: dict[tuple[int, int], BorderSide] = {}  # along its left side
    for kind, (top, first, bottom, last) in style_regions(
        table, style, hidden_rows=hidden_rows, hidden_columns=hidden_columns
    ):
        element = style.element(kind)
        dxf = element.dxf if element is not None else None
        if dxf is None:
            continue
        font = _font_parts(dxf.font) if dxf.font is not None else {}
        border = dxf.border
        for row in range(top, bottom + 1):
            for column in range(first, last + 1):
                at = (row, column)
                if font or dxf.fill is not None or dxf.number_format_id is not None or (
                    dxf.number_format is not None or dxf.alignment is not None
                    or dxf.protection is not None
                ):  # fmt: skip
                    cell = cells.setdefault(at, _Cell())
                    cell.font.update(font)
                    if dxf.fill is not None:
                        cell.fill = dxf.fill
                    if dxf.number_format_id is not None or dxf.number_format is not None:
                        cell.number_format = (dxf.number_format_id, dxf.number_format)
                    if dxf.alignment is not None:
                        cell.alignment = dxf.alignment
                    if dxf.protection is not None:
                        cell.protection = dxf.protection
                if border is None:
                    continue
                north = _side(border.top if row == top else border.horizontal)
                south = _side(border.bottom if row == bottom else border.horizontal)
                west = _side(border.left if column == first else border.vertical)
                east = _side(border.right if column == last else border.vertical)
                if north is not None:
                    above[at] = north
                if south is not None:
                    above[(row + 1, column)] = south
                if west is not None:
                    left[at] = west
                if east is not None:
                    left[(row, column + 1)] = east
    out: dict[tuple[int, int], DifferentialFormat] = {}
    for row in range(r1, r2 + 1):
        for column in range(c1, c2 + 1):
            at = (row, column)
            sides = (
                left.get(at),
                left.get((row, column + 1)) if column == c2 else None,
                above.get(at),
                above.get((row + 1, column)) if row == r2 else None,
            )
            got = cells.get(at)
            edged = any(
                line is not None
                for line in (*sides, above.get((row + 1, column)), left.get((row, column + 1)))
            )  # a line on any of the cell's edges, whichever cell holds it
            if got is None and not edged:
                continue
            border_out = Border(*sides) if edged else None
            if got is None:
                out[at] = DifferentialFormat(border=border_out)
                continue
            number_id, number_code = got.number_format or (None, None)
            out[at] = DifferentialFormat(
                font=Font(**got.font) if got.font else None,
                number_format_id=number_id,
                number_format=number_code,
                fill=got.fill,
                alignment=got.alignment,
                border=border_out,
                protection=got.protection,
            )
    return out


# The format a cell gets: the style's beneath its own --------------------------------------------

_ATTR = re.compile(r'([\w:]+)="([^"]*)"')


def _record(text: str) -> ET.Element:
    return ET.fromstring(re.sub(r"\s[\w]+:[\w]+=\"[^\"]*\"", "", text))


def _child(element: ET.Element, name: str) -> ET.Element | None:
    return next((c for c in element if local(c.tag) == name), None)


def _own_side(element: ET.Element | None) -> Any:
    if element is None or not element.get("style"):
        return "none"
    color = _child(element, "color")
    return (element.get("style"), Color.read(color) if color is not None else None)


def table_change(edit: StylesEdit, base: int, dxf: DifferentialFormat) -> Change:
    """What to change in cell format ``base`` to lay ``dxf`` beneath it, as Convert to Range."""
    xfs = edit.records["cellXfs"]
    record = xfs[base] if base < len(xfs) else xfs[0]
    attrs = dict(_ATTR.findall(re.match(r"<xf\b([^>]*?)/?>", record)[1]))  # type: ignore[index]
    fonts, fills, borders = edit.records["fonts"], edit.records["fills"], edit.records["borders"]
    own_font = _record(fonts[int(attrs.get("fontId", "0"))])
    normal_font = _record(fonts[0])  # the Normal style's, as Excel keeps it
    fields: dict[str, Any] = {}
    if dxf.font is not None:
        parts = _font_parts(dxf.font)
        own_color, normal_color = _child(own_font, "color"), _child(normal_font, "color")
        own = own_color is not None and (
            normal_color is None or own_color.attrib != normal_color.attrib
        )
        if own:
            fields["color"] = Color.read(own_color)  # type: ignore[arg-type]
        elif parts.get("color") is not None:
            fields["color"] = parts["color"]
        elif own_color is not None:
            fields["color"] = Color.read(own_color)
        for name, tag in (("bold", "b"), ("italic", "i"), ("strike", "strike")):
            if parts.get(name) and _child(own_font, tag) is None:
                fields[name] = True
        if parts.get("underline") and _child(own_font, "u") is None:
            fields["underline"] = parts["underline"]
        if not fields:
            fields["color"] = Color.read(own_color) if own_color is not None else None
    fill = _record(fills[int(attrs.get("fillId", "0"))])
    pattern = _child(fill, "patternFill")
    own_fill = pattern is not None and pattern.get("patternType", "none") != "none"
    if isinstance(dxf.fill, PatternFill) and not own_fill:
        # a differential format's solid color is its bgColor: the cell's pattern color; the
        # cell's background is the format's fgColor, automatic where it has none
        color = dxf.fill.background or dxf.fill.foreground
        if color is not None:
            fields.update(fill=color, fill_pattern="solid")
            if dxf.fill.background is not None and dxf.fill.foreground is not None:
                fields["fill_background"] = dxf.fill.foreground
    if dxf.border is not None:
        own_border = _record(borders[int(attrs.get("borderId", "0"))])
        sides: dict[str, Any] = {}
        for name in ("left", "right", "top", "bottom"):
            side: BorderSide | None = getattr(dxf.border, name)
            mine = _child(own_border, name)
            if side is None or (mine is not None and mine.get("style")):
                continue
            sides[name] = (side.style, side.color)
        if not sides:  # flagged even where no line lands, as Excel flags it
            sides = {name: _own_side(_child(own_border, name)) for name in ("left",)}
        fields["borders"] = sides
    if attrs.get("numFmtId", "0") == "0":
        if dxf.number_format is not None:
            fields["number_format"] = dxf.number_format
        elif dxf.number_format_id is not None:
            fields["number_format"] = dxf.number_format_id
    if dxf.alignment is not None and "applyAlignment" not in attrs:
        a = dxf.alignment
        fields.update(horizontal=a.horizontal, vertical=a.vertical,
                      wrap=a.wrap_text or None, shrink=a.shrink_to_fit or None)  # fmt: skip
    return Change(**fields)
