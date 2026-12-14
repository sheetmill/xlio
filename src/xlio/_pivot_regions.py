"""Which pivot style elements cover each cell of a pivot table, from its stored layout (internal).

Read from the table as saved, its location and row and column lines (no refresh): each cell gets
the elements of the style that cover it, lowest first, Excel drawing the last over the others
(captures ``pivot_regions`` and ``pivot_regions_more``, Excel for Windows: a style whose every
element has a fill of its own, on compact, outline and tabular tables, each cell's displayed fill
named by its element):

- every cell of the table's location: ``wholeTable``, below the rest;
- the page fields: ``pageFieldLabels`` on a field's name, ``pageFieldValues`` on its item; with
  ``pageWrap`` they stand in groups of that many, down then over (the groups side by side, a
  blank column between) or over then down (the groups one above the other);
- with the style's column headers shown: the row-label cells of each header row but the last:
  ``firstHeaderCell``; the last's, and the top row's other cells: ``headerRow``; each column
  level's row: its subheading (``firstColumnSubheading``, ``secondColumnSubheading``, ...); not
  shown, none of them;
- a column subtotal's header below its own level: ``firstSubtotalColumn`` (by depth);
- an item's line: the row stripes across it (``firstRowStripe`` on even lines, ``secondRowStripe``
  on odd ones, counted over every row line), over the column stripes on its value cells
  (``firstColumnStripe`` on even value columns, ``secondColumnStripe`` on odd); then, with the
  style's row headers shown, a group above the deepest field (compact and outline form)
  ``firstRowSubheading`` (by depth) from its field's column on, a line of the deepest field its
  label cells ``firstColumn``, in tabular form each outer field's column that field's subheading,
  and in outline form the columns left of the line's field ``firstColumn``; its value cells in a
  column subtotal, that subtotal;
- a subtotal line: ``firstSubtotalRow`` (by depth) from its field's column on, the columns left
  of it as on an item's line; a blank line (``insertBlankRow``): ``blankRow`` across it; the grand
  total line: ``totalRow`` across it, over everything;
- with the last column shown, the grand total column below the header's first row (from the top
  when it is the only one): ``lastColumn``, over all but ``totalRow``.
"""

from __future__ import annotations

from typing import Literal

from xlio._clear import parse_box
from xlio._pivot import PivotCellRegion, PivotTable
from xlio._pivot_write import page_places
from xlio._tables import TableStyleElementType

_LEVELS = ("first", "second", "third")
_GRAND, _DATA, _BLANK = "grand", "data", "blank"


def _level(name: str, depth: int) -> TableStyleElementType:
    return f"{_LEVELS[min(depth, 2)]}{name}"  # type: ignore[return-value]


_Lines = tuple[int | None, int | None, Literal[1, 2] | None, Literal[1, 2] | None]


def _stripe(k: int) -> Literal[1, 2]:
    return 2 if k % 2 else 1


def _pages(table: PivotTable, top: int, left: int) -> list[tuple[int, int]]:
    """Each page field's name cell, in the order of ``page_fields``."""
    places, rows, _ = page_places(table)
    return [(top - 1 - rows + row, left + 3 * pair) for row, pair in places]


def _reach(table: PivotTable, height: int, width: int) -> tuple[int, int]:
    """How many rows and columns of the location its own lines reach.

    The header rows and the row lines, the label columns and the column lines (one value
    column where none is stored): a location larger than that (Excel's placeholder of an empty
    table, a file whose lines were not laid out again) is mapped no further, so that the cells
    mapped are bounded by what the file stores.

    Raises:
        ValueError: Header offsets past the location: a file that contradicts itself.
    """
    loc = table.location
    if loc.first_data_row > height or loc.first_data_column > width:
        raise ValueError(f"pivot table {table.name!r}: its header offsets lie past its location "
                         f"{loc.ref}")  # fmt: skip
    tall = loc.first_data_row + len(table.row_items)
    wide = loc.first_data_column + max(len(table.column_items), 1)
    return min(height, max(tall, 1)), min(width, wide)


def regions(table: PivotTable) -> dict[tuple[int, int], PivotCellRegion]:
    """Each cell (1-based row, column) of the table and its page fields: its region."""
    box = parse_box(table.location.ref)
    if box is None:
        return {}
    top, left, bottom, right = box
    loc = table.location
    head_rows = loc.first_data_row  # the header rows: top .. top + first_data_row - 1
    labels = loc.first_data_column  # the row-label columns
    tall, wide = _reach(table, bottom - top + 1, right - left + 1)
    bottom, right = top + tall - 1, left + wide - 1
    style = table.style
    stripes = style is not None and style.show_row_stripes
    column_stripes = style is not None and style.show_column_stripes
    row_heads = style is None or style.show_row_headers
    column_heads = style is None or style.show_column_headers
    last = style is None or style.show_last_column
    rows = list(table.row_fields)  # the values field (-2) a level of its own
    tabular = not table.compact and not table.outline
    out: dict[tuple[int, int], list[TableStyleElementType]] = {}
    lines: dict[tuple[int, int], _Lines] = {}

    def add(r: int, c: int, element: TableStyleElementType) -> None:
        out.setdefault((r, c), []).append(element)

    for r in range(top, bottom + 1):
        for c in range(left, right + 1):
            out[r, c] = ["wholeTable"]
    for r, c in _pages(table, top, left):
        add(r, c, "pageFieldLabels")
        add(r, c + 1, "pageFieldValues")
    grand_columns = [
        left + labels + j for j, line in enumerate(table.column_items) if line.type == _GRAND
    ] or [right]  # without column fields, the table's last column
    column_lines = list(table.column_items)
    for r in range(top, top + head_rows):
        for c in range(left, right + 1):
            j = c - left - labels
            if 0 <= j < len(column_lines):
                lines[r, c] = (None, j, None, None)
            if c < left + labels:  # the row labels' cells: the last header row's are headerRow
                if column_heads:
                    add(r, c, "firstHeaderCell" if r < top + head_rows - 1 else "headerRow")
            elif r == top or not 0 <= j < len(column_lines):
                if column_heads:
                    add(r, c, "headerRow")
            else:
                level = r - top - 1
                head = column_lines[j]
                depth = head.repeat + len(head.members)
                if head.type not in (_DATA, _GRAND) and level > depth - 1:
                    add(r, c, _level("SubtotalColumn", max(depth - 1, 0)))
                elif column_heads:
                    add(r, c, _level("ColumnSubheading", level))
    for i, line in enumerate(table.row_items):
        r = top + head_rows + i
        depth = line.repeat + len(line.members)
        own = 0 if table.compact else min(max(depth - 1, 0), max(labels - 1, 0))
        for c in range(left, right + 1):
            j = c - left - labels
            k = c - left  # the label column, where k < labels
            lines[r, c] = (i, j if 0 <= j < len(column_lines) else None, None, None)
            if line.type == _GRAND:
                add(r, c, "totalRow")
                continue
            if line.type == _BLANK:
                add(r, c, "blankRow")
                continue
            if line.type != _DATA:  # a subtotal line
                if k < own:
                    if row_heads:
                        add(r, c, _level("RowSubheading", k) if tabular else "firstColumn")
                else:
                    add(r, c, _level("SubtotalRow", max(depth - 1, 0)))
                continue
            column = column_lines[j] if 0 <= j < len(column_lines) else None
            if column is not None and column_stripes:
                add(r, c, "secondColumnStripe" if j % 2 else "firstColumnStripe")
            if stripes:
                add(r, c, "secondRowStripe" if i % 2 else "firstRowStripe")
            band = _stripe(j) if column is not None and column_stripes else None
            lines[r, c] = (i, lines[r, c][1], _stripe(i) if stripes else None, band)
            if depth < len(rows) and not tabular:  # a group's line above the deepest field
                if row_heads:
                    add(r, c, "firstColumn" if k < own else _level("RowSubheading", depth - 1))
            elif k < labels:
                if row_heads:
                    outer = tabular and k < len(rows) - 1
                    add(r, c, _level("RowSubheading", k) if outer else "firstColumn")
            elif column is not None and column.type not in (_DATA, _GRAND):
                width = column.repeat + len(column.members)
                add(r, c, _level("SubtotalColumn", max(width - 1, 0)))
    if last:
        for c in grand_columns:
            for r in range(top + 1 if head_rows > 1 else top, bottom + 1):
                if out.get((r, c), [""])[-1] != "totalRow":
                    add(r, c, "lastColumn")
    return {
        k: PivotCellRegion(tuple(v), *lines.get(k, (None, None, None, None)))
        for k, v in out.items()
    }
