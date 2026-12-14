"""Which pivot style elements cover each cell of a pivot table, from its stored layout (internal).

Read from the table as saved, its location and row and column lines (no refresh): each cell gets
every element of the style that covers it, in the order Excel draws them (:data:`ORDER`, bottom
first). Captures, Excel for Windows, a style whose every element has a fill of its own (and a
border): ``pivot_regions`` and ``pivot_regions_more`` read the element drawn on top in each cell
of 22 tables; ``pivot_layers_compact`` and its twins the ones beneath on five, the style
peeled from the top case by case, and each element's extent, a style listing it alone
(``pivot_layers_alone_compact`` and its twins):

- ``wholeTable``: every cell of the table's location, and the page fields' cells;
- the page fields: ``pageFieldLabels`` on a field's name, ``pageFieldValues`` on its item; with
  ``pageWrap`` they stand in groups of that many, down then over (the groups side by side, a
  blank column between) or over then down (the groups one above the other);
- with the style's column headers shown, every cell of the header rows: ``headerRow``; the
  row-label cells of each header row but the last: ``firstHeaderCell``; each column level's row
  of a column line but the grand total's: its subheading (``firstColumnSubheading``, ...), to
  a column subtotal's own level; not shown, none of them;
- a column subtotal's column, from the first row of column items to the bottom:
  ``firstSubtotalColumn`` (by depth);
- every row line: the row stripes across it (``firstRowStripe`` on even lines,
  ``secondRowStripe`` on odd ones, counted over every row line), the column stripes on its value
  cells (``firstColumnStripe`` on even value columns, ``secondColumnStripe`` on odd);
- with the style's row headers shown, every cell of the label columns, from the location's top
  row to its bottom: ``firstColumn``;
- with the row headers shown, a group's line above the deepest field (compact and outline form):
  ``firstRowSubheading`` (by depth) from its field's column on; in tabular form each outer
  field's label column that field's subheading, on item and subtotal lines;
- a subtotal line: ``firstSubtotalRow`` (by depth) from its field's column on; a blank line
  (``insertBlankRow``): ``blankRow`` across it; the grand total line: ``totalRow`` across it;
- with the last column shown, the grand total column below the header's first row (from the top
  when it is the only one) to the bottom: ``lastColumn``.

Not captured: stripes and the first column on blank lines (given them as on other lines),
stripes wider than one line, and the subtotal elements with the style's headers off (kept).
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


ORDER: tuple[TableStyleElementType, ...] = (
    "wholeTable",
    "firstColumnStripe",
    "secondColumnStripe",
    "firstRowStripe",
    "secondRowStripe",
    "firstColumn",
    "headerRow",
    "firstHeaderCell",
    "lastHeaderCell",
    "firstTotalCell",
    "lastTotalCell",
    "firstSubtotalColumn",
    "secondSubtotalColumn",
    "thirdSubtotalColumn",
    "firstSubtotalRow",
    "secondSubtotalRow",
    "thirdSubtotalRow",
    "blankRow",
    "firstColumnSubheading",
    "secondColumnSubheading",
    "thirdColumnSubheading",
    "firstRowSubheading",
    "secondRowSubheading",
    "thirdRowSubheading",
    "pageFieldLabels",
    "pageFieldValues",
    "lastColumn",
    "totalRow",
)
"""The order Excel draws a pivot style's elements in, bottom first, where two cover one cell
(captures ``pivot_layers_compact`` and ``pivot_layers_alone_compact``, and their outline,
tabular, columns and deep_tabular twins): ECMA-376's order of the element types, but the
stripes, the first column and the header row beneath the rest, and the last column and the
total row over everything."""
_RANK = {name: k for k, name in enumerate(ORDER)}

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
    out: dict[tuple[int, int], set[TableStyleElementType]] = {}
    lines: dict[tuple[int, int], _Lines] = {}

    def add(r: int, c: int, element: TableStyleElementType) -> None:
        out.setdefault((r, c), set()).add(element)

    for r in range(top, bottom + 1):
        for c in range(left, right + 1):
            add(r, c, "wholeTable")
    for r, c in _pages(table, top, left):  # wholeTable beneath them too
        for k, element in ((0, "pageFieldLabels"), (1, "pageFieldValues")):
            add(r, c + k, "wholeTable")
            add(r, c + k, element)  # type: ignore[arg-type]
    column_lines = list(table.column_items)
    grand_columns = [
        left + labels + j for j, line in enumerate(column_lines) if line.type == _GRAND
    ] or [right]  # without column fields, the table's last column
    subtotal_columns = {  # each column subtotal's column and its depth
        left + labels + j: line.repeat + len(line.members)
        for j, line in enumerate(column_lines)
        if line.type not in (_DATA, _GRAND)
    }
    for c, depth in subtotal_columns.items():  # from the column items' rows to the bottom
        for r in range(top + 1, bottom + 1):
            add(r, c, _level("SubtotalColumn", max(depth - 1, 0)))
    for r in range(top, top + head_rows):
        for c in range(left, right + 1):
            j = c - left - labels
            if c < left + labels and row_heads:  # the label columns from the top
                add(r, c, "firstColumn")
            if 0 <= j < len(column_lines):
                lines[r, c] = (None, j, None, None)
            if not column_heads:
                continue
            add(r, c, "headerRow")
            if c < left + labels:  # the row labels' cells of each header row but the last
                if r < top + head_rows - 1:
                    add(r, c, "firstHeaderCell")
            elif r > top and 0 <= j < len(column_lines) and c not in grand_columns:
                level = r - top - 1
                head = column_lines[j]
                depth = head.repeat + len(head.members)
                if head.type == _DATA or level <= depth - 1:
                    add(r, c, _level("ColumnSubheading", level))
    for i, line in enumerate(table.row_items):
        r = top + head_rows + i
        depth = line.repeat + len(line.members)
        own = 0 if table.compact else min(max(depth - 1, 0), max(labels - 1, 0))
        for c in range(left, right + 1):
            j = c - left - labels
            k = c - left  # the label column, where k < labels
            value = j >= 0
            row_band = _stripe(i) if stripes else None
            column_band = _stripe(j) if value and column_stripes else None
            column = j if 0 <= j < len(column_lines) else None
            lines[r, c] = (i, column, row_band, column_band)
            if column_band is not None:
                add(r, c, "secondColumnStripe" if j % 2 else "firstColumnStripe")
            if row_band is not None:
                add(r, c, "secondRowStripe" if i % 2 else "firstRowStripe")
            if not value and row_heads:
                add(r, c, "firstColumn")
            if line.type == _GRAND:
                add(r, c, "totalRow")
            elif line.type == _BLANK:
                add(r, c, "blankRow")
            elif line.type != _DATA:  # a subtotal line
                if k >= own:
                    add(r, c, _level("SubtotalRow", max(depth - 1, 0)))
                elif tabular and row_heads:
                    add(r, c, _level("RowSubheading", k))
            elif not row_heads:
                continue
            elif depth < len(rows) and not tabular:  # a group's line above the deepest field
                if k >= own:
                    add(r, c, _level("RowSubheading", depth - 1))
            elif tabular and not value and k < len(rows) - 1:
                add(r, c, _level("RowSubheading", k))
    if last:
        for c in grand_columns:
            for r in range(top + 1 if head_rows > 1 else top, bottom + 1):
                add(r, c, "lastColumn")
    return {
        k: PivotCellRegion(
            tuple(sorted(v, key=_RANK.__getitem__)), *lines.get(k, (None, None, None, None))
        )
        for k, v in out.items()
    }
