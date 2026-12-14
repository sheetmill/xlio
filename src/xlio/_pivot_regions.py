"""Which pivot style elements cover each cell of a pivot table, from its stored layout (internal).

Read from the table as saved, its location and row and column lines (no refresh): each cell gets
the elements of the style that cover it, lowest first, Excel drawing the last over the others
(capture ``pivot_regions``, Excel for Windows: a style whose every element has a fill of its own, on
compact, outline and tabular tables, each cell's displayed fill named by its element):

- the page fields: ``pageFieldLabels`` on a field's name, ``pageFieldValues`` on its item;
- the row-label cells of each header row but the last: ``firstHeaderCell``; the last's, and the
  top row's other cells: ``headerRow``; each column level's row: its subheading
  (``firstColumnSubheading``, ``secondColumnSubheading``, ...), a column subtotal's header below
  its own level ``firstSubtotalColumn`` (by depth);
- a row line of a group above the deepest field (compact and outline form):
  ``firstRowSubheading`` (by depth) across the table; a subtotal line: ``firstSubtotalRow`` (by
  depth) across it; the grand total line: ``totalRow`` across it, over everything;
- a line of the deepest field: its label cells ``firstColumn``, but in tabular form an outer
  field's own column, which is that field's subheading on each line; its value cells
  ``wholeTable``, then the row stripes (``firstRowStripe`` on even lines, ``secondRowStripe`` on
  odd ones, counted over every row line, subheadings and subtotals included), drawn over the
  column stripes (``firstColumnStripe`` on even data columns, ``secondColumnStripe`` on odd);
- the grand total column below the header's first row (from the top when it is the only one):
  ``lastColumn``, over all but ``totalRow``.
"""

from __future__ import annotations

from xlio._clear import parse_box
from xlio._pivot import PivotTable

_LEVELS = ("first", "second", "third")
_GRAND, _DATA = "grand", "data"


def _level(name: str, depth: int) -> str:
    return f"{_LEVELS[min(depth, 2)]}{name}"


def regions(table: PivotTable) -> dict[tuple[int, int], tuple[str, ...]]:
    """Each cell (1-based row, column) of the table and its page fields: its elements in order."""
    box = parse_box(table.location.ref)
    if box is None:
        return {}
    top, left, bottom, right = box
    loc = table.location
    head_rows = loc.first_data_row  # the header rows: top .. top + first_data_row - 1
    labels = loc.first_data_column  # the row-label columns
    style = table.style
    stripes = style is not None and style.show_row_stripes
    column_stripes = style is not None and style.show_column_stripes
    last = style is None or style.show_last_column
    rows = list(table.row_fields)  # the values field (-2) a level of its own
    tabular = not table.compact and not table.outline
    out: dict[tuple[int, int], list[str]] = {}

    def add(r: int, c: int, element: str) -> None:
        out.setdefault((r, c), []).append(element)

    for k, _ in enumerate(table.page_fields):  # one per row above, a blank row between
        r = top - 1 - len(table.page_fields) + k
        add(r, left, "pageFieldLabels")
        add(r, left + 1, "pageFieldValues")
    grand_columns = [
        left + labels + j for j, line in enumerate(table.column_items) if line.type == _GRAND
    ] or [right]  # without column fields, the table's last column
    column_lines = list(table.column_items)
    for r in range(top, top + head_rows):
        for c in range(left, right + 1):
            j = c - left - labels
            if c < left + labels:  # the row labels' cells: the last header row's are headerRow
                add(r, c, "firstHeaderCell" if r < top + head_rows - 1 else "headerRow")
            elif r == top or not 0 <= j < len(column_lines):
                add(r, c, "headerRow")
            else:
                level = r - top - 1
                head = column_lines[j]
                depth = head.repeat + len(head.members)
                if head.type not in (_DATA, _GRAND) and level > depth - 1:
                    add(r, c, _level("SubtotalColumn", max(depth - 1, 0)))
                else:
                    add(r, c, _level("ColumnSubheading", level))
    for i, line in enumerate(table.row_items):
        r = top + head_rows + i
        depth = line.repeat + len(line.members)
        for c in range(left, right + 1):
            if line.type == _GRAND:
                add(r, c, "totalRow")
            elif line.type != _DATA:  # a subtotal line
                add(r, c, _level("SubtotalRow", max(depth - 1, 0)))
            elif depth < len(rows) and not tabular:
                add(r, c, _level("RowSubheading", depth - 1))
            elif c < left + labels:
                level = c - left
                if tabular and level < len(rows) - 1:
                    add(r, c, _level("RowSubheading", level))
                else:
                    add(r, c, "firstColumn")
            else:
                j = c - left - labels
                column = column_lines[j] if 0 <= j < len(column_lines) else None
                add(r, c, "wholeTable")
                if column_stripes:
                    add(r, c, "secondColumnStripe" if j % 2 else "firstColumnStripe")
                if stripes:
                    add(r, c, "secondRowStripe" if i % 2 else "firstRowStripe")
                if column is not None and column.type not in (_DATA, _GRAND):
                    width = column.repeat + len(column.members)
                    add(r, c, _level("SubtotalColumn", max(width - 1, 0)))
    if last:
        for c in grand_columns:
            for r in range(top + 1 if head_rows > 1 else top, bottom + 1):
                if out.get((r, c), [""])[-1] != "totalRow":
                    add(r, c, "lastColumn")
    return {k: tuple(v) for k, v in out.items()}
