"""The borders Excel draws in the cells of a pivot table without a style.

A table whose ``pivotTableStyleInfo`` names no style has its lines in its cells' formats, redrawn at
each refresh, whatever Excel version made it and whatever borders its cells had (capture
``pivot_no_style``, both platforms). A cell draws its left and its top, the last column its right
and the last row its bottom: gray where an area begins, in the window's background color (white)
inside one, and none between two neighbors of the innermost level in tabular form.
"""

from __future__ import annotations

import itertools
import re
from collections.abc import Callable, Sequence
from typing import Any, Literal, NamedTuple

from xlio._pivot import ALL_ITEMS, PivotTable
from xlio._pivot_formats import _Grid
from xlio._pivot_write import FUNCTIONS, Layout, PivotRefresh, page_places, tabular_form

__all__ = ["Sides", "border_xml", "bordered", "draws_borders", "frame_sides", "table_borders"]

GRAYS = {"windows": "FFABABAB", "mac": "FF999999"}
"""The gray each platform draws with (capture ``pivot_no_style``)."""

Line = Literal["", "gray", "white"]
_Line = tuple[int, tuple[int, ...], str, int | None]


class Sides(NamedTuple):
    """A cell's lines."""

    left: Line = ""
    right: Line = ""
    top: Line = ""
    bottom: Line = ""


def draws_borders(table: PivotTable) -> bool:
    """Whether the table has no style, so that Excel draws its cells' borders."""
    return table.style is None or not table.style.name


def frame_sides(place: int) -> Sides:
    """The lines of an empty table's placeholder cell (``_pivot_write._no_fields``).

    Gray on the outline, white inside (capture ``pivot_shapes``, case ``empty_none``).
    """
    row, column = divmod(place, 3)
    return Sides(
        "gray" if column == 0 else "white", "gray" if column == 2 else "",
        "gray" if row == 0 else "white", "gray" if row == 2 else "",
    )  # fmt: skip


def bordered(styles: Any, xf: str, sides: Sides | None, platform: str) -> str:
    """The cell format ``xf`` with ``sides`` drawn, its border added to ``styles``."""
    if sides is None or not any(sides):
        return xf
    index = styles._index("borders", border_xml(sides, GRAYS[platform]))
    xf = re.sub(r'\bborderId="\d+"', f'borderId="{index}"', xf, count=1)
    head, flags, tail = re.fullmatch(r"(<xf\b[^>]*?)((?: applyAlignment=\"1\")?)(/?>.*)", xf,
                                     re.S).groups()  # type: ignore[union-attr]  # fmt: skip
    return f'{head} applyBorder="1"{flags}{tail}'


def border_xml(sides: Sides, gray: str) -> str:
    """The ``border`` element; ``gray``: the platform's gray (``rgb``)."""

    def side(name: str, line: Line) -> str:
        if not line:
            return f"<{name}/>"
        color = f'rgb="{gray}"' if line == "gray" else 'indexed="65"'
        return f'<{name} style="thin"><color {color}/></{name}>'

    drawn = "".join(map(side, Sides._fields, sides))
    return f"<border>{drawn}<diagonal/></border>"


def _breaks(
    lines: Sequence[_Line], depth: int, folded: Callable[[_Line], bool]
) -> list[tuple[int, bool]]:
    """What separates each line from the one before.

    The outermost level that differs, and whether one of the two is a total of an outer level (a
    grand total, a subtotal) or a collapsed item's own line (``folded``).
    """

    def outer(line: _Line) -> bool:
        return (line[2] == "subtotal" or line[2] in FUNCTIONS) and len(line[1]) < depth

    def total(line: _Line) -> bool:
        return line[2] == "grand" or outer(line) or folded(line)

    out = [(0, True)]
    for before, line in itertools.pairwise(lines):
        same = 0
        a, b = before[1], line[1]
        while same < min(len(a), len(b)) and a[same] == b[same]:
            same += 1
        if outer(line) or line[2] == "blank":  # its label starts at its own level
            same = min(same, len(b) - 1)
        out.append((min(same, max(depth - 1, 0)), total(before) or total(line)))
    return out


def table_borders(
    table: PivotTable, refresh: PivotRefresh, at: Layout
) -> dict[tuple[int, int], Sides]:
    """Each cell's lines, by row and column: the page fields' and the table's."""
    g = _Grid(table, refresh, at)
    out = {
        (at.top - 1 - at.pages + r, at.left + 3 * c + k): Sides("gray", "gray", "gray", "gray")
        for r, c in page_places(table)[0] for k in (0, 1)
    }  # fmt: skip
    if not (g.rows or g.cols or g.data):
        return out
    rows, columns = g.sheet_rows if table.row_fields else [(0, (), "grand", None)], g.sheet_cols
    depth = len(table.row_fields)
    last = depth - 1
    outlined = any(level.outline for level in g.row_levels)
    named = tabular_form(table) or not (
        table._compact_data
        or any(table.fields[i].compact for i in (*g.rows, *g.cols))
    )  # fmt: skip
    inside: Line = "white" if outlined else ""
    height, width = at.bottom - g.first_row + 1, at.right - g.first_column + 1

    def folded(line: _Line) -> bool:
        members = line[1]
        k = len(members) - 1
        if not members or line[2] not in ("item", "parent") or k >= depth - 1:
            return False
        field = table.row_fields[k]
        if field < 0 or members[k] == ALL_ITEMS:
            return False
        items = refresh.items[table.fields[field].name]
        return not [i for i in items if i.type == "data"][members[k]].show_details

    down = _breaks(rows[:height], depth, folded)
    levels = len(g.levels)
    if not columns:  # the data fields alone, or one column of values
        columns = [(0, (d,), "item", d) for d in range(width)]
        levels = 1
    across = _breaks(columns[:width], levels, lambda _: False)

    def start(change: int, total: bool, innermost: int, within: Line) -> Line:
        if total or (within == "" and change < innermost):
            return "gray"
        return within

    lefts = [start(c, total, levels - 1, "") for c, total in across]
    tops = [start(c, total, last, inside) for c, total in down]
    put: dict[tuple[int, int], tuple[Line, Line]] = {}
    # the corner, its last row the row fields' names
    for r in range(at.top, g.first_row):
        for c in range(at.left, g.first_column):
            left: Line = "gray" if c == at.left else "white"
            top: Line = "gray" if r == at.top else "white"
            if r == g.header and g.rows + [0] * g.on_rows:
                top = "gray" if named or c == at.left or r == at.top else "white"
                left = "gray" if named else left
            put[r, c] = left, top
    # the column fields' names, then each level's labels
    heads = g.first_row - at.top
    labels = levels if g.cols or (heads > 1 and g.data > 1) else min(heads, 1)
    for r in range(at.top, g.first_row):
        level = r - (g.first_row - labels)
        for j, line in enumerate(columns[:width]):
            change = across[j][0]
            if level < 0:  # the names' row
                put[r, g.first_column + j] = "gray" if j == 0 else "white", "gray"
                continue
            kind = line[2]
            own = 0 if kind == "grand" else len(line[1]) - 1
            left = "gray" if j == 0 or lefts[j] == "gray" else ""
            if change > level:
                left = "white"
            top = "white" if level > own and kind != "item" else "gray"
            if 0 < level < levels - 1 and line[1][:1] == (ALL_ITEMS,):  # under an empty label
                top = "white"
            put[r, g.first_column + j] = left, top
    # the row labels and the values
    for n, (_, members, kind, _d) in enumerate(rows[:height]):
        r = g.first_row + n
        change = down[n][0]
        for c in range(at.left, g.first_column):
            k = c - at.left
            top = tops[n]
            if outlined:
                left = "gray" if k == 0 else "white"
            else:
                deepest = -1 if kind == "grand" else len(members) - 1
                left = "gray" if k == 0 or k <= deepest else "white"
                if 0 < k <= deepest and members[k] == ALL_ITEMS:  # under a collapsed item
                    left = "white"
                if k < change:
                    top = "white"
            put[r, c] = left, top
        for j in range(width):
            put[r, g.first_column + j] = lefts[j], tops[n]
            if not g.data:  # no values: one area
                put[r, g.first_column + j] = (
                    "gray" if j == 0 else "white", "gray" if n == 0 else "white")  # fmt: skip
    for (r, c), (left, top) in put.items():
        out[r, c] = Sides(left, "gray" if c == at.right else "", top,
                          "gray" if r == at.bottom else "")  # fmt: skip
    return out
