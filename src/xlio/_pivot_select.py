"""The pivot areas of a rule made over selected cells of a pivot table's values.

As Excel's New Formatting Rule dialog writes them for its first choice, "Selected cells" (capture
``pivot_conditions_made``, and the four of ``capture/pivot_conditions_selected.py``). The cells
are taken by blocks: the consecutive rows alike (the items of one group, a group's own line, its
subtotal, the grand total) times the consecutive columns alike, each block an area, row by row.
Every row of the table, or every column, its grand total too, is said by naming none.
"""

from __future__ import annotations

from collections.abc import Sequence
from typing import NamedTuple

from xlio._pivot import ALL_ITEMS, PivotTable
from xlio._pivot_write import tabular_rows

__all__ = ["Shape", "areas", "shape"]

Rectangle = tuple[int, int, int, int]
_VALUES = -2
_DATA = 4294967294


class _Block(NamedTuple):
    """Rows or columns alike: the items each field is named with, the innermost last."""

    named: tuple[tuple[int, tuple[int, ...]], ...]  # by field, the values field -2
    kind: str  # item, subtotal, grand or all


class _Line(NamedTuple):
    """A row or a column of the values: the fields it names with their items, and its kind."""

    named: tuple[tuple[int, int], ...]
    kind: str  # item, subtotal, a subtotal function's, grand


class Shape(NamedTuple):
    """A pivot table's values as its part lays them out."""

    first_row: int
    first_column: int
    rows: tuple[_Line, ...]
    columns: tuple[_Line, ...]
    data: int  # how many data fields
    across: bool  # the values field is on the columns
    tabular: bool


def _lines(table: PivotTable, rows: bool) -> tuple[_Line, ...]:
    fields = table.row_fields if rows else table.column_fields
    count, previous, out = len(table.data_fields), (), []  # type: int, tuple[int, ...], list[_Line]
    for line in table.row_items if rows else table.column_items:
        members = (*previous[: line.repeat], *line.members)
        previous = members
        kind = {"data": "item", "default": "subtotal"}.get(line.type, line.type)
        named = []
        for level, field in enumerate(fields):
            if field == _VALUES and count > 1:
                if kind == "item" and level >= len(members):
                    continue  # an item's name, its data fields' lines under it
                if kind == "item" or (kind != "grand" and level < len(members)):
                    named.append((field, members[level]))
                else:
                    named.append((field, line.data_field))
            elif kind != "grand" and level < len(members) and members[level] != ALL_ITEMS:
                named.append((field, members[level]))
        out.append(_Line(tuple(named), kind))
    return tuple(out)


def shape(table: PivotTable) -> Shape | None:
    """The table's values as its part holds them; ``None`` where it is not laid out with any."""
    from xlio._clear import parse_box

    at, box = table.location, parse_box(table.location.ref)
    if box is None or ":" not in at.ref or not table.data_fields or not table.row_items:
        return None
    return Shape(box[0] + at.first_data_row, box[1] + at.first_data_column, _lines(table, True),
                 _lines(table, False), len(table.data_fields), _VALUES in table.column_fields,
                 tabular_rows(table))  # fmt: skip


def _blocks(lines: Sequence[_Line]) -> list[_Block]:
    """The blocks of consecutive ``lines``."""
    out: list[_Block] = []
    for named, kind in lines:
        last = out[-1] if out else None
        if (
            last is not None and named and last.kind == kind and len(last.named) == len(named)
            and [(f, x[0]) for f, x in last.named[:-1]] == list(named[:-1])
            and all(len(x) == 1 for _, x in last.named[:-1]) and last.named[-1][0] == named[-1][0]
        ):  # fmt: skip
            field, items = last.named[-1]
            out[-1] = last._replace(named=(*last.named[:-1], (field, (*items, named[-1][1]))))
        else:
            out.append(_Block(tuple((f, (x,)) for f, x in named), kind))
    return out


def _columns(g: Shape, first: int, last: int) -> list[_Block]:
    """The blocks of the columns ``first`` to ``last`` of the values."""
    if (first, last) == (0, len(g.columns) - 1) and (len(g.columns) > 1 or not g.columns[0].named):
        return [_Block((), "all")]
    out: list[_Block] = []
    for block in _blocks(g.columns[first : last + 1]):
        held = out[-1] if out else None
        if (
            held is not None and g.across and len(block.named) > 1 and held.kind == block.kind
            and block.named[-1] == (_VALUES, tuple(range(g.data))) == held.named[-1]
            and held.named[:-2] == block.named[:-2] and held.named[-2][0] == block.named[-2][0]
        ):  # fmt: skip
            # each item of the field outside the values with all of them: together
            field, items = held.named[-2]
            both = (field, items + block.named[-2][1])
            out[-1] = held._replace(named=(*held.named[:-2], both, held.named[-1]))
            continue
        out.append(block)
    return _with_totals(g.columns, out)


def _with_totals(lines: Sequence[_Line], blocks: list[_Block]) -> list[_Block]:
    """A group's every line and its subtotal below it as Excel writes them: the subtotal alone.

    The rule is then on the subtotal's cells alone (``capture/pivot_conditions_selected.py``,
    ``B6:G8``): Excel's, followed here. Groups whole side by side are one area.
    """
    out: list[_Block] = []
    whole: list[bool] = []
    for block in blocks:
        held = out[-1] if out else None
        if (
            held is not None and block.kind not in ("item", "grand", "all")
            and held.kind == "item" and held.named[:-1] == block.named
            and len(held.named[-1][1]) == _size(lines, held)
        ):  # fmt: skip
            out.pop()
            whole.pop()
            before = out[-1] if out else None
            if before is not None and whole[-1] and before.named[:-1] == block.named[:-1]:
                field, items = before.named[-1]
                out[-1] = before._replace(
                    named=(*before.named[:-1], (field, items + block.named[-1][1]))
                )
                continue
            out.append(block)
            whole.append(True)
            continue
        out.append(block)
        whole.append(False)
    return out


def _size(lines: Sequence[_Line], block: _Block) -> int:
    """How many lines the group of an item block has."""
    outer = [(f, x[0]) for f, x in block.named[:-1]]
    return sum(c.kind == "item" and list(c.named[:-1]) == outer for c in lines)


def _rows(g: Shape, first: int, last: int) -> list[_Block]:
    if (first, last) == (0, len(g.rows) - 1):
        return [_Block((), "all")]
    return _with_totals(g.rows, _blocks(g.rows[first : last + 1]))


def areas(g: Shape, box: Rectangle) -> list[bytes] | None:
    """The areas of the cells of ``box``; ``None`` where they are not all values of the table."""
    top, left = box[0] - g.first_row, box[1] - g.first_column
    bottom, right = box[2] - g.first_row, box[3] - g.first_column
    if top < 0 or left < 0 or bottom >= len(g.rows) or right >= len(g.columns):
        return None
    return [_area(g, r, c) for r in _rows(g, top, bottom) for c in _columns(g, left, right)]


def _area(g: Shape, row: _Block, column: _Block) -> bytes:
    refs: dict[int, tuple[tuple[int, ...], str, bool]] = {}
    for block, axis in ((row, "row"), (column, "column")):
        own = [f for f, _ in block.named if f != _VALUES]  # the last, the total's or the innermost
        innermost = block.named[-1][0] if block.named and block.kind == "item" else None
        for field, items in block.named:
            total = block.kind not in ("item", "grand") and field == own[-1]
            chosen = axis == "row" and not g.tabular and (total or field == innermost)
            refs[field] = (items, block.kind if total else "", chosen)
    if _VALUES not in refs and g.data == 1:
        refs[_VALUES] = ((0,), "", False)
    out = []
    for field in sorted(refs):
        items, kind, selected = refs[field]
        flag = {"": "", "subtotal": ' defaultSubtotal="1"'}.get(kind, f' {kind}Subtotal="1"')
        out.append(f'<reference field="{_DATA if field == _VALUES else field}" count="{len(items)}"'
                   + ("" if selected else ' selected="0"') + flag + ">"
                   + "".join(f'<x v="{x}"/>' for x in items) + "</reference>")  # fmt: skip
    flat = g.tabular or row.kind in ("grand", "all")
    head = ('<pivotArea type="data"' + (' grandRow="1"' if row.kind == "grand" else "")
            + (' grandCol="1"' if column.kind == "grand" else "")
            + (' outline="0"' if flat else "")
            + ' collapsedLevelsAreSubtotals="1" fieldPosition="0"')  # fmt: skip
    if not out:
        return f"{head}/>".encode()
    return (f'{head}><references count="{len(out)}">' + "".join(out)
            + "</references></pivotArea>").encode()  # fmt: skip
