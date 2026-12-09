"""A pivot table's own formats (``<formats>``), laid on its cells as Excel's refresh lays them.

Behind ``xlio.edit.Sheet.refresh_pivot``. A person's formatting of part of a pivot table is kept as
records, each a differential format (``dxfId``) and the area it covers (``pivotArea``); a refresh
keeps the records as they are and formats the cells again from them (``tests/files/pivot_formats``:
Excel for Windows' refresh of each input, which Excel for Mac's matches cell for cell):

- **Which cells an area covers.** Label cells (``labelOnly``), value cells (``dataOnly``, the
  default) or both. ``type="all"``: every cell of its kind, the whole table for both, the page
  fields' cells above it among the labels (capture ``pivot_formats_pages``); ``origin``: the top
  row over the row-label columns; ``topRight``: the top row right of the column fields' buttons;
  ``button``: the field's button. A normal area covers the grand row or column (``grandRow``,
  ``grandCol``), or the lines its references match: on each axis the lines of the deepest field
  referenced, each referenced field's item among the reference's ``x`` (none: every item; ``x`` is
  the item's position in the field's items); an item with children has its values on the line
  holding its totals; subtotal flags (``defaultSubtotal``, ...) take only a subtotal line of its
  own (subtotals at the bottom, or tabular form), and a reference to the values field (``-2``)
  picks data fields. An axis without references: every line. Labels: the deepest field's, when it
  is the one ``selected``; an item's label in compact form (the area's ``outline`` on) is its own
  line's cell, otherwise its column over the item's lines but its subtotal line; with
  ``defaultSubtotal`` the subtotal line's label. ``offset`` narrows the area to a cell or range of
  the rectangle it covers (``IV``: every column). On the page area (capture
  ``pivot_page_formats``): a button on ``axisPage`` formats its field's name cell; a page reference
  alone in a labels record formats the field's item cell when it names the chosen item or none
  (``selected="0"``: a condition); beside table references, on values and on grand lines, page
  references are conditions on the record.
- **What a cell gets.** The format the pivot gives it, then each record's differential format that
  covers it, in the records' order (a later one wins what both set): a solid fill with its
  colors swapped (its ``bgColor`` the cell fill's ``fgColor``), no pattern as no fill, font
  properties on a copy of the cell's font, a number format in the data field's place (a code
  the workbook lacks added from 164); the pivot's alignment kept;
  a header button so formatted is no longer drawn as one (``pivotButton`` left out).

Anything else is refused by its shape (``ValueError``), as are areas whose cells have not been
captured: outline form, two or more column fields, areas on page fields, data fields beside a
column field, collapsed items, items that move on the refresh, records naming items that are
not data items, missing items dropped (``missingItemsLimit="0"``), and differential formats
setting protection, alignment other than horizontal, or a pattern other than solid or none.
"""

from __future__ import annotations

import dataclasses
import re
import xml.etree.ElementTree as ET
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from xlio._pivot import PivotTable
from xlio._pivot_write import (
    FUNCTIONS,
    Layout,
    PivotRefresh,
    _column_fields,
    chosen_items,
    identity,
    pairs,
    tabular_form,
    value_columns,
)

__all__ = ["PivotFormat", "cell_formats", "read_formats", "restyle"]

_VALUES = 4294967294  # the values field (-2) as an unsigned field index

_AREA = frozenset({
    "field", "type", "dataOnly", "labelOnly", "grandRow", "grandCol", "cacheIndex", "outline",
    "offset", "collapsedLevelsAreSubtotals", "axis", "fieldPosition",
})  # fmt: skip
_SUBTOTALS = frozenset({
    "defaultSubtotal", "sumSubtotal", "countASubtotal", "avgSubtotal", "maxSubtotal",
    "minSubtotal", "productSubtotal", "countSubtotal", "stdDevSubtotal", "stdDevPSubtotal",
    "varSubtotal", "varPSubtotal",
})  # fmt: skip
_REFERENCE = frozenset({"field", "count", "selected", "byPosition", "relative"}) | _SUBTOTALS


@dataclass(frozen=True)
class Reference:
    field: int  # -2: the values field
    selected: bool
    items: tuple[int, ...] | None  # None: every item
    subtotal: bool  # any subtotal flag
    default_subtotal: bool


@dataclass(frozen=True)
class PivotFormat:
    """A record of ``<formats>``: its differential format and its area's settings."""

    dxf: int | None
    kind: str  # pivotArea type
    data_only: bool
    label_only: bool
    outline: bool
    grand_row: bool
    grand_col: bool
    field: int | None
    axis: str | None
    offset: str | None
    references: tuple[Reference, ...]
    position: int | None = None  # fieldPosition
    collapsed: bool = False  # collapsedLevelsAreSubtotals


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _flag(attrib: Mapping[str, str], name: str, default: bool) -> bool:
    value = attrib.get(name)
    return default if value is None else value in ("1", "true")


def read_formats(root: ET.Element) -> tuple[PivotFormat, ...]:
    """The table part's ``<formats>`` records.

    Raises:
        ValueError: A record of a shape not modeled (named in the message).
    """
    out: list[PivotFormat] = []
    for formats in (c for c in root if _local(c.tag) == "formats"):
        for record in formats:
            if _local(record.tag) != "format":
                raise ValueError(f"a pivot format record <{_local(record.tag)}>")
            if record.get("action", "formatting") != "formatting":
                raise ValueError(f"a pivot format whose action is {record.get('action')}")
            areas = [c for c in record if _local(c.tag) == "pivotArea"]
            if len(areas) != 1 or len(record) != 1:
                raise ValueError("a pivot format with children besides its area")
            out.append(_area(record.get("dxfId"), areas[0]))
    return tuple(out)


def _area(dxf: str | None, area: ET.Element) -> PivotFormat:
    a = area.attrib
    if set(a) - _AREA:
        raise ValueError(f"a pivot area with {sorted(set(a) - _AREA)[0]}")
    if _flag(a, "cacheIndex", False):
        raise ValueError("a pivot area by cache index")
    references: list[Reference] = []
    for child in area:
        if _local(child.tag) != "references":
            raise ValueError(f"a pivot area with <{_local(child.tag)}>")
        for ref in child:
            r = ref.attrib
            if _local(ref.tag) != "reference" or set(r) - _REFERENCE:
                raise ValueError("a pivot area reference of another shape")
            if _flag(r, "byPosition", False) or _flag(r, "relative", False):
                raise ValueError("a pivot area reference by position")
            xs = []
            for x in ref:
                if _local(x.tag) != "x" or set(x.attrib) - {"v"}:
                    raise ValueError("a pivot area reference of another shape")
                xs.append(int(x.get("v", "0")))
            index = int(r.get("field", "0"))
            references.append(
                Reference(
                    field=-2 if index == _VALUES else index,
                    selected=_flag(r, "selected", True),
                    items=tuple(xs) if xs else None,
                    subtotal=any(_flag(r, k, False) for k in _SUBTOTALS),
                    default_subtotal=_flag(r, "defaultSubtotal", False),
                )
            )
    field = a.get("field")
    number = None if field is None else int(field)
    return PivotFormat(
        dxf=None if dxf is None else int(dxf),
        kind=a.get("type", "normal"),
        data_only=_flag(a, "dataOnly", True),
        label_only=_flag(a, "labelOnly", False),
        outline=_flag(a, "outline", True),
        grand_row=_flag(a, "grandRow", False),
        grand_col=_flag(a, "grandCol", False),
        field=-2 if number in (_VALUES, -2) else number,
        axis=a.get("axis"),
        offset=a.get("offset"),
        references=tuple(references),
        position=int(a["fieldPosition"]) if "fieldPosition" in a else None,
        collapsed=_flag(a, "collapsedLevelsAreSubtotals", False),
    )


# Which cells ----------------------------------------------------------------------------------


class _Grid:
    """A refreshed table's geometry: where each line, label and value is."""

    def __init__(self, table: PivotTable, refresh: PivotRefresh, at: Layout) -> None:
        self.table = table
        self.rows = [i for i in table.row_fields if i >= 0]
        self.cols = [i for i in table.column_fields if i >= 0]
        self.row_lines = pairs(refresh.row_lines)
        self.col_lines = pairs(refresh.column_lines)
        self.data = len(table.data_fields)
        # the column levels, the values field (-2) one of them where it is on the columns, and
        # each sheet column's (column line, members by level, kind, data field): the layout's
        # (tests/files/pivot_formats_columns)
        self.levels = _column_fields(table) if self.cols else []
        self.vlevel = self.levels.index(-2) if -2 in self.levels else None
        self.sheet_cols = value_columns(table, refresh) if self.cols else []
        self.tabular = tabular_form(table)
        self.top, self.left, self.bottom, self.right = at.top, at.left, at.bottom, at.right
        self.first_row = at.top + at.data_row
        self.first_column = at.left + at.data_column
        self.span = at.data_column  # the row-label columns
        self.header = self.first_row - 1  # the row of the row fields' buttons
        self.pages = [
            (at.top - 1 - at.pages + k, c) for k in range(at.pages) for c in (at.left, at.left + 1)
        ]  # each page field's name and item
        self.page_fields = [p.field for p in table.page_fields]
        self.chosen = chosen_items(table, refresh) if table.page_fields else []

    def page_row(self, field: int) -> int:
        return self.top - 1 - len(self.page_fields) + self.page_fields.index(field)

    def page_matches(self, ref: Reference) -> bool:
        """A page reference matches: no x, or x naming the chosen item ((All) matches no x)."""
        chosen = self.chosen[self.page_fields.index(ref.field)]
        return ref.items is None or (chosen is not None and chosen in ref.items)

    def separate(self, field: int) -> bool:
        """Whether ``field``'s totals are on a subtotal line of their own."""
        f = self.table.fields[field]
        return self.tabular or not f.subtotal_top

    def column_of(self, level: int) -> int:
        return self.left + (level if self.tabular else 0)

    @property
    def on_rows(self) -> bool:
        return -2 in self.table.row_fields

    def sheet_rows(self) -> list[tuple[int, int, int]]:
        """With the values on the rows: each sheet row's (row, line, data field).

        In tabular form each line takes one row per data field.
        """
        return [(self.first_row + i * self.data + d, i, d)
                for i in range(len(self.row_lines)) for d in range(self.data)]  # fmt: skip

    def values(self) -> list[tuple[int, int, int]]:
        """Every value cell: (row line, column line, data field)."""
        if self.on_rows:
            return [(i, 0, d) for _, i, d in self.sheet_rows()]
        if self.cols:  # j: the sheet column's place
            return [(i, k, d or 0) for i in range(len(self.row_lines))
                    for k, (_, _, _, d) in enumerate(self.sheet_cols)]  # fmt: skip
        return [(i, 0, d) for i in range(len(self.row_lines)) for d in range(self.data)]

    def at(self, i: int, j: int, d: int) -> tuple[int, int]:
        if self.on_rows:
            return self.first_row + i * self.data + d, self.first_column
        if self.cols:
            return self.first_row + i, self.first_column + j
        return self.first_row + i, self.first_column + j + d

    def member(self, k: int, level: int) -> int | None:
        """Sheet column ``k``'s member at column level ``level``.

        The data field at the values field's level; ``None`` where the line has none (a
        subtotal's or the grand total's).
        """
        _, members, _, d = self.sheet_cols[k]
        if level == self.vlevel:
            return d or 0
        return members[level] if level < len(members) else None

    def column_picks(self, refs: Sequence[Reference], collapsed: bool) -> set[int]:
        """The sheet columns whose values an area's column references select.

        The values field's reference alone keeps every line of its data fields; references to
        column fields keep the item lines of the matching items (an outer item's whole block,
        not its totals, unlike the rows), or with subtotal flags their subtotal lines; with
        ``collapsedLevelsAreSubtotals`` the lines holding the matching items' totals at the
        deepest level referenced.
        """
        level = {f: k for k, f in enumerate(self.levels)}
        kinds = [kind for _, _, kind, _ in self.sheet_cols]
        every = range(len(self.sheet_cols))

        def matches(k: int) -> bool:
            return all(r.items is None or self.member(k, level[r.field]) in r.items
                       for r in refs)  # fmt: skip

        if not refs:
            return set(every)
        real = [r for r in refs if r.field != -2]
        if not real and collapsed and self.vlevel != len(self.levels) - 1:
            if self.vlevel != 0:  # between column fields: untested
                raise ValueError("a pivot area of the values field between column fields")
            return {k for k in every if kinds[k] == "grand" and matches(k)}  # outermost
        if not real:
            return {k for k in every if matches(k)}
        deepest = max(level[r.field] for r in refs)
        flagged = [r for r in refs if r.subtotal]
        if len(flagged) > 1:
            raise ValueError("a pivot area with two references flagged for subtotals")
        if collapsed:  # flags make no difference
            flagged = []
        if flagged and level[flagged[0].field] != max(level[r.field] for r in real):
            raise ValueError("a pivot area with subtotal flags on a field not the deepest")
        if flagged:  # the values field below it a filter of its subtotal lines
            deepest = level[flagged[0].field]
        carries = [k for k in every if kinds[k] != "grand"
                   and all(self.member(k, level[r.field]) is not None for r in refs)]  # fmt: skip
        if collapsed:
            if deepest == len(self.levels) - 1:  # innermost: every line carrying the item
                pool = [
                    k
                    for k in every
                    if all(self.member(k, level[r.field]) is not None for r in real)
                ]
                if deepest != self.vlevel:  # a real field innermost: its item lines
                    pool = carries
                return {k for k in pool if matches(k)}
            if deepest == self.vlevel:  # the values field outermost: its grand lines
                if deepest != 0:
                    raise ValueError("a pivot area of the values field between column fields")
                return {k for k in every if kinds[k] == "grand" and matches(k)}
            return {k for k in carries if kinds[k] not in ("item", "grand")
                    and self._depth(k) == deepest + 1 and matches(k)}  # fmt: skip
        if flagged:  # its subtotal lines only
            return {k for k in carries if kinds[k] not in ("item", "grand")
                    and self._depth(k) == deepest + 1 and matches(k)}  # fmt: skip
        return {k for k in carries if kinds[k] == "item" and matches(k)}

    def _depth(self, k: int) -> int:
        """How many column levels sheet column ``k``'s line names.

        The values field is counted where the line is inside it; a subtotal's members end at its
        field's level.
        """
        return len(self.sheet_cols[k][1])

    def whole(self) -> set[tuple[int, int]]:
        return {(r, c) for r in range(self.top, self.bottom + 1)
                for c in range(self.left, self.right + 1)}  # fmt: skip


def _matches(members: tuple[int, ...], refs: Sequence[Reference], level: dict[int, int]) -> bool:
    return all(r.items is None or members[level[r.field]] in r.items for r in refs)


def _value_lines(
    g: _Grid, lines: Sequence[tuple[tuple[int, ...], str]], fields: list[int],
    refs: Sequence[Reference],
) -> set[int]:  # fmt: skip
    """The lines of one axis whose values an area's references select."""
    if not refs:
        return set(range(len(lines)))
    level = {f: k for k, f in enumerate(fields)}
    deepest = max(level[r.field] for r in refs)
    flagged = [r for r in refs if r.subtotal]
    if len(flagged) > 1:  # two outer fields': no line (capture pivot_format_shapes)
        if any(level[r.field] == len(fields) - 1 for r in flagged):
            raise ValueError("a pivot area with two references flagged for subtotals")
        return set()
    if flagged and level[flagged[0].field] != deepest:
        raise ValueError("a pivot area with subtotal flags on a field not the deepest")
    out = set()
    for k, (members, kind) in enumerate(lines):
        if kind == "grand" or len(members) != deepest + 1 or not _matches(members, refs, level):
            continue
        if flagged:
            if kind == "subtotal" and g.separate(fields[deepest]):
                out.add(k)
        elif kind == "subtotal" or deepest == len(fields) - 1:
            out.add(k)
    return out


def _values(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    row_refs = [r for r in f.references if r.field in g.rows]
    col_refs = [r for r in f.references if r.field in g.cols]
    data_refs = [r for r in f.references if r.field == -2]
    # beside a grand line: the values field's references filter by data field; a
    # grand column's row references pick its rows, a grand row's column references its columns
    others = [r for r in f.references if r.field != -2]
    if f.grand_row and f.grand_col and others:
        raise ValueError("a pivot area on the grand row and the grand column with references")
    if (f.grand_col and any(r.field not in g.rows for r in others)) or (
        f.grand_row and any(r.field not in g.cols for r in others)
    ):
        raise ValueError("a pivot area on a grand line with references")
    if f.references and (f.grand_row or f.grand_col) and not g.cols:
        raise ValueError("a pivot area on a grand line with references")
    if f.grand_col and not g.cols and g.data > 1:  # no grand column (pivot_format_shapes)
        return set()
    if f.grand_row:
        rows = {k for k, (_, kind) in enumerate(g.row_lines) if kind == "grand"}
    else:  # a grand column's too (win1 gc_rows)
        rows = _value_lines(g, g.row_lines, g.rows, row_refs)
    picked = set(range(g.data))
    if g.cols:  # the columns: the values field a column level
        refs = [*col_refs, *(data_refs if g.vlevel is not None else [])]
        if f.grand_col:
            cols = {k for k, (_, _, kind, _) in enumerate(g.sheet_cols) if kind == "grand"}
            cols &= g.column_picks([r for r in refs if r.field == -2], False)
        elif f.grand_row:  # the grand row under the columns its references pick
            cols = g.column_picks(refs, f.collapsed)
        else:
            cols = g.column_picks(refs, f.collapsed)
        if g.vlevel is None:
            for r in data_refs:
                if r.items is not None:
                    picked &= set(r.items)
        return {g.at(i, k, d) for i, k, d in g.values() if i in rows and k in cols
                and d in picked}  # fmt: skip
    cols = {0}
    for r in data_refs:
        if r.items is not None:
            picked &= set(r.items)
    return {g.at(i, j, d) for i, j, d in g.values() if i in rows and j in cols and d in picked}


def _column_labels(g: _Grid, refs: Sequence[Reference], heads: range) -> set[tuple[int, int]]:
    """The column labels an area selects.

    The deepest referenced level's header row over each matching item line (an outer item's
    whole block, a data field's caption per line), or with subtotal flags each matching
    subtotal line's column down to the last header row.
    """
    level = {f: k for k, f in enumerate(g.levels)}
    marked = [r for r in refs if r.subtotal]
    real = [r for r in refs if r.field != -2]
    if len(marked) > 1 or (marked and level[marked[0].field] != max(level[r.field] for r in real)):
        raise ValueError("a pivot area of labels with subtotal flags on a field not the deepest")
    # a subtotal's label: the values field below the flagged field a filter only
    depth = level[marked[0].field] if marked else max(level[r.field] for r in refs)
    if not any(r.selected for r in refs if level[r.field] == depth):
        return set()  # the deepest one not selected (an outer one selected or not)

    def matches(k: int) -> bool:
        return all(r.items is None or g.member(k, level[r.field]) in r.items for r in refs)

    out: set[tuple[int, int]] = set()
    for k, (_, members, kind, _) in enumerate(g.sheet_cols):
        if marked:
            if kind not in ("item", "grand") and len(members) == depth + 1 and matches(k):
                out |= {(row, g.first_column + k) for row in heads if row >= g.top + 1 + depth}
        elif kind == "item" and matches(k):
            out.add((g.top + 1 + depth, g.first_column + k))
    return out


def _labels(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    # the grand row and column together, or the grand row with column references: values only
    # (capture pivot_grand_formats)
    if f.grand_row and (f.grand_col or f.references):
        if any(r.field not in g.cols and r.field != -2 for r in f.references):
            raise ValueError("a pivot area on a grand line with references")
        return set()
    if f.grand_col and any(r.field != -2 for r in f.references):
        raise ValueError("a pivot area on a grand line with references")
    if f.grand_col and f.references and not g.cols:
        raise ValueError("a pivot area on a grand line with references")
    if f.grand_row:
        rows = [k for k, (_, kind) in enumerate(g.row_lines) if kind == "grand"]
        return {(g.first_row + k, c) for k in rows for c in range(g.left, g.left + g.span)}
    if f.grand_col and not g.cols:  # the values' column is the grand column: its header
        if g.data > 1:  # none with two data fields (pivot_format_shapes, grand_column*)
            return set()
        return {(g.top, g.first_column)}
    placed = {*g.rows, *g.cols, *g.page_fields, -2}
    if any(r.field not in placed for r in f.references):  # a field on no axis shows no labels:
        return set()  # nothing, beside a row item too (capture pivot_formats_rest, lab_none_*)
    row_refs = [r for r in f.references if r.field in g.rows]
    col_refs = [r for r in f.references if r.field in g.cols]
    data_refs = [r for r in f.references if r.field == -2]
    if g.cols:  # the columns: the values field a column level
        side = [*col_refs, *(data_refs if g.vlevel is not None else [])]
        heads = range(g.top + 1, g.top + 1 + len(g.levels))  # the header rows
        if f.grand_col:  # the grand columns' whole height, by data field
            picks = g.column_picks([r for r in side if r.field == -2], False)
            return {(row, g.first_column + k) for k, (_, _, kind, _) in enumerate(g.sheet_cols)
                    if kind == "grand" and k in picks for row in heads}  # fmt: skip
        if row_refs and side:  # the axis of the selected references (H3b)
            rows_selected = any(r.selected for r in row_refs)
            cols_selected = any(r.selected for r in side)
            if rows_selected == cols_selected:
                raise ValueError("a pivot area of labels referring to more than one axis")
            if rows_selected:  # the other axis's unselected references ignored
                side, col_refs, data_refs = [], [], []
            else:
                row_refs = []
        if side:
            return _column_labels(g, side, heads)
    if f.grand_col:
        raise ValueError("a pivot area on the grand column without column fields")
    if not f.references:  # selects no label (capture pivot_col_formats, lab_all)
        return set()
    if sum(map(bool, (row_refs, col_refs, data_refs))) > 1:
        raise ValueError("a pivot area of labels referring to more than one axis")
    if data_refs:
        if g.cols:
            raise ValueError("a pivot area of data field captions beside column fields")
        (ref,) = data_refs
        picked = range(g.data) if ref.items is None else ref.items
        return {(g.top, g.first_column + d) for d in picked if 0 <= d < g.data}
    if not row_refs:
        raise ValueError("a pivot area referring to a field on no axis")
    level = {fi: k for k, fi in enumerate(g.rows)}
    deepest = max(level[r.field] for r in row_refs)
    if any(r.selected != (level[r.field] == deepest) for r in row_refs):
        return set()  # a selected reference not the deepest selects nothing
    field = g.rows[deepest]
    last = g.left + g.span - 1
    out: set[tuple[int, int]] = set()
    flagged = [r for r in row_refs if r.subtotal]
    if flagged:
        if len(flagged) > 1 and deepest < len(g.rows) - 1:  # (capture pivot_format_shapes)
            return set()
        if len(flagged) > 1 or level[flagged[0].field] != deepest:
            raise ValueError(
                "a pivot area of labels with subtotal flags on a field not the deepest"
            )
        if not g.separate(field):
            return set()
        for k, (members, kind) in enumerate(g.row_lines):
            if (
                kind == "subtotal"
                and len(members) == deepest + 1
                and _matches(members, row_refs, level)
            ):
                out |= {(g.first_row + k, c) for c in range(g.column_of(deepest), last + 1)}
        return out
    own = f.outline and not g.tabular
    for k, (members, kind) in enumerate(g.row_lines):
        if kind == "grand" or len(members) < deepest + 1 or not _matches(members, row_refs, level):
            continue
        totals = kind == "subtotal" and len(members) == deepest + 1 and g.separate(field)
        items = [i for i in g.table.fields[field].items if i.type == "data"]
        spot = members[deepest] if len(members) > deepest else -1
        if totals and g.tabular and 0 <= spot < len(items) and not items[spot].show_details:
            # a collapsed item's line in tabular form: its label across the label columns
            out |= {(g.first_row + k, c) for c in range(g.column_of(deepest), last + 1)}
            continue  # (capture pivot_collapsed_formats)
        if totals:
            continue
        if own:
            if len(members) == deepest + 1:
                out |= {(g.first_row + k, c) for c in range(g.column_of(deepest), last + 1)}
        else:
            out.add((g.first_row + k, g.column_of(deepest)))
    return out


def _button(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    if f.grand_col or f.grand_row:
        raise ValueError("a pivot area of a button on a grand line")
    if f.field is not None and f.field < 0:  # the values field's: where its button sits, the
        # Values header on the rows in tabular form, the first caption on the columns
        # (capture pivot_more_formats)
        if f.axis == "axisRow" and -2 in g.table.row_fields and g.tabular:
            return {(g.header, g.left + list(g.table.row_fields).index(-2))}
        if f.axis == "axisCol" and -2 in g.table.column_fields:
            return {(g.top, g.first_column + list(g.table.column_fields).index(-2))}
        if f.axis == "axisValues" and g.data == 1:  # the data field's name, left as it is
            return set()  # (capture pivot_format_shapes, button_values)
        raise ValueError("a pivot area of the values field's button in this shape")
    if f.axis == "axisRow":
        if f.field not in g.rows:
            return set()
        level = g.rows.index(f.field)
        return {(g.header, g.left + (level if g.tabular else 0))}
    if f.axis == "axisCol":
        if f.field not in g.cols:
            return set()
        level = g.levels.index(f.field)  # a cell per field, compact too (pivot_col_formats)
        return {(g.top, g.first_column + level)}
    # the field by cache index; without its axis too (capture pivot_format_shapes)
    if f.axis in ("axisPage", None) and f.field in g.page_fields:
        return {(g.page_row(f.field), g.left)}
    if f.axis is None and f.field not in (*g.rows, *g.cols, *g.page_fields):  # no button drawn
        return set()  # (capture pivot_formats_rest, btn_none*)
    raise ValueError(f"a pivot area of a button on {f.axis or 'no axis'}")


def _page_area(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    """A normal area with page references (capture ``pivot_page_formats``).

    Beside table references, on values and on grand lines, every page reference is a condition
    on the record; alone in a labels record a ``selected`` one formats the field's item cell
    when it matches, a ``selected="0"`` one is a condition; subtotal flags on it format nothing.
    """
    pages = [r for r in f.references if r.field in g.page_fields]
    others = tuple(r for r in f.references if r.field not in g.page_fields)
    if any(r.field == -2 for r in others) and g.vlevel is None:  # among the columns: conditions
        raise ValueError("a pivot area of the values field with page conditions")
    rest = dataclasses.replace(f, references=others)
    if others or f.grand_row or f.grand_col:  # conditions, then the rest as without them
        if not all(g.page_matches(r) for r in pages):
            return set()
        cells: set[tuple[int, int]] = set()
        if not f.label_only:
            cells |= _values(g, rest)
        if f.label_only or not f.data_only:
            cells |= _labels(g, rest)
        return cells
    if any(r.subtotal for r in pages):
        return set()
    cells = set()
    labels = f.label_only or not f.data_only
    if labels and all(g.page_matches(r) for r in pages if not r.selected):  # the item cells
        cells |= {(g.page_row(r.field), g.left + 1) for r in pages
                  if r.selected and g.page_matches(r)}  # fmt: skip
    if not f.label_only and all(g.page_matches(r) for r in pages):  # every value cell
        cells |= {g.at(i, j, d) for i, j, d in g.values()}
    return cells


def _pieces(cells: set[tuple[int, int]]) -> list[set[tuple[int, int]]]:
    """The contiguous pieces of a selection (cells touching by a side)."""
    left = set(cells)
    out = []
    while left:
        piece = {left.pop()}
        grow = list(piece)
        while grow:
            r, c = grow.pop()
            for near in ((r - 1, c), (r + 1, c), (r, c - 1), (r, c + 1)):
                if near in left:
                    left.remove(near)
                    piece.add(near)
                    grow.append(near)
        out.append(piece)
    return out


def _offset(cells: set[tuple[int, int]], offset: str) -> set[tuple[int, int]]:
    """``offset`` applied to each contiguous piece of the selection on its own.

    Relative to the piece's top left, column ``IV`` every column and row 256 every row, and
    nothing in a piece the offset falls outside.
    """
    corners = []
    for part in offset.split(":"):
        m = re.fullmatch(r"([A-Z]{1,3})([0-9]+)", part)
        if m is None:
            raise ValueError(f"a pivot area with offset {offset!r}")
        column = 0
        for ch in m[1]:
            column = column * 26 + ord(ch) - 64
        corners.append((int(m[2]), column))
    (r0, c0), (r1, c1) = corners[0], corners[-1]
    out: set[tuple[int, int]] = set()
    for piece in _pieces(cells):
        top, bottom = min(r for r, _ in piece), max(r for r, _ in piece)
        left, right = min(c for _, c in piece), max(c for _, c in piece)
        if len(piece) != (bottom - top + 1) * (right - left + 1):
            raise ValueError("a pivot area with an offset on cells that are not a rectangle")
        rows = (range(top, bottom + 1) if 256 in (r0, r1)
                else range(top + r0 - 1, top + r1))  # fmt: skip
        columns = (range(left, right + 1) if 256 in (c0, c1)
                   else range(left + c0 - 1, left + c1))  # fmt: skip
        out |= {(r, c) for r in rows for c in columns if (r, c) in piece}
    return out


def _on_rows(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    """A normal area's cells on a table whose values are on the rows, in tabular form.

    The values field is the deepest row level (capture ``pivot_layouts``).
    """
    fields = [r for r in f.references if r.field in g.rows]
    data = [r for r in f.references if r.field == -2]
    if any(r.subtotal for r in f.references) or (f.grand_col and (f.references or f.grand_row)):
        raise ValueError("a pivot area of this shape on a table with its values on the rows")
    if f.grand_col:  # the values' column: its header (labels), every value (pivot_shapes)
        cells: set[tuple[int, int]] = set()
        if f.label_only or not f.data_only:
            cells.add((g.header, g.first_column))
        if not f.label_only:
            cells |= {(row, g.first_column) for row, _, _ in g.sheet_rows()}
        return cells
    level = {fi: k for k, fi in enumerate(g.rows)}
    picked = set(range(g.data))
    for r in data:
        if r.items is not None:
            picked &= set(r.items)
    last = g.left + g.span - 1
    out: set[tuple[int, int]] = set()
    for row, i, d in g.sheet_rows():
        members, kind = g.row_lines[i]
        if f.grand_row:
            if kind == "grand":
                if not f.label_only:
                    out.add((row, g.first_column))
                if f.label_only or not f.data_only:
                    out |= {(row, c) for c in range(g.left, last + 1)}
            continue
        if d not in picked:
            continue
        if not f.label_only:  # values
            deepest = max((level[r.field] for r in fields), default=None)
            if deepest is None:
                ok = True
            else:
                ok = kind != "grand" and len(members) == deepest + 1 and (
                    kind == "subtotal" or deepest == len(g.rows) - 1) and _matches(
                    members, fields, level)  # fmt: skip
            if ok:
                out.add((row, g.first_column))
        if f.label_only or not f.data_only:  # labels
            if kind == "grand":
                continue
            if data and not fields:  # the data fields' names
                out.add((row, last))
            elif fields and not data:  # the deepest field's column over its item's lines
                deepest = max(level[r.field] for r in fields)
                selected = [r for r in fields if r.selected]
                if [level[r.field] for r in selected] != [deepest]:
                    continue
                if kind == "item" and len(members) > deepest and _matches(members, fields, level):
                    out.add((row, g.left + deepest))
            else:
                raise ValueError("a pivot area of labels of this shape on a table with its "
                                 "values on the rows")  # fmt: skip
    return out


def _cells(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    """The cells a record covers."""
    if f.grand_row and not f.grand_col:  # a row field named on the grand row, its items or
        # flags, picks nothing further (capture pivot_format_shapes, grand_field*)
        f = dataclasses.replace(
            f, references=tuple(r for r in f.references if r.field not in g.rows)
        )
    if g.on_rows and f.kind == "normal":
        cells = _on_rows(g, f)
        return cells if f.offset is None else _offset(cells, f.offset)
    if g.on_rows and f.kind not in ("all", "origin", "button"):
        raise ValueError(f"a pivot area of type {f.kind} on a table with its values on the rows")
    if f.kind == "all":
        if f.references or f.grand_row or f.grand_col:
            raise ValueError("a pivot area of type all with references")
        values = {g.at(i, j, d) for i, j, d in g.values()}
        if f.label_only:  # the page fields' cells too (capture pivot_formats_pages)
            cells = g.whole() - values | set(g.pages)
        elif f.data_only:
            cells = values
        else:
            cells = g.whole() | set(g.pages)
    elif f.kind == "origin":  # above the row fields' buttons, or above the values without
        # row fields (capture pivot_axis_formats)
        last = g.header - 1 if g.rows else g.first_row - 1
        cells = {(r, c) for r in range(g.top, last + 1) for c in range(g.left, g.left + g.span)}
    elif f.kind == "topRight":
        # without column fields from the values' header (capture pivot_axis_formats)
        start = g.first_column + len(
            g.levels or g.cols
        )  # right of a cell per column field, compact
        # too (capture pivot_col_formats, topright)
        cells = {(g.top, c) for c in range(start, g.right + 1)}
    elif f.kind == "button":
        cells = _button(g, f)
    elif f.kind == "normal" and any(r.field in g.page_fields for r in f.references):
        cells = _page_area(g, f)
    elif f.kind == "normal":
        cells = set()
        if not f.label_only:
            cells |= _values(g, f)
        if f.label_only or not f.data_only:
            cells |= _labels(g, f)
    else:
        raise ValueError(f"a pivot area of type {f.kind}")
    return cells if f.offset is None else _offset(cells, f.offset)


def _check(
    table: PivotTable, refresh: PivotRefresh, formats: Sequence[PivotFormat], drops: bool
) -> None:
    """Refuse a table whose formats' cells have not been captured."""
    placed = [table.fields[i] for i in (*table.row_fields, *table.column_fields) if i >= 0]
    if any(not f.compact and f.outline for f in placed):
        raise ValueError("pivot formats on a table in outline form")
    columns = list(table.column_fields)
    if -2 in columns[1:-1]:  # untested shapes beside the values field among the column fields
        raise ValueError("pivot formats on a table with its values field between column fields")
    if -2 in columns and any(not i.show_details for c in columns if c >= 0
                             for i in table.fields[c].items):  # fmt: skip
        raise ValueError("pivot formats beside collapsed column items and the values field")
    if any(line.type in FUNCTIONS for line in (*refresh.row_lines, *refresh.column_lines)):
        raise ValueError("pivot formats on a table with subtotals by function")
    pages = {p.field for p in table.page_fields}
    if -2 in table.row_fields and not tabular_form(table):
        raise ValueError("pivot formats on a table with its values on the rows, compact")
    if -2 in table.row_fields and (table.row_fields[-1] != -2 or table.column_fields):
        # the geometry of capture pivot_layouts: the values field last, no column fields
        raise ValueError("pivot formats on a table with its values on the rows, not last or "
                         "beside column fields")  # fmt: skip
    for record in formats:
        if (
            record.kind == "button"
            and record.axis is not None
            and ((record.field in pages) != (record.axis == "axisPage"))
        ):
            raise ValueError("a pivot format on a page field's button off the page axis")
        if record.kind == "button" and record.axis == "axisPage" and record.field is not None:
            index = [p.field for p in table.page_fields].index(record.field)
            if record.position not in (None, index):  # Excel rewrites it on a refresh
                raise ValueError("a pivot format on a page field's button at another position")
        for ref in record.references:
            if ref.field == -2:
                if ref.items is not None and max(ref.items) >= len(table.data_fields):
                    raise ValueError("a pivot format naming a data field the table lacks")
                continue
            if not 0 <= ref.field < len(table.fields):
                raise ValueError("a pivot format naming a field the table lacks")
            old = [i for i in table.fields[ref.field].items if i.type == "data"]
            name = table.fields[ref.field].name
            new = [i for i in refresh.items.get(name, ()) if i.type == "data"]
            if drops:  # renumbered to the new items already (remapped)
                old = new
            if not old and _off_axes(table, ref.field):  # dropped by the refresh (remapped)
                continue
            if ref.items is not None and max(ref.items) >= len(old):
                raise ValueError("a pivot format naming an item that is not a data item")


def _moves(table: PivotTable, refresh: PivotRefresh, field: int) -> dict[int, int]:
    """A field's items' new places after a refresh, by their old."""
    old = [i for i in table.fields[field].items if i.type == "data"]
    new = [i for i in refresh.items.get(table.fields[field].name, ()) if i.type == "data"]
    places = {identity(i.value): k for k, i in enumerate(new)}
    return {k: places[identity(i.value)] for k, i in enumerate(old) if identity(i.value) in places}


def _off_axes(table: PivotTable, field: int) -> bool:
    """Whether a pivot field is on no axis."""
    pages = {p.field for p in table.page_fields}
    return field not in (*table.row_fields, *table.column_fields, *pages)


def remapped(
    table: PivotTable, refresh: PivotRefresh, formats: Sequence[PivotFormat]
) -> list[PivotFormat | None]:
    """The records with their items renumbered to their places after a refresh.

    As Excel rewrites them (capture ``pivot_missing_formats``): each item named by its new
    place, a record naming only items gone dropped (``None``).
    """
    out: list[PivotFormat | None] = []
    for record in formats:
        refs: list[Reference | None] = []
        for ref in record.references:
            if ref.items is None or not 0 <= ref.field < len(table.fields):
                refs.append(ref)
                continue
            olds = [i for i in table.fields[ref.field].items if i.type == "data"]
            if not olds and _off_axes(table, ref.field):  # an item of a field without items:
                refs.append(None)  # the record dropped (capture pivot_formats_rest, lab_none_*)
                continue
            if max(ref.items) >= len(olds):
                raise ValueError("a pivot format naming an item that is not a data item")
            moves = _moves(table, refresh, ref.field)
            items = tuple(moves[x] for x in ref.items if x in moves)
            refs.append(dataclasses.replace(ref, items=items) if items else None)
        kept = [r for r in refs if r is not None]
        out.append(dataclasses.replace(record, references=tuple(kept))
                   if len(kept) == len(refs) else None)  # fmt: skip
    return out


def remapped_xml(data: bytes, table: PivotTable, refresh: PivotRefresh) -> bytes:
    """The table part with its ``<formats>`` renumbered as :func:`remapped` renumbers them."""
    found = re.search(rb"<formats\b[^>]*>(.*?)</formats>", data, re.S)
    if found is None:
        return data
    blocks = re.findall(rb"<format\b.*?</format>", found[1], re.S)
    kept = []
    for block in blocks:
        dropped = False

        def renumber(m: re.Match[bytes]) -> bytes:
            nonlocal dropped
            field = int(m[2])
            xs = [int(v) for v in re.findall(rb'<x v="(\d+)"/>', m[4])]
            if not xs or not 0 <= field < len(table.fields):
                return m[0]
            moves = _moves(table, refresh, field)
            new = [moves[x] for x in xs if x in moves]
            if new == xs:
                return m[0]
            if not new:
                dropped = True
                return m[0]
            head = re.sub(rb'\scount="\d+"', b"", m[1]) + b' count="%d"' % len(new)
            return head + m[3] + b"".join(b'<x v="%d"/>' % v for v in new) + b"</reference>"

        block = re.sub(rb'(<reference\b[^>]*?field="(\d+)"[^>]*?)(>)(.*?)</reference>', renumber,
                       block, flags=re.S)  # fmt: skip
        if not dropped:
            kept.append(block)
    if not kept:  # none left: the list goes
        return data[: found.start()] + data[found.end() :]
    body = b'<formats count="%d">' % len(kept) + b"".join(kept) + b"</formats>"
    return data[: found.start()] + body + data[found.end() :]


def positioned_xml(data: bytes, table: PivotTable) -> bytes:
    """The table part with each column-axis record placed at its field's column index.

    As a refresh rewrites ``fieldPosition`` on a record of the column axis that names a field
    (a button's, a grand line's).
    """
    fields = list(table.column_fields)
    pages = [p.field for p in table.page_fields]

    def place(m: re.Match[bytes]) -> bytes:
        area = m[0]
        found = re.search(rb'\sfield="(-?\d+)"', area)
        if found is None:
            return area
        field = int(found[1])
        if b' type="button"' in area and b" axis=" not in area and field in pages:
            # a page field's button without its axis (capture pivot_format_shapes)
            area = re.sub(rb'\sfieldPosition="\d+"', b"", area, count=1)
            end = b"/>" if area.endswith(b"/>") else b">"
            return area[: -len(end)] + b' axis="axisPage" fieldPosition="%d"' % (
                pages.index(field)) + end  # fmt: skip
        if b'axis="axisCol"' not in area:
            return area
        field = -2 if field == _VALUES else field
        if field not in fields:
            return area
        position = b'fieldPosition="%d"' % fields.index(field)
        if b"fieldPosition=" in area:
            return re.sub(rb'fieldPosition="\d+"', position, area, count=1)
        return area[:-1] + b" " + position + b">" if not area.endswith(b"/>") else (
            area[:-2] + b" " + position + b"/>")  # fmt: skip

    return re.sub(rb"<pivotArea\b[^>]*>", place, data)


def cell_formats(
    table: PivotTable,
    refresh: PivotRefresh,
    at: Layout,
    formats: Sequence[PivotFormat],
    drops_missing: bool = False,
) -> dict[tuple[int, int], list[tuple[int, frozenset[str]]]]:
    """Each covered cell's differential formats, in the records' order.

    Each comes with the cell's sides on the outline of the record's cells. ``drops_missing``:
    the cache's ``missingItemsLimit`` is 0, which renumbers the records' items.

    Raises:
        ValueError: A table or record outside the shapes captured (named).
    """
    # the records' items renumbered to their places after the refresh, as Excel renumbers them
    # (captures pivot_missing_formats, pivot_more_formats)
    formats = [f for f in remapped(table, refresh, formats) if f is not None]
    _check(table, refresh, formats, True)
    g = _Grid(table, refresh, at)
    out: dict[tuple[int, int], list[tuple[int, frozenset[str]]]] = {}
    for record in formats:
        cells = _cells(g, record)
        if record.dxf is None:
            continue
        for r, c in sorted(cells):
            # the sides on the outline of the cells the record covers (its borders draw it:
            # capture pivot_formats_styles)
            outer = frozenset(side for side, near in (("left", (r, c - 1)), ("right", (r, c + 1)),
                                                      ("top", (r - 1, c)), ("bottom", (r + 1, c)))
                              if near not in cells)  # fmt: skip
            out.setdefault((r, c), []).append((record.dxf, outer))
    return out


# What they get --------------------------------------------------------------------------------

_FONT_ORDER = ("b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign",
               "sz", "color", "name", "family", "charset", "scheme")  # fmt: skip
_XF_ORDER = ("numFmtId", "fontId", "fillId", "borderId", "xfId", "quotePrefix", "pivotButton",
             "applyNumberFormat", "applyFont", "applyFill", "applyBorder", "applyAlignment",
             "applyProtection")  # fmt: skip


def _elements(text: str) -> list[tuple[str, str]]:
    return [(m[1], m[0]) for m in re.finditer(r"<(\w+)\b[^>]*?(?:/>|>.*?</\1>)", text, re.S)]


def _inner(record: str) -> str:
    m = re.match(r"<\w+\b[^>]*?(?:/>|>(.*)</\w+>)$", record.strip(), re.S)
    return (m[1] or "") if m else ""


def _font(base: str, change: str) -> str:
    have = dict(_elements(_inner(base)))
    have.update(_elements(_inner(change)))
    unknown = set(have) - set(_FONT_ORDER)
    if unknown:
        raise ValueError(f"a pivot format's font with <{sorted(unknown)[0]}>")
    return "<font>" + "".join(have[k] for k in _FONT_ORDER if k in have) + "</font>"


def _fill(change: str) -> str:
    """A differential fill as the cell's.

    No pattern is no fill; a solid one has its colors swapped, the differential ``bgColor`` the
    cell's ``fgColor`` and its ``fgColor`` (indexed 64 without one) the cell's ``bgColor``
    (capture ``pivot_formats``, both platforms).
    """
    pattern = re.search(r"<patternFill\b([^>]*)(?:/>|>(.*?)</patternFill>)", change, re.S)
    if pattern is None:
        raise ValueError("a pivot format's fill of another kind")
    kind = re.search(r'patternType="([^"]*)"', pattern[1])
    colors = dict(_elements(pattern[2] or ""))
    if kind is not None and kind[1] == "none":
        return '<fill><patternFill patternType="none"/></fill>'
    if (
        (kind is not None and kind[1] != "solid")
        or "bgColor" not in colors
        or (set(colors) - {"bgColor", "fgColor"})
    ):
        raise ValueError("a pivot format's fill other than solid or none")
    front = colors["bgColor"].replace("<bgColor", "<fgColor", 1)
    back = colors.get("fgColor", '<fgColor indexed="64"/>').replace("<fgColor", "<bgColor", 1)
    return f'<fill><patternFill patternType="solid">{front}{back}</patternFill></fill>'


_SIDES = ("left", "right", "top", "bottom")


def _border(base: str, change: str, outer: frozenset[str]) -> str:
    """The cell's border with the differential border's sides on the outline laid on it.

    Only the sides on the outline of the record's cells (``<left/>`` an empty side); the others
    as the cell had them.
    """
    have = dict(_elements(_inner(base)))
    given = dict(_elements(_inner(change)))
    if set(given) - {*_SIDES, "vertical", "horizontal"}:
        raise ValueError(f"a pivot format's border with <{sorted(set(given) - set(_SIDES))[0]}>")
    inner = {"left": "vertical", "right": "vertical", "top": "horizontal", "bottom": "horizontal"}
    for side in _SIDES:
        if side in given and side in outer:
            have[side] = given[side]
        elif side not in outer and inner[side] in given:  # between the record's cells: the
            line = given[inner[side]]  # inner lines' style (capture pivot_more_formats)
            have[side] = re.sub(rf"^<{inner[side]}\b", f"<{side}", line).replace(
                f"</{inner[side]}>", f"</{side}>"
            )
    parts = [have.get(side, f"<{side}/>") for side in (*_SIDES, "diagonal")]
    return "<border>" + "".join(parts) + "</border>"


_ALIGNMENT = ("horizontal", "vertical", "textRotation", "wrapText", "indent", "relativeIndent",
              "justifyLastLine", "shrinkToFit", "readingOrder")  # fmt: skip


_ALIGNMENT_DEFAULTS = {"horizontal": "general", "vertical": "bottom", "textRotation": "0",
                       "wrapText": "0", "indent": "0", "relativeIndent": "0",
                       "justifyLastLine": "0", "shrinkToFit": "0", "readingOrder": "0"}  # fmt: skip


def _alignment(body: str, change: str) -> str:
    """The cell's alignment with the differential one's laid on it, or ``""`` for none.

    Each attribute given replaces the cell's; those then at their defaults are left out, the
    element too when none is left (Excel's full form takes a label's left alignment away:
    capture ``pivot_formats_rest``).
    """
    have = re.search(r"<alignment\b([^>]*)/>", body)
    attrs = dict(re.findall(r'(\w+)="([^"]*)"', have[1])) if have else {}
    given = dict(re.findall(r'(\w+)="([^"]*)"', change))
    if set(given) - set(_ALIGNMENT):
        raise ValueError(
            f"a pivot format's alignment setting {sorted(set(given) - set(_ALIGNMENT))[0]}"
        )
    attrs.update(given)
    kept = [k for k in _ALIGNMENT if k in attrs and attrs[k] != _ALIGNMENT_DEFAULTS[k]]
    if not kept:
        return ""
    return "<alignment " + " ".join(f'{k}="{attrs[k]}"' for k in kept) + "/>"


def restyle(styles: Any, xf: str, dxf: str, outer: frozenset[str] = frozenset(_SIDES)) -> str:
    """Cell format ``xf`` with differential format ``dxf`` laid on it.

    ``styles``: the workbook's ``StylesEdit``, which gains the fonts, fills, borders and number
    formats needed; ``outer``: the cell's sides on the outline of the record's cells, where its
    borders go.
    """
    head = re.match(r"<xf\b([^>]*?)(/?)>", xf)
    if head is None:
        raise ValueError("a cell format of another shape")
    attrs = dict(re.findall(r'(\w+)="([^"]*)"', head[1]))
    body = "" if head[2] else xf[head.end() : xf.rindex("</xf>")]
    for name, element in _elements(_inner(dxf)):
        if name == "font":
            fonts = styles.records["fonts"]
            base = fonts[int(attrs.get("fontId", "0"))] if fonts else "<font/>"
            attrs["fontId"] = str(styles._index("fonts", _font(base, element)))
            attrs["applyFont"] = "1"
        elif name == "fill":
            attrs["fillId"] = str(styles._index("fills", _fill(element)))
            attrs["applyFill"] = "1"
        elif name == "numFmt":
            code = re.search(r'formatCode="([^"]*)"', element)
            if code is None:
                raise ValueError("a pivot format's number format without a code")
            from xml.sax.saxutils import unescape

            number = styles.number_format_id(unescape(code[1], {"&quot;": '"'}))
            attrs["numFmtId"] = str(number)
            attrs["applyNumberFormat"] = "1"
        elif name == "border":
            borders = styles.records["borders"]
            base = borders[int(attrs.get("borderId", "0"))] if borders else "<border/>"
            attrs["borderId"] = str(styles._index("borders", _border(base, element, outer)))
            attrs["applyBorder"] = "1"
        elif name == "alignment":
            body = _alignment(body, element)
            attrs["applyAlignment"] = "1"
        else:
            raise ValueError(f"a pivot format setting {name}")
    attrs.pop("pivotButton", None)  # a formatted button is drawn as a cell (case whole)
    text = " ".join(f'{k}="{attrs[k]}"' for k in _XF_ORDER if k in attrs)
    extra = " ".join(f'{k}="{v}"' for k, v in attrs.items() if k not in _XF_ORDER)
    text = text + (" " + extra if extra else "")
    return f"<xf {text}/>" if not body else f"<xf {text}>{body}</xf>"
