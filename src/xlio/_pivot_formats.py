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
  the item's position in the field's items). An item's values (captures
  ``pivot_formats_rows``, ``pivot_function_formats``) are, with ``outline="0"``, its whole block
  of lines but its own subtotals; with ``outline`` on, the block's first line; with
  ``collapsedLevelsAreSubtotals`` the lines holding its totals. Subtotal flags
  (``defaultSubtotal``, ``sumSubtotal``, ...) select only the deepest field's subtotal lines of
  their own (below its groups, or in tabular form), each flag its function's, and a reference to
  the values field (``-2``) picks data fields. An axis without references: every line. Labels: the
  deepest field's, when it is the one ``selected``; an item's label in compact form (the area's
  ``outline`` on) is its own line's cell, otherwise its column over the item's lines but its
  subtotal line; with ``defaultSubtotal`` the subtotal line's label. ``offset`` narrows the area
  to a cell or range of the rectangle it covers (``IV``: its last column, 256: its last row). On
  the page area (capture ``pivot_page_formats``): a button on ``axisPage`` formats its field's
  name cell; a page reference alone in a labels record formats the field's item cell when it names
  the chosen item or none (``selected="0"``: a condition); beside table references, on values and
  on grand lines, page references are conditions on the record. With the values field on the rows
  (``tests/files/pivot_formats_rows``) it is a row level whose members are the data fields, a
  grand row is a line per data field, and the values field's own label covers its block.
- **What a cell gets.** The format the pivot gives it, then each record's differential format that
  covers it, in the records' order (a later one wins what both set): a solid fill with its
  colors swapped (its ``bgColor`` the cell fill's ``fgColor``), no pattern as no fill, font
  properties on a copy of the cell's font, a number format in the data field's place (a code
  the workbook lacks added from 164); the pivot's alignment kept;
  a header button so filled is no longer drawn as one (``pivotButton`` left out), one with
  another font or border still is.

Anything else is refused by its shape (``ValueError``), as are areas whose cells have not been
captured: outline form with the values field elsewhere than on the rows, the values field between
column fields, subtotals by function on the columns or with the values on the rows, collapsed
items in tabular form beside the values field on the rows, records naming items that are not data
items, and differential formats setting protection, or a pattern other than solid or none.
"""

from __future__ import annotations

import dataclasses
import re
import xml.etree.ElementTree as ET
from collections.abc import Mapping, Sequence
from typing import Any, NamedTuple

from xlio._clear import parse_box
from xlio._pivot import (
    _AXES,
    ALL_ITEMS,
    PivotAreaReference,
    PivotFormat,
    PivotLine,
    PivotTable,
)
from xlio._pivot_write import (
    FUNCTIONS,
    Layout,
    PivotRefresh,
    _column_fields,
    chosen_items,
    identity,
    normal_lines,
    page_places,
    pairs,
    row_levels,
    tabular_rows,
    value_columns,
    value_rows,
)
from xlio._styles import DifferentialFormat

__all__ = ["PivotFormat", "cell_formats", "format_cells", "read_formats", "restyle"]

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


def _kinds(ref: PivotAreaReference) -> frozenset[str]:
    """The kinds of subtotal line a reference's flags name, as the lines name them."""
    return frozenset("subtotal" if k == "default" else k for k in ref.subtotals)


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
    return tuple(
        read_record(record) for formats in root if _local(formats.tag) == "formats"
        for record in formats
    )  # fmt: skip


_TYPES = ("none", "normal", "data", "all", "origin", "button", "topEnd", "topRight")
_FLAGS = (
    "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP",
    "var", "varP",
)  # fmt: skip


def read_record(record: ET.Element, dxfs: Sequence[DifferentialFormat] = ()) -> PivotFormat:
    """One record of ``<formats>``, its differential format looked up in ``dxfs``.

    Raises:
        ValueError: A record of a shape not modeled (named in the message).
    """
    if _local(record.tag) != "format":
        raise ValueError(f"a pivot format record <{_local(record.tag)}>")
    if record.get("action", "formatting") != "formatting":
        raise ValueError(f"a pivot format whose action is {record.get('action')}")
    areas = [c for c in record if _local(c.tag) == "pivotArea"]
    if len(areas) != 1 or len(record) != 1:
        raise ValueError("a pivot format with children besides its area")
    dxf = record.get("dxfId")
    number = None if dxf is None else int(dxf)
    found = dxfs[number] if number is not None and 0 <= number < len(dxfs) else None
    return _area(number, areas[0], found)


def _area(
    dxf_id: int | None, area: ET.Element, dxf: DifferentialFormat | None = None
) -> PivotFormat:
    a = area.attrib
    if set(a) - _AREA:
        raise ValueError(f"a pivot area with {sorted(set(a) - _AREA)[0]}")
    if _flag(a, "cacheIndex", False):
        raise ValueError("a pivot area by cache index")
    kind = a.get("type", "normal")
    axis = a.get("axis")
    if kind not in _TYPES or (axis is not None and axis not in _AXES):
        raise ValueError(f"a pivot area of type {kind} on {axis}")
    references: list[PivotAreaReference] = []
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
                PivotAreaReference(
                    field=-2 if index == _VALUES else index,
                    selected=_flag(r, "selected", True),
                    items=tuple(xs),
                    subtotals=tuple(k for k in _FLAGS if _flag(r, f"{k}Subtotal", False)),  # type: ignore[misc]
                )
            )
    field = a.get("field")
    number = None if field is None else int(field)
    return PivotFormat(
        dxf_id=dxf_id,
        dxf=dxf,
        type=kind,  # type: ignore[arg-type]
        data_only=_flag(a, "dataOnly", True),
        label_only=_flag(a, "labelOnly", False),
        outline=_flag(a, "outline", True),
        grand_row=_flag(a, "grandRow", False),
        grand_col=_flag(a, "grandCol", False),
        field=-2 if number in (_VALUES, -2) else number,
        axis=axis,
        offset=a.get("offset"),
        references=tuple(references),
        field_position=int(a["fieldPosition"]) if "fieldPosition" in a else None,
        collapsed_levels_are_subtotals=_flag(a, "collapsedLevelsAreSubtotals", False),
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
        self.tabular = tabular_rows(table)
        # with the values field on the rows it is a row level, and each sheet row a
        # line of its own with the data field it shows
        self.on_rows = -2 in table.row_fields
        self.row_levels = row_levels(table)
        self.place = list(table.row_fields).index(-2) if self.on_rows else -1
        self.sheet_rows = value_rows(table, refresh) if self.on_rows else self._plain_rows()
        self.top, self.left, self.bottom, self.right = at.top, at.left, at.bottom, at.right
        self.first_row = at.top + at.data_row
        self.first_column = at.left + at.data_column
        self.heads = self.first_row - len(self.levels)  # the first row of column labels
        self.span = at.data_column  # the row-label columns
        self.header = self.first_row - 1  # the row of the row fields' buttons
        self.pages = [
            (at.top - 1 - at.pages + k, c) for k in range(at.pages) for c in (at.left, at.left + 1)
        ]  # each page field's name and item
        self.page_fields = [p.field for p in table.page_fields]
        self.chosen = chosen_items(table, refresh) if table.page_fields else []

    def _plain_rows(self) -> list[tuple[int, tuple[int, ...], str, int | None]]:
        """The row lines of a table without the values field there, as ``value_rows`` gives them.

        A subtotal at the top of its group is its item's own line (``parent``).
        """
        out: list[tuple[int, tuple[int, ...], str, int | None]] = []
        for i, (members, kind) in enumerate(self.row_lines):
            if (kind == "subtotal" and not self.separate(self.rows[len(members) - 1])) or (
                kind == "item" and len(members) < len(self.rows)
            ):
                kind = "parent"
            out.append((i, members, kind, None))
        return out

    def page_row(self, field: int) -> int:
        return self.top - 1 - len(self.page_fields) + self.page_fields.index(field)

    def page_matches(self, ref: PivotAreaReference) -> bool:
        """A page reference matches: no x, or x naming the chosen item ((All) matches no x)."""
        chosen = self.chosen[self.page_fields.index(ref.field)]
        return not ref.items or (chosen is not None and chosen in ref.items)

    def separate(self, field: int) -> bool:
        """Whether ``field``'s totals are on a subtotal line of their own."""
        f = self.table.fields[field]
        return self.tabular or not f.subtotal_top or not f.outline

    def column_of(self, level: int) -> int:
        """Where a row level's labels start: outline form gives a field a column too."""
        return self.left + self.row_levels[level].column

    def values(self) -> list[tuple[int, int, int]]:
        """Every value cell: (row line, column line, data field), as :meth:`at` takes them."""
        if self.on_rows:  # i: the sheet row's place
            return [(i, k, 0) for i in range(len(self.sheet_rows))
                    for k in range(len(self.sheet_cols) or 1)]  # fmt: skip
        if self.cols:  # j: the sheet column's place
            return [(i, k, d or 0) for i in range(len(self.row_lines))
                    for k, (_, _, _, d) in enumerate(self.sheet_cols)]  # fmt: skip
        return [(i, 0, d) for i in range(len(self.row_lines)) for d in range(self.data)]

    def at(self, i: int, j: int, d: int) -> tuple[int, int]:
        if self.cols or self.on_rows:
            return self.first_row + i, self.first_column + j
        return self.first_row + i, self.first_column + j + d

    def member(self, k: int, level: int) -> int | None:
        """Sheet column ``k``'s member at column level ``level``.

        The data field at the values field's level; ``None`` where the line has none (a
        subtotal's or the grand total's, and of a field hidden under a collapsed item).
        """
        _, members, _, d = self.sheet_cols[k]
        if level == self.vlevel:
            return d or 0
        return members[level] if level < len(members) and members[level] != ALL_ITEMS else None

    def column_picks(
        self, refs: Sequence[PivotAreaReference], collapsed: bool, outline: bool = False
    ) -> set[int]:
        """The sheet columns whose values an area's column references select.

        The values field's reference alone keeps every line of its data fields; references to
        column fields keep the matching items' blocks, their inner fields' totals in them but not
        their own, unlike the rows, or with subtotal flags their own subtotal lines (the whole
        block where the area is in outline form and the flagged field, every item of it, is not
        selected). With ``collapsedLevelsAreSubtotals`` they keep the lines holding the matching
        items' totals at the deepest level referenced; at the values field's, every line no deeper
        than it (capture ``pivot_field_moves``).
        """
        level = {f: k for k, f in enumerate(self.levels)}
        kinds = [kind for _, _, kind, _ in self.sheet_cols]
        every = range(len(self.sheet_cols))

        def matches(k: int) -> bool:
            return all(not r.items or self.member(k, level[r.field]) in r.items
                       for r in refs)  # fmt: skip

        if not refs:
            return set(every)
        real = [r for r in refs if r.field != -2]
        carries = [k for k in every
                   if all(self.member(k, level[r.field]) is not None for r in real)]  # fmt: skip
        deepest = max(level[r.field] for r in refs)
        if collapsed:
            if deepest == self.vlevel:
                return {k for k in carries if self._depth(k) <= deepest + 1 and matches(k)}
            if not any(f != -2 for f in self.levels[deepest + 1 :]):  # its items' own lines
                return {k for k in carries if kinds[k] == "item" and matches(k)}
            return {k for k in carries if matches(k) and (
                        self._collapsed_at(k, deepest) if kinds[k] == "item"
                        else kinds[k] != "grand" and self._depth(k) == deepest + 1)}  # fmt: skip
        if not real:
            return {k for k in every if matches(k)}
        flagged = [r for r in refs if bool(r.subtotals)]
        last = max(level[r.field] for r in real)
        if flagged and outline and not flagged[0].selected and not flagged[0].items:
            if level[flagged[0].field] == last:
                return {k for k in carries if matches(k)}
            flagged = []
        if flagged and (len(flagged) > 1 or level[flagged[0].field] != last):
            return set()  # totals inside totals: no line (capture pivot_field_moves)
        if flagged:  # its subtotal lines, the values field below it a filter of them
            deepest = level[flagged[0].field]
            return {k for k in carries if kinds[k] not in ("item", "grand")
                    and self._depth(k) == deepest + 1 and matches(k)}  # fmt: skip
        return {k for k in carries if self.holds(k, deepest) and matches(k)}

    def _collapsed_at(self, k: int, level: int) -> bool:
        """Whether sheet column ``k``'s line is a collapsed item's at ``level``, its totals.

        Not where fields hidden under it stand before the values field, last (capture
        ``pivot_collapsed_columns``, cases ``cc_dat_east`` and ``cc_dat_east_mid``).
        """
        members = self.sheet_cols[k][1]
        return len(members) < len(self.levels) and all(
            f == -2 for f in self.levels[level + 1 : len(members)]
        )

    def holds(self, k: int, level: int) -> bool:
        """Whether sheet column ``k`` is in the block of its item at ``level``.

        Its inner fields' totals are (capture ``pivot_field_moves``), its own are not.
        """
        kind = self.sheet_cols[k][2]
        return kind == "item" or (kind != "grand" and self._depth(k) > level + 1)

    def _depth(self, k: int) -> int:
        """How many column levels sheet column ``k``'s line names.

        The values field is counted where the line is inside it; a subtotal's members end at its
        field's level.
        """
        return len(self.sheet_cols[k][1])

    def whole(self) -> set[tuple[int, int]]:
        return {(r, c) for r in range(self.top, self.bottom + 1)
                for c in range(self.left, self.right + 1)}  # fmt: skip


def _matches(
    members: tuple[int, ...], refs: Sequence[PivotAreaReference], level: dict[int, int]
) -> bool:
    return all(not r.items or members[level[r.field]] in r.items for r in refs)


def _values(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    col_refs = [r for r in f.references if r.field in g.cols]
    data_refs = [r for r in f.references if r.field == -2]
    # beside a grand line: the values field's references filter by data field; a
    # grand column's row references pick its rows, a grand row's column references its columns
    others = [r for r in f.references if r.field != -2]
    if f.grand_row and f.grand_col and others:
        raise ValueError("a pivot area on the grand row and the grand column with references")
    if f.grand_col and not g.cols and g.data > 1 and not g.on_rows:  # no grand column there
        return set()  # (capture pivot_format_shapes)
    rows = _rows_picked(g, f)
    picked = set(range(g.data))
    if g.cols:  # the columns: the values field a column level
        refs = [*col_refs, *(data_refs if g.vlevel is not None else [])]
        if f.grand_col:
            cols = {k for k, (_, _, kind, _) in enumerate(g.sheet_cols) if kind == "grand"}
            cols &= g.column_picks([r for r in refs if r.field == -2], False)
        else:  # the grand row's under the columns its references pick
            cols = g.column_picks(refs, f.collapsed_levels_are_subtotals, f.outline)
        if g.vlevel is None and not g.on_rows:
            for r in data_refs:
                if r.items:
                    picked &= set(r.items)
        return {g.at(i, k, d) for i, k, d in g.values() if i in rows and k in cols
                and d in picked}  # fmt: skip
    if g.on_rows:
        return {g.at(i, 0, 0) for i in rows}
    cols = {0}
    for r in data_refs:
        if r.items:
            picked &= set(r.items)
    return {g.at(i, j, d) for i, j, d in g.values() if i in rows and j in cols and d in picked}


def _column_labels(
    g: _Grid, refs: Sequence[PivotAreaReference], heads: range
) -> set[tuple[int, int]]:
    """The column labels an area selects.

    The deepest referenced level's header row over each matching item line (an outer item's
    whole block, a data field's caption per line), or with subtotal flags each matching
    subtotal line's column down to the last header row.
    """
    level = {f: k for k, f in enumerate(g.levels)}
    marked = [r for r in refs if bool(r.subtotals)]
    real = [r for r in refs if r.field != -2]
    if len(marked) > 1 or (marked and level[marked[0].field] != max(level[r.field] for r in real)):
        raise ValueError("a pivot area of labels with subtotal flags on a field not the deepest")
    # a subtotal's label: the values field below the flagged field a filter only
    depth = level[marked[0].field] if marked else max(level[r.field] for r in refs)
    if not any(r.selected for r in refs if level[r.field] == depth):
        return set()  # the deepest one not selected (an outer one selected or not)

    def matches(k: int) -> bool:
        return all(not r.items or g.member(k, level[r.field]) in r.items for r in refs)

    out: set[tuple[int, int]] = set()
    for k, (_, members, kind, _) in enumerate(g.sheet_cols):
        if marked:
            if kind not in ("item", "grand") and len(members) == depth + 1 and matches(k):
                out |= {(row, g.first_column + k) for row in heads if row >= g.heads + depth}
        elif (
            all(g.member(k, level[r.field]) is not None for r in refs)
            and g.holds(k, depth)
            and matches(k)
        ):
            row = g.heads + depth
            out.add((row, g.first_column + k))
            # a collapsed item's label: the rows of the fields under it, before the values field,
            # too (capture pivot_collapsed_columns)
            for hidden in members[depth + 1 :]:
                if hidden != ALL_ITEMS:
                    break
                row += 1
                out.add((row, g.first_column + k))
    return out


def _labels(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    # the grand row and column together, or the grand row with column references: values only
    # (capture pivot_grand_formats)
    if g.on_rows and f.grand_row and not f.grand_col:
        if any(r.field in g.cols for r in f.references):
            return set()
        return _row_label_cells(g, f)
    # the values field alone named: the label all the same (capture pivot_field_moves)
    if f.grand_row and (f.grand_col or any(r.field != -2 for r in f.references)):
        return set()
    if f.grand_col and (
        any(r.field != -2 for r in f.references) or (f.references and not g.cols)
    ):  # fmt: skip
        return set()
    if f.grand_col and g.on_rows and not g.cols:  # the values' column's header
        return {(g.header, g.first_column)}
    if f.grand_row:
        rows = [k for k, (_, kind) in enumerate(g.row_lines) if kind == "grand"]
        # without row fields the first value's cell (capture pivot_field_moves)
        return {(g.first_row + k, g.left + c) for k in rows for c in range(max(g.span, 1))}
    if f.grand_col and not g.cols:  # the values' column is the grand column: its header
        if g.data > 1:  # none with two data fields (pivot_format_shapes, grand_column*)
            return set()
        return {(g.header, g.first_column)}
    placed = {*g.rows, *g.cols, *g.page_fields, -2}
    if any(r.field not in placed for r in f.references):  # a field on no axis shows no labels:
        return set()  # nothing, beside a row item too (capture pivot_formats_rest, lab_none_*)
    row_refs = [r for r in f.references if r.field in g.rows or (g.on_rows and r.field == -2)]
    col_refs = [r for r in f.references if r.field in g.cols]
    data_refs = [r for r in f.references if r.field == -2 and not g.on_rows]
    if g.cols:  # the columns: the values field a column level
        side = [*col_refs, *(data_refs if g.vlevel is not None else [])]
        heads = range(g.heads, g.first_row)  # the header rows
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
    if not f.references:  # selects no label (capture pivot_col_formats, lab_all), but the one
        # value's name where it heads its column (pivot_field_moves)
        if g.data != 1 or g.on_rows or (g.cols and g.rows):
            return set()
        return {(g.first_row, g.left) if g.cols else (g.header, g.first_column)}
    if data_refs and row_refs:  # the axis of the selected references (capture pivot_field_moves)
        if any(r.selected for r in data_refs) == any(r.selected for r in row_refs):
            raise ValueError("a pivot area of labels referring to more than one axis")
        if any(r.selected for r in row_refs):
            data_refs = []
        else:
            row_refs = []
    if data_refs:
        if g.data == 1:  # one data field has no caption of the values field's: the grand column's
            return set()  # (capture pivot_old_headers)
        if g.cols:
            raise ValueError("a pivot area of data field captions beside column fields")
        (ref,) = data_refs
        if not ref.selected:  # as any label's (capture pivot_field_moves, two_c_hid)
            return set()
        picked = ref.items or range(g.data)
        return {(g.header, g.first_column + d) for d in picked if 0 <= d < g.data}
    if not row_refs:
        raise ValueError("a pivot area referring to a field on no axis")
    if g.on_rows:
        return _row_label_cells(g, f)
    level = {fi: k for k, fi in enumerate(g.rows)}
    deepest = max(level[r.field] for r in row_refs)
    if any(r.selected != (level[r.field] == deepest) for r in row_refs):
        return set()  # a selected reference not the deepest selects nothing
    field = g.rows[deepest]
    last = g.left + g.span - 1
    out: set[tuple[int, int]] = set()
    flagged = [r for r in row_refs if bool(r.subtotals)]
    if flagged:
        if len(flagged) > 1 and deepest < len(g.rows) - 1:  # (capture pivot_format_shapes)
            return set()
        if len(flagged) > 1 or level[flagged[0].field] != deepest:
            raise ValueError(
                "a pivot area of labels with subtotal flags on a field not the deepest"
            )
        for k, (members, kind) in enumerate(g.row_lines):
            if (
                kind in _kinds(flagged[0])
                and (kind != "subtotal" or g.separate(field))
                and len(members) == deepest + 1
                and _matches(members, row_refs, level)
            ):
                out |= {(g.first_row + k, c) for c in range(g.column_of(deepest), last + 1)}
        return out
    # on a line of its own: by its own form, the innermost field's by the table's
    tabular = g.tabular or (deepest < len(g.rows) - 1 and not g.table.fields[field].outline)
    own = f.outline and not tabular
    for k, (members, kind) in enumerate(g.row_lines):
        if kind == "grand" or len(members) < deepest + 1 or not _matches(members, row_refs, level):
            continue
        totals = len(members) == deepest + 1 and (
            (kind == "subtotal" and g.separate(field)) or kind in FUNCTIONS)  # fmt: skip
        items = [i for i in g.table.fields[field].items if i.type == "data"]
        spot = members[deepest] if len(members) > deepest else -1
        if totals and tabular and 0 <= spot < len(items) and not items[spot].show_details:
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
        if f.axis == "axisRow" and g.on_rows:
            return {(g.header, g.left + g.row_levels[g.place].column)}
        if g.data == 1:  # none drawn (capture pivot_old_headers, head_*_button_*)
            return set()
        if f.axis in ("axisCol", "axisValues") and -2 in g.table.column_fields:
            return {(g.top, g.first_column + list(g.table.column_fields).index(-2))}
        if f.axis == "axisValues" and g.data == 1:  # the data field's name, left as it is
            return set()  # (capture pivot_format_shapes, button_values)
        raise ValueError("a pivot area of the values field's button in this shape")
    if f.axis == "axisRow":
        if f.field not in g.rows:
            return set()
        if g.on_rows:
            levels = [level.field for level in g.row_levels]
            return {(g.header, g.left + g.row_levels[levels.index(f.field)].column)}
        return {(g.header, g.column_of(g.rows.index(f.field)))}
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
    if any(bool(r.subtotals) for r in pages):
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

    Relative to the piece's top left, column ``IV`` its last column and row 256 its last row,
    and nothing in a piece the offset falls outside.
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
        rows = [bottom if r == 256 else top + r - 1 for r in (r0, r1)]
        columns = [right if c == 256 else left + c - 1 for c in (c0, c1)]
        out |= {(r, c) for r in range(rows[0], rows[1] + 1)
                for c in range(columns[0], columns[1] + 1) if (r, c) in piece}  # fmt: skip
    return out


class _RowLine(NamedTuple):
    """A sheet row of a table whose values field is on the rows."""

    members: tuple[int, ...]
    kind: str  # item, parent, subtotal, grand
    data: int | None
    repeat: int  # how many leading members the line above shows already

    def member(self, level: int, place: int) -> int | None:
        """Its member at a row level, the data field at the values field's (``place``)."""
        if level == place and self.kind in ("subtotal", "grand"):
            return self.data
        if self.kind == "grand" or len(self.members) <= level:
            return None
        member = self.members[level]
        return None if member == ALL_ITEMS else member


def _row_lines(g: _Grid) -> list[_RowLine]:
    out: list[_RowLine] = []
    previous: tuple[int, ...] = ()
    for _, members, kind, d in g.sheet_rows:
        same = 0
        while same < min(len(previous), len(members) - 1) and previous[same] == members[same]:
            same += 1
        out.append(_RowLine(members, kind, d, same))
        previous = () if kind == "grand" else members
    return out


def _row_matches(g: _Grid, line: _RowLine, refs: Mapping[int, PivotAreaReference]) -> bool:
    for level, ref in refs.items():
        member = line.member(level, g.place)
        if member is None or (ref.items and member not in ref.items):
            return False
    return True


def _row_references(g: _Grid, f: PivotFormat) -> dict[int, PivotAreaReference]:
    """An area's references to the row levels, the values field one of them, by level."""
    fields = [level.field for level in g.row_levels]
    return {fields.index(r.field): r for r in f.references if r.field in fields}


def _rows_picked(g: _Grid, f: PivotFormat) -> set[int]:
    """The sheet rows whose values an area selects (capture ``pivot_function_formats``).

    An item's values are its whole block of lines; its totals are its subtotal lines', which the
    subtotal flags select, each flag its function's.
    """
    lines = _row_lines(g)
    refs = _row_references(g, f)
    data = refs.get(g.place)
    if f.grand_row:  # one grand line per data field: only the values field picks among them
        picks = {} if data is None else {g.place: data}
        return {i for i, ln in enumerate(lines)
                if ln.kind == "grand" and _row_matches(g, ln, picks)}  # fmt: skip
    if not refs:
        return set(range(len(lines)))
    deepest = max(refs)
    real = {level: r for level, r in refs.items() if level != g.place}
    last = max(real, default=-1)
    hits = {i: ln for i, ln in enumerate(lines) if _row_matches(g, ln, refs)}
    inside = {i: ln for i, ln in hits.items()
              if ln.kind in ("item", "parent") and len(ln.members) > deepest}  # fmt: skip
    # the innermost field's lines by function, after every group: outline="0" alone reaches them
    totals = {i: ln for i, ln in hits.items() if ln.kind not in ("item", "parent", "grand")
              and not (f.outline and ln.members[0] == ALL_ITEMS)}  # fmt: skip
    grand = {i for i, ln in hits.items() if ln.kind == "grand" and not real}
    flagged = [level for level, r in real.items() if r.subtotals]
    named = _kinds(refs[last]) if last in flagged else frozenset()
    if len(flagged) > 1:  # two outer fields': no line (capture pivot_format_shapes)
        return set()
    if (
        f.collapsed_levels_are_subtotals
    ):  # the items' own lines, where totals stand at the top, and their totals
        own = {i for i, ln in inside.items() if len(ln.members) == deepest + 1}
        at = g.row_levels[deepest]
        if not (at.field < 0 or deepest == len(g.row_levels) - 1
                or g.table.fields[at.field].subtotal_top):  # fmt: skip
            own = set()  # totals below the group
        kinds = {"subtotal"}
        if named and "subtotal" not in named:  # functions by name: their lines alone (one beside
            # the automatic flag makes no difference: capture pivot_formats_drawn)
            own, kinds = set(), set(named)
        out = own | grand
        out |= {i for i, ln in totals.items() if ln.kind in kinds and len(ln.members) - 1 in real
                and last < len(ln.members)}  # fmt: skip
        if not out and deepest == g.place - 1:  # no line of its own just before the values field
            return {i for i, ln in inside.items() if ln.repeat <= deepest}
        return out
    if flagged:  # the deepest field's subtotal lines, or nothing
        if last not in flagged or (f.outline and not any(refs[k].selected for k in flagged)):
            return set()
        return {i for i, ln in totals.items()
                if ln.kind in named and len(ln.members) == last + 1}  # fmt: skip
    if f.outline:  # the first line of each block at the deepest level selected, or the
        # values field's where it is named
        levels = [level for level, r in refs.items() if r.selected or level == g.place]
        if not levels:
            return grand
        return {i for i, ln in inside.items() if ln.repeat <= max(levels)} | grand
    if not real:  # every line of the data fields, the totals' too
        return set(hits)
    return set(inside) | {i for i, ln in totals.items() if len(ln.members) > last + 1}


def _row_label_cells(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    """The row labels an area selects, the values field on the rows."""
    lines = _row_lines(g)
    last = g.left + g.span - 1

    def across(i: int, level: int) -> set[tuple[int, int]]:
        start = g.left + (g.row_levels[level].column if level >= 0 else 0)
        return {(g.first_row + i, c) for c in range(start, last + 1)}

    out: set[tuple[int, int]] = set()
    if f.grand_row:
        for i in _rows_picked(g, f):
            out |= across(i, -1)
        return out
    refs = _row_references(g, f)
    flagged = [level for level, r in refs.items() if bool(r.subtotals) and level != g.place]
    deepest = max(flagged or refs)
    if flagged:
        for i, ln in enumerate(lines):
            if (
                ln.kind == "subtotal"
                and len(ln.members) == deepest + 1
                and _row_matches(g, ln, refs)
            ):
                out |= across(i, deepest)
        return out
    if any(r.selected != (level == deepest) for level, r in refs.items()):
        return set()
    field = g.row_levels[deepest].field
    own = f.outline and g.row_levels[deepest].outline  # not in tabular form
    for i, ln in enumerate(lines):
        if ln.kind == "grand" or len(ln.members) <= deepest or not _row_matches(g, ln, refs):
            continue
        if ln.kind == "subtotal" and len(ln.members) == deepest + 1:  # the item's own totals
            continue
        if not own:
            out.add((g.first_row + i, g.left + g.row_levels[deepest].column))
        elif field < 0 or len(ln.members) == deepest + 1:  # the values field's whole block
            out |= across(i, deepest)
    return out


def _cells(g: _Grid, f: PivotFormat) -> set[tuple[int, int]]:
    """The cells a record covers."""
    if f.grand_row and not f.grand_col:  # a row field named on the grand row, its items or
        # flags, picks nothing further (capture pivot_format_shapes, grand_field*)
        f = dataclasses.replace(
            f, references=tuple(r for r in f.references if r.field not in g.rows)
        )
    if f.type == "all":
        if f.references or f.grand_row or f.grand_col:
            raise ValueError("a pivot area of type all with references")
        values = {g.at(i, j, d) for i, j, d in g.values()}
        if f.label_only:  # the page fields' cells too (capture pivot_formats_pages)
            cells = g.whole() - values | set(g.pages)
        elif f.data_only:
            cells = values
        else:
            cells = g.whole() | set(g.pages)
    elif f.type == "origin":  # above the row fields' buttons, or above the values without
        # row fields (capture pivot_axis_formats)
        last = g.header - 1 if g.rows or g.on_rows else g.first_row - 1
        cells = {(r, c) for r in range(g.top, last + 1) for c in range(g.left, g.left + g.span)}
    elif f.type == "topRight":
        # without column fields from the values' header (capture pivot_axis_formats); right of a
        # cell per column field, the values field one, compact too (captures pivot_col_formats,
        # topright; pivot_old_headers)
        names = len(g.levels or g.cols) or int(g.data > 1 and not g.on_rows)
        start = g.first_column + names
        cells = {(g.top, c) for c in range(start, g.right + 1)}
    elif f.type == "button":
        cells = _button(g, f)
    elif f.type == "normal" and any(r.field in g.page_fields for r in f.references):
        cells = _page_area(g, f)
    elif f.type == "normal":
        cells = set()
        if not f.label_only:
            cells |= _values(g, f)
        if f.label_only or not f.data_only:
            cells |= _labels(g, f)
    else:
        raise ValueError(f"a pivot area of type {f.type}")
    return cells if f.offset is None else _offset(cells, f.offset)


def _check(
    table: PivotTable, refresh: PivotRefresh, formats: Sequence[PivotFormat], drops: bool
) -> None:
    """Refuse a table whose formats' cells have not been captured."""
    on_rows = -2 in table.row_fields
    if page_places(table)[2] > 1:
        raise ValueError("pivot formats on a table with its page fields across columns")
    if any(line.type in FUNCTIONS for line in refresh.column_lines) or (
        on_rows and any(line.type in FUNCTIONS for line in refresh.row_lines)
    ):
        raise ValueError("pivot formats on a table with subtotals by function on its "
                         + ("rows, the values there too" if on_rows else "columns"))  # fmt: skip
    pages = {p.field for p in table.page_fields}
    if on_rows and tabular_rows(table) and any(
        i.type == "data" and not i.show_details
        for c in table.row_fields if c >= 0 for i in refresh.items.get(table.fields[c].name, ())
    ):  # fmt: skip
        raise ValueError("pivot formats on a table in tabular form with its values on the rows "
                         "and collapsed items")  # fmt: skip
    for record in formats:
        if (
            record.type == "button"
            and record.axis is not None
            and ((record.field in pages) != (record.axis == "axisPage"))
        ):
            raise ValueError("a pivot format on a page field's button off the page axis")
        if record.type == "button" and record.axis == "axisPage" and record.field is not None:
            index = [p.field for p in table.page_fields].index(record.field)
            if record.field_position not in (None, index):  # Excel rewrites it on a refresh
                raise ValueError("a pivot format on a page field's button at another position")
        for ref in record.references:
            if ref.field == -2:
                if ref.items and max(ref.items) >= len(table.data_fields):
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
            if ref.items and max(ref.items) >= len(old):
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
        refs: list[PivotAreaReference | None] = []
        for ref in record.references:
            if not ref.items or not 0 <= ref.field < len(table.fields):
                refs.append(ref)
                continue
            olds = [i for i in table.fields[ref.field].items if i.type == "data"]
            if not olds and _off_axes(table, ref.field):  # an item of a field without items:
                refs.append(None)  # the record dropped (capture pivot_formats_rest, lab_none_*)
                continue
            others = [x for x in ref.items if x >= len(olds)]
            if others and (len(others) == len(ref.items)
                           or max(others) >= len(table.fields[ref.field].items)):  # fmt: skip
                raise ValueError("a pivot format naming an item that is not a data item")
            # the field's subtotal item beside data items: left out (tests/files/
            # pivot_formats_rows, d0_rps_v)
            moves = _moves(table, refresh, ref.field)
            items = tuple(moves[x] for x in ref.items if x in moves)
            refs.append(dataclasses.replace(ref, items=items) if items else None)
        kept = [r for r in refs if r is not None]
        out.append(dataclasses.replace(record, references=tuple(kept))
                   if len(kept) == len(refs) else None)  # fmt: skip
    return out


def renumbered(
    block: bytes, table: PivotTable, refresh: PivotRefresh, *, ordered: bool = False
) -> bytes | None:
    """A record, or an area, with its items at their places after a refresh.

    ``None``: one of its references names only items gone, and it goes. ``ordered``: the items in
    their new order, as Excel writes a conditional format's (capture ``pivot_conditions``, case
    ``one_descending``).
    """
    dropped = False

    def renumber(m: re.Match[bytes]) -> bytes:
        nonlocal dropped
        field = int(m[2])
        xs = [int(v) for v in re.findall(rb'<x v="(\d+)"/>', m[4])]
        if not xs or not 0 <= field < len(table.fields):
            return m[0]
        moves = _moves(table, refresh, field)
        new = [moves[x] for x in xs if x in moves]
        new = sorted(new) if ordered else new
        if new == xs:
            return m[0]
        if not new:
            dropped = True
            return m[0]
        head = re.sub(rb'\scount="\d+"', b"", m[1]) + b' count="%d"' % len(new)
        return head + m[3] + b"".join(b'<x v="%d"/>' % v for v in new) + b"</reference>"

    out = re.sub(rb'(<reference\b[^>]*?field="(\d+)"[^>]*?)(>)(.*?)</reference>', renumber,
                 block, flags=re.S)  # fmt: skip
    return None if dropped else out


def remapped_xml(data: bytes, table: PivotTable, refresh: PivotRefresh) -> bytes:
    """The table part with its ``<formats>`` renumbered as :func:`remapped` renumbers them."""
    found = re.search(rb"<formats\b[^>]*>(.*?)</formats>", data, re.S)
    if found is None:
        return data
    blocks = re.findall(rb"<format\b.*?</format>", found[1], re.S)
    kept = [b for block in blocks if (b := renumbered(block, table, refresh)) is not None]
    if not kept:  # none left: the list goes
        return data[: found.start()] + data[found.end() :]
    body = b'<formats count="%d">' % len(kept) + b"".join(kept) + b"</formats>"
    return data[: found.start()] + body + data[found.end() :]


def positioned_xml(data: bytes, table: PivotTable) -> bytes:
    """The table part with each record's field placed, and its references in order.

    As a refresh rewrites them: ``fieldPosition`` on a record of an axis that names a field (a
    button's, a grand line's) is the field's place among that axis's fields, the values field
    counted, and a record's references run by field, the values field's first.
    """
    axes = {b"axisCol": list(table.column_fields), b"axisRow": list(table.row_fields)}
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
        axis = re.search(rb'\saxis="(\w+)"', area)
        fields = axes.get(axis[1], []) if axis is not None else []
        field = -2 if field == _VALUES else field
        if field not in fields:
            return area
        position = b'fieldPosition="%d"' % fields.index(field)
        if b"fieldPosition=" in area:
            return re.sub(rb'fieldPosition="\d+"', position, area, count=1)
        return area[:-1] + b" " + position + b">" if not area.endswith(b"/>") else (
            area[:-2] + b" " + position + b"/>")  # fmt: skip

    def order(m: re.Match[bytes]) -> bytes:
        refs = re.findall(rb"<reference\b[^>]*/>|<reference\b.*?</reference>", m[2], re.S)

        def by_field(ref: bytes) -> int:
            found = re.search(rb'\sfield="(\d+)"', ref)
            field = int(found[1]) if found else 0
            return -1 if field == _VALUES else field

        ordered = sorted(refs, key=by_field)
        return m[0] if ordered == refs else m[1] + b"".join(ordered) + m[3]

    def formats(m: re.Match[bytes]) -> bytes:
        return re.sub(rb"(<references\b[^>]*>)(.*?)(</references>)", order, m[0], flags=re.S)

    data = re.sub(rb"<pivotArea\b[^>]*>", place, data)
    return re.sub(rb"<formats\b.*?</formats>", formats, data, count=1, flags=re.S)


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
        if record.dxf_id is None:
            continue
        # the row labels' columns are outlined apart: from the column labels where every label is
        # covered (capture pivot_formats_rows), from the values beside them (pivot_old_formats)
        both = record.type == "normal" and not (record.data_only or record.label_only)
        apart = g.first_column if both or (record.type == "all" and record.label_only) else None
        for r, c in sorted(cells):
            # the sides on the outline of the cells the record covers (its borders draw it:
            # capture pivot_formats_styles)
            sides = {
                "left": (r, c - 1),
                "right": (r, c + 1),
                "top": (r - 1, c),
                "bottom": (r + 1, c),
            }
            outer = frozenset(
                side
                for side, near in sides.items()
                if near not in cells
                or (apart is not None and r >= g.top and (c < apart) != (near[1] < apart))
            )
            out.setdefault((r, c), []).append((record.dxf_id, outer))
    return out


def format_cells(table: PivotTable, record: PivotFormat) -> frozenset[tuple[int, int]]:
    """The cells ``record`` covers in ``table`` as stored: its own lines, no refresh.

    The lines are read as a refresh gives them (:func:`stored_lines`), the layout is the
    table's location, and the cells come by the rules a refresh lays the records by.

    Raises:
        ValueError: A table or record outside the shapes captured (named).
    """
    box = parse_box(table.location.ref)
    if box is None:
        return frozenset()
    if any(line.type == "blank" for line in table.row_items):
        raise ValueError("pivot formats on a table with blank lines after items (not modeled)")
    rows, columns = stored_lines(table)
    axis = [i for i in (*table.row_fields, *table.column_fields) if i >= 0]
    axis += [p.field for p in table.page_fields]
    refresh = PivotRefresh(
        source={},
        items={
            table.fields[i].name: [x for x in table.fields[i].items if x.type == "data"]
            for i in axis
        },
        shared_items={},
        row_lines=rows,
        column_lines=columns,
        values={},
        refreshed_by=None,
    )
    refresh = normal_lines(table, refresh)
    _check(table, refresh, [record], False)
    loc = table.location
    at = Layout(*box, loc.first_header_row, loc.first_data_row, loc.first_data_column, {},
                len(table.page_fields))  # fmt: skip
    return frozenset(_cells(_Grid(table, refresh, at), record))


def _collapsed(table: PivotTable, members: tuple[int, ...]) -> bool:
    """Whether the innermost of a row line's ``members`` is a collapsed item."""
    if not members:
        return False
    field = [i for i in table.row_fields if i >= 0][len(members) - 1]
    return not table.fields[field].items[members[-1]].show_details


def stored_lines(table: PivotTable) -> tuple[list[PivotLine], list[PivotLine]]:
    """The table's row and column lines as a refresh gives them, from its stored lines.

    Members whole, each line once: the values field's member taken out where it is among the
    axis's fields, a line per data field kept once, the grand total line without members; one
    grand line where an axis has no fields of its own (the columns), or the values field alone
    (the rows).
    """
    rows = [i for i in table.row_fields if i >= 0]
    cols = [i for i in table.column_fields if i >= 0]
    if -2 in table.row_fields:
        row_lines = _rows_with_values(table) if rows else [PivotLine("grand", 0, ())]
    elif rows:
        row_lines = _axis_lines(table.row_items, table.row_fields)
    else:
        row_lines = [PivotLine("grand", 0, ())]
    column_lines = (_axis_lines(table.column_items, table.column_fields) if cols
                    else [PivotLine("grand", 0, ())])  # fmt: skip
    return row_lines, column_lines


def _axis_lines(lines: Sequence[PivotLine], axis: Sequence[int]) -> list[PivotLine]:
    inner = len(axis) > 1 and -2 in axis  # the values field among them: each line once per field
    place = list(axis).index(-2) if inner else 0
    out: list[PivotLine] = []
    previous: tuple[int, ...] = ()
    for line in lines:
        members = previous[: line.repeat] + tuple(line.members)
        previous = members
        if inner and line.data_field:
            continue
        if inner and line.type != "grand" and len(members) > place:  # the data member out
            members = members[:place] + members[place + 1 :]
        out.append(PivotLine("grand", 0, ()) if line.type == "grand"
                   else PivotLine(line.type, 0, members))  # fmt: skip
    return out


def _rows_with_values(table: PivotTable) -> list[PivotLine]:
    """The row lines of a table with its values on the rows: each line once."""
    place = list(table.row_fields).index(-2)
    seen: set[tuple[tuple[int, ...], str]] = set()
    out: list[PivotLine] = []
    previous: tuple[int, ...] = ()
    for line in table.row_items:
        hidden = (ALL_ITEMS,) * (line.repeat - len(previous))  # past a collapsed item's line
        members = (*previous[: line.repeat], *hidden, *line.members)
        previous = members
        outer = tuple(m for m in members[:place] if m != ALL_ITEMS)
        logical: tuple[tuple[int, ...], str]
        if line.type == "grand":
            logical = ((), "grand")
        elif line.type == "data" and len(members) > place and _collapsed(table, outer):
            logical = (outer, "data")
        elif line.type != "data":  # a subtotal's line, without the data member inside it
            cut = members[:place] + members[place + 1 :] if len(members) > place else members
            logical = (cut, line.type)
        elif len(members) <= place:  # an item's own line (compact form)
            logical = (members, "data")
        elif len(members) == place + 1 < len(table.row_fields):  # a data field's own line
            continue
        else:  # the data field's member at the values field's place
            logical = (members[:place] + members[place + 1 :], "data")
        if logical not in seen:
            seen.add(logical)
            out.append(PivotLine(logical[1], 0, logical[0]))  # type: ignore[arg-type]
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
    if front == '<fgColor indexed="64"/>':  # the automatic one, left out (pivot_old_formats)
        front = ""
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
            attrs.pop("pivotButton", None)  # a filled button is drawn as a cell (case whole)
        elif name == "numFmt":
            code = re.search(r'formatCode="([^"]*)"', element)
            if code is None:
                raise ValueError("a pivot format's number format without a code")
            from xml.sax.saxutils import unescape

            from xlio._restyle import _builtin_code

            text = unescape(code[1], {"&quot;": '"'})
            builtin = _builtin_code(text)  # as a dxf writes one, its id there another
            number = styles.number_format_id(text) if builtin is None else styles.builtin(builtin)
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
    text = " ".join(f'{k}="{attrs[k]}"' for k in _XF_ORDER if k in attrs)
    extra = " ".join(f'{k}="{v}"' for k, v in attrs.items() if k not in _XF_ORDER)
    text = text + (" " + extra if extra else "")
    return f"<xf {text}/>" if not body else f"<xf {text}>{body}</xf>"
