"""A pivot table refreshed from its source, as Excel writes a refresh (the core subset).

Behind ``xlio.edit.Sheet.refresh_pivot``. The core subset: one source range in the workbook, row and
column fields, sum and count, compact layout or tabular form (each row field in a column of its own,
the fields' names as headers, labels plain, subtotals below their groups: capture
``pivot_tabular``; dates and numbers with their field's number format and no alignment, a date
in a field without one as 14, the grand total's label with the outer field's format: capture
``pivot_tabular_formats``), automatic subtotals on, off or at the bottom, grand totals on or off, no
grouping, no filters, items in their manual order. What Excel writes when it refreshes such a table,
the same on both platforms (capture ``pivot_refresh``, Excel for Mac, and
``tests/captures/windows/pivot_refresh.tsv``, Excel for Windows):

- **The cache definition:** ``refreshedDate`` (the time, as a serial date), ``refreshedBy``,
  ``recordCount``, each field's ``numFmtId`` (the number format all its source cells share, else
  0) and ``sharedItems``: a field on an axis lists its items (the refresh's, a value no record
  holds now marked ``u="1"``) with ``count``; every field gets the flags its values call for
  (``containsBlank``, ``containsNumber``, ..., ``minValue``, ``maxValue``, ``minDate``,
  ``maxDate``: the latest date, each whole day counting as the day after). The rest is kept,
  ``extLst`` included.
- **The records:** one ``<r>`` per source row, an axis field's value as its shared item's index
  (``<x v="i"/>``), the others inline.
- **The table:** ``location`` (its range and offsets), each axis field's items (``m="1"`` for an
  item no record holds), ``rowItems`` and ``colItems`` (each line's members after those it repeats
  from the line before, ``r``), the rest kept.
- **The cells:** the compact layout's labels (``Row Labels``, ``Column Labels``, the data fields'
  names, ``Grand Total``, ``<item> Total``: a row subtotal at the bottom of its group is a line of
  its own, ``t="default"`` as a column's, capture ``pivot_totals``) and items (text as text, numbers
  and dates as numbers, ``TRUE``, ``FALSE`` and errors as text, a blank as ``(blank)``), each value
  cell, an empty one keeping its format; the formats Excel gives them (the header buttons
  ``pivotButton``, row labels left-aligned and indented by level with their field's number format,
  values with the data field's); the cells of the old range the new one leaves removed.
- **A table that would grow over a value** (capture ``pivot_spill``): not drawn; its top-left
  cell holds ``#SPILL!`` (``#VALUE!`` with a rich value of the extent it needed), the old range's
  other cells are removed, ``location`` is that cell with offsets 0, autofitting on update is
  turned off (``useAutoFormatting``; one case), and the cache, items and lines are the refresh's.

A new table (``xlio.edit.Sheet.add_pivot_table``) is written as the Insert > PivotTable dialog
writes one before its first refresh (``tests/captures/windows/pivot_create.tsv``, case
``dialog``): its cache definition, an empty records part and a table definition with the fields
placed; the refresh writer then fills them as above, which gives the tables Excel builds (capture
``pivot_refresh``, ``<case>.before.xlsx``).

Known deviation: in a field mixing numbers and dates Excel's ``minDate`` and ``maxDate`` follow
no rule found (capture ``pivot_refresh``, case ``order``); xlio writes the earliest date and the
latest (a whole day's, a day later) as for dates alone.
"""

from __future__ import annotations

import dataclasses
import datetime
import re
from collections.abc import Container, Mapping, Sequence
from dataclasses import dataclass, field, replace
from typing import Any, Literal

from xlio._edit import unprefixed
from xlio._errors import ErrorCode
from xlio._pivot import (
    ALL_ITEMS,
    CacheValue,
    CalculatedItem,
    DataField,
    FieldGroup,
    GroupRange,
    PivotField,
    PivotItem,
    PivotLine,
    PivotStyleInfo,
    PivotTable,
)
from xlio._write import number_text

__all__ = [
    "Layout",
    "LineKind",
    "PivotRefresh",
    "TableBuild",
    "cache_xml",
    "layout",
    "new_cache_xml",
    "new_records_xml",
    "new_table_xml",
    "records_xml",
    "table_xml",
    "tabular_form",
]

LineKind = Literal["item", "subtotal", "grand"]
BuildFunction = Literal[
    "sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var",
    "varp",
]  # fmt: skip
"""How a data field a build adds summarizes its values, as the file names it."""
# The first word of a data field's name (Sum of Amount); the last six: capture
# pivot_build_options
_WORDS = {"sum": "Sum", "count": "Count", "average": "Average", "max": "Max", "min": "Min",
          "product": "Product", "countNums": "Count", "stdDev": "StdDev", "stdDevp": "StdDevp",
          "var": "Var", "varp": "Varp"}  # fmt: skip


@dataclass(frozen=True)
class PivotRefresh:
    """What a refresh of a pivot table gives, for :meth:`xlio.edit.Sheet.refresh_pivot`.

    It takes ``xlrecalc.pivot.compute``'s result field for field (errors as
    :class:`xlio.ErrorCode`, items as :class:`xlio.PivotItem`), with the source it read.

    Attributes:
        source: Every cache field's column of the source range by the field's name, top to
            bottom: a ``datetime`` for a cell its number format shows as a date, ``None`` for a
            blank. Where the source has renamed a header or gained a column, its columns in
            order by their headers (a repeated header numbered as Excel numbers it, ``Units2``):
            the refresh rebuilds the cache's fields to them.
        items: Each axis field's items, in item order: ``PivotItem("data", index, value,
            missing=...)``, ``index`` into the field's ``shared_items``.
        shared_items: Each axis field's shared items, in the cache's order.
        row_lines: The rows, top to bottom, as the reader gives them (:class:`xlio.PivotLine`,
            ``rowItems``), before the values field's lines: each line's member positions in its
            fields' items, outermost first (``repeat`` taking leading members from the line
            before, as the file does, or 0 and every member given), and its ``type``: ``data``
            for a line of items, ``default`` for a parent's automatic subtotal (at the top of
            its group, or below it; a parent's ``data`` line holds its totals where the field's
            subtotals are at the top), a subtotal function (``sum``, ``countA``, ...) for that
            function's line, ``grand`` for the grand total, last. The innermost field's
            subtotal-by-function lines follow every group, their outer members
            :data:`xlio.ALL_ITEMS`. ``data_field`` is 0.
        column_lines: The columns, left to right, likewise; without column fields one grand
            line.
        values: ``(row line, column line, data field)`` to its value; ``None`` an empty cell.
        refreshed_by: The name written as who refreshed it (``refreshedBy``), as the caller gives
            it: the author an editing tool is told to write, never read from the machine's
            account. ``None`` leaves the attribute out (it is optional), rather than credit the
            file's last refresher with this one; Excel opens such a cache and saves it without
            one.
        number_formats: A cache field's number format id by name (the format every source cell
            of the field has, else 0); a field left out keeps its own.
        refreshed: When it was refreshed (``refreshedDate``, local time); ``None``: the clock at
            the call.
        groups: Each field grouped by ranges, by name, as the refresh leaves it: the stored
            group with the computed items and bounds (``xlrecalc``'s ``GroupResult``). A grouped
            field's items index its group's ``items``; ``source`` holds only the fields with
            records (``CacheField.database_field``), and ``shared_items`` each such field on an
            axis or grouped. A grouping Excel removes is left out, its fields with it, here and in
            the items and lines (``compute``'s ``ungrouped``): one by ranges or periods whose
            column changes the kinds of values it holds (a blank, a text arrives, or leaves one
            grouped with it), one by hand over dates alone that lost a date of a
            group. The refresh takes its fields out of the cache and the table (capture
            ``pivot_group_changes``).
        item_texts: Each axis field's items by name, in the order of ``items``, as the pivot
            shows them (the field's number format, or ``m/d/yyyy`` for a date in a field
            without one; the workbook's regional settings), computed by the caller (through
            xlformat). Needed where Excel writes an item as text: a subtotal's label of a field
            holding dates or numbers (``31-Dec-23 Total``, ``2023 Max``); refused, naming the
            field, when missing there.
        calculated_items: The cache's calculated items, in their order, each formula as Excel
            stores it (``compute``'s ``calculated_items``, the field by index): what the refresh
            writes. ``()``: the stored ones kept, each refused that Excel would rewrite
            (``East+West`` for ``Region[East]+Region[West]``).
        page_items: The item each page field shows, as ``compute`` took it (``pages``), by the
            field's name: its position in the field's items before the refresh
            (``PageField.item``), or ``None`` for all. One no record holds any more gives way to
            the next item that has data, as in Excel. A field left out shows what it showed; the
            choice of one whose only item a slicer chose and the source lost is ``None``, as
            Excel then shows all (capture ``pivot_slicer_states``), and one whose item the refresh
            drops shows all too (capture ``pivot_items_gone``).
        kept_records: For each field with label or date filters, by name, whether those keep each
            record of ``source``, as ``compute`` gives it, a filter by value aside. Needed where a
            slicer on another field stands beside a label or date filter, which marks the slicer's
            items without data.
    """

    source: Mapping[str, Sequence[CacheValue]]
    items: Mapping[str, Sequence[PivotItem]]
    shared_items: Mapping[str, Sequence[CacheValue]]
    row_lines: Sequence[PivotLine]
    column_lines: Sequence[PivotLine]
    values: Mapping[tuple[int, int, int], CacheValue]
    refreshed_by: str | None
    number_formats: Mapping[str, int] = field(default_factory=dict)
    refreshed: datetime.datetime | None = None
    groups: Mapping[str, FieldGroup] = field(default_factory=dict)
    item_texts: Mapping[str, Sequence[str]] = field(default_factory=dict)
    calculated_items: Sequence[CalculatedItem] = ()
    page_items: Mapping[str, int | None] = field(default_factory=dict)
    kept_records: Mapping[str, Sequence[bool]] = field(default_factory=dict)


FUNCTIONS = frozenset({"sum", "countA", "avg", "max", "min", "product", "count", "stdDev",
                       "stdDevP", "var", "varP"})  # fmt: skip
"""The line types of subtotals by function."""
_FUNCTION_WORDS = {"sum": "Sum", "countA": "Count", "avg": "Average", "max": "Max", "min": "Min",
                   "product": "Product", "count": "Count", "stdDev": "StdDev",
                   "stdDevP": "StdDevp", "var": "Var", "varP": "Varp"}  # fmt: skip
"""A subtotal function's word in its line's label (capture ``pivot_options``): ``East Count``
for ``countA`` and ``count`` alike."""


def normal_lines(table: PivotTable, refresh: PivotRefresh) -> PivotRefresh:
    """``refresh`` with its lines' members whole and a parent's totals typed ``default``.

    Members whole: ``repeat`` 0. A parent's line holds its totals where its field's subtotals
    are on, at the top, one function or the automatic one, not in tabular form, or where the
    item is collapsed; with the values on the rows, never. A collapsed column item's line is an
    item's, whatever its totals (capture ``pivot_collapsed_columns``).

    Raises:
        ValueError: A blank line, or a line of the values field's.
    """
    names = [f.name for f in table.fields]
    rows = [i for i in table.row_fields if i >= 0]
    cols = [i for i in table.column_fields if i >= 0]
    values = -2 in table.row_fields  # its parents' totals after their groups (pivot_shapes)
    place = list(table.row_fields).index(-2) if values else 0

    def resolve(lines: Sequence[PivotLine], on_rows: bool) -> list[PivotLine]:
        out: list[PivotLine] = []
        previous: tuple[int, ...] = ()
        for line in lines:
            if line.type == "blank":
                raise ValueError("a pivot line that is blank")
            if line.data_field:
                raise ValueError("a pivot line of a data field (lines come before the values')")
            members = previous[: line.repeat] + tuple(line.members)
            previous = members
            kind = line.type
            if kind in FUNCTIONS and on_rows and 0 < len(members) < len(rows):
                field = table.fields[rows[len(members) - 1]]
                functions = set(field.subtotals) - {"default"}
                if (
                    len(functions) == 1
                    and field.subtotal_top
                    and field.outline
                    and len(members) > place
                ):  # before the values field: its own lines
                    # (capture pivot_more_layouts)
                    kind = "default"  # one function at the top: the automatic one's place
            if kind == "data" and on_rows and 0 < len(members) < len(rows) and not values:
                field = table.fields[rows[len(members) - 1]]
                items = [i for i in refresh.items.get(names[rows[len(members) - 1]], ())
                         if i.type == "data"]  # fmt: skip
                k = members[-1]
                folded = 0 <= k < len(items) and not items[k].show_details
                functions = set(field.subtotals) - {"default"}
                on = bool(field.subtotals) and field.subtotal_top and bool(field.outline)
                if folded or (on and len(functions) <= 1):
                    kind = "default"
            if not on_rows and kind != "grand" and 0 < len(members) < len(cols):
                items = [i for i in refresh.items.get(names[cols[len(members) - 1]], ())
                         if i.type == "data"]  # fmt: skip
                if 0 <= members[-1] < len(items) and not items[members[-1]].show_details:
                    kind = "data"  # a collapsed item's line is an item's
            out.append(PivotLine(kind, 0, members))
        return out

    return replace(refresh, row_lines=resolve(refresh.row_lines, True),
                   column_lines=resolve(refresh.column_lines, False),
                   items=_captions_kept(table, refresh))  # fmt: skip


def _captions_kept(table: PivotTable, refresh: PivotRefresh) -> dict[str, Sequence[PivotItem]]:
    """The refresh's items, each without a caption of its own given its item's old one.

    A renamed item or group keeps its name (``n``) through a refresh.
    """
    out: dict[str, Sequence[PivotItem]] = {}
    for name, items in refresh.items.items():
        field = next((f for f in table.fields if f.name == name), None)
        old = {identity(i.value): i.caption for i in (field.items if field else ())
               if i.type == "data" and i.caption is not None}  # fmt: skip
        out[name] = [replace(i, caption=old[identity(i.value)])
                     if i.caption is None and i.type == "data" and identity(i.value) in old
                     else i for i in items]  # fmt: skip
    return out


def whole_lines(lines: Sequence[PivotLine]) -> list[PivotLine]:
    """``lines`` with their members whole (``repeat`` resolved)."""
    out: list[PivotLine] = []
    previous: tuple[int, ...] = ()
    for line in lines:
        previous = previous[: line.repeat] + tuple(line.members)
        out.append(PivotLine(line.type, 0, previous, line.data_field))
    return out


def blank_lines(refresh: PivotRefresh, levels: Sequence[int]) -> PivotRefresh:
    """``refresh`` with a blank line after each group of the row fields at ``levels``.

    As Excel lays out a field's "Insert blank line after each item label" (``insertBlankRow``;
    capture ``pivot_layout_options``): after the group's last line, its subtotal included, the
    deeper fields' first, and one alone where a line ends the groups of two (capture
    ``pivot_three_fields``); the values re-keyed to the lines' new places.
    """
    lines = list(refresh.row_lines)
    out: list[PivotLine] = []
    moved: dict[int, int] = {}
    for k, line in enumerate(lines):
        moved[k] = len(out)
        out.append(line)
        if line.type == "grand":
            continue
        after = lines[k + 1].members if k + 1 < len(lines) and lines[k + 1].type != "grand" else ()
        for level in sorted(levels, reverse=True):
            group = tuple(line.members[: level + 1])
            if len(group) == level + 1 and tuple(after[: level + 1]) != group:
                out.append(PivotLine("blank", 0, group))
                break
    values = {(moved[i], j, d): v for (i, j, d), v in refresh.values.items()}
    return dataclasses.replace(refresh, row_lines=out, values=values)


def pairs(lines: Sequence[PivotLine]) -> list[tuple[tuple[int, ...], str]]:
    """Normal lines (:func:`normal_lines`) as (members, kind).

    The kind: ``item``, ``subtotal`` (the automatic one), ``grand``, or the subtotal function's
    line type (``sum``, ...).
    """
    kinds = {"data": "item", "default": "subtotal", "grand": "grand", "blank": "blank"}
    return [(tuple(line.members), kinds.get(line.type, line.type)) for line in lines]


def function_word(kind: str) -> str:
    return _FUNCTION_WORDS[kind]


# Values ---------------------------------------------------------------------------------------


def _upper(c: str) -> str:
    u = c.upper()
    return u if len(u) == 1 else c


def identity(value: CacheValue) -> tuple[Any, ...]:
    """The key equal for values that are one item: text by each letter's simple upper case."""
    if value is None:
        return ("blank",)
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, ErrorCode):
        return ("error", value.text)
    if isinstance(value, datetime.datetime):
        return ("date", value)
    if isinstance(value, str):
        return ("text", "".join(_upper(c) for c in value))
    return ("number", float(value))


def _esc(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _iso(value: datetime.datetime) -> str:
    return value.replace(microsecond=0).isoformat(timespec="seconds")


def item_xml(value: CacheValue, extra: str = "") -> str:
    """A cache value as a shared item or an inline record value."""
    if value is None:
        return f"<m{extra}/>"
    if isinstance(value, bool):
        return f'<b v="{int(value)}"{extra}/>'
    if isinstance(value, ErrorCode):
        return f'<e v="{_esc(value.text)}"{extra}/>'
    if isinstance(value, datetime.datetime):
        return f'<d v="{_iso(value)}"{extra}/>'
    if isinstance(value, str):
        return f'<s v="{_esc(value)}"{extra}/>'
    return f'<n v="{number_text(float(value))}"{extra}/>'


def serial(value: datetime.datetime, date1904: bool = False) -> float:
    """A date of a pivot cache as the number its cells hold.

    Counted from 30 December 1899, before March 1900 too, where a cell of serial 1 (``1/1/1900``)
    is 31 December 1899 in the cache, and a time of day that day's (capture ``pivot_old_headers``).
    """
    base = datetime.datetime(1904, 1, 1) if date1904 else datetime.datetime(1899, 12, 30)
    past = value - base
    return past.days + (past.seconds + past.microseconds / 1e6) / 86400


def flags(
    values: Sequence[CacheValue], *, count: int | None, present: Sequence[CacheValue] | None = None
) -> str:
    """A field's ``sharedItems`` attributes for ``values``, as Excel writes them.

    ``present``: those of its records, where ``values`` hold items gone from the source too, which
    ``containsNonDate`` does not count (capture ``pivot_old_headers``).
    """
    kinds = set()
    numbers: list[float] = []
    dates: list[datetime.datetime] = []
    long_text = False
    for v in values:
        if v is None:
            kinds.add("blank")
        elif isinstance(v, bool):
            kinds.add("bool")
        elif isinstance(v, ErrorCode):
            kinds.add("error")
        elif isinstance(v, datetime.datetime):
            kinds.add("date")
            dates.append(v)
        elif isinstance(v, str):
            kinds.add("text")
            long_text = long_text or len(v) > 255
        else:
            kinds.add("number")
            numbers.append(float(v))
    typed = kinds - {"blank"}
    stringy = bool(kinds & {"text", "bool", "error"})
    a: list[tuple[str, str]] = []
    if not stringy and "blank" not in kinds and typed:
        a.append(("containsSemiMixedTypes", "0"))
    here = values if present is None else present
    if "date" in kinds and all(v is None or isinstance(v, datetime.datetime) for v in here):
        a.append(("containsNonDate", "0"))
    if "date" in kinds:
        a.append(("containsDate", "1"))
    if not stringy and typed:
        a.append(("containsString", "0"))
    if "blank" in kinds:
        a.append(("containsBlank", "1"))
    if len(typed) > 1:
        a.append(("containsMixedTypes", "1"))
    if numbers and not dates:
        a.append(("containsNumber", "1"))
        if all(n.is_integer() for n in numbers):
            a.append(("containsInteger", "1"))
        a += [("minValue", number_text(min(numbers))), ("maxValue", number_text(max(numbers)))]
    if dates:
        midnight, day = datetime.time(), datetime.timedelta(days=1)
        last = max(d + day if d.time() == midnight else d for d in dates)
        a += [("minDate", _iso(min(dates))), ("maxDate", _iso(last))]
    if count is not None:
        a.append(("count", str(count)))
    if long_text:
        a.append(("longText", "1"))
    return "".join(f' {k}="{v}"' for k, v in a)


# The cache ------------------------------------------------------------------------------------


_FIELD = re.compile(rb"<cacheField\b[^>]*?(?:/>|>.*?</cacheField>)", re.S)


def _set_attr(element: bytes, name: bytes, value: str) -> bytes:
    pattern = rb"\s" + re.escape(name) + rb'="[^"]*"'
    new = b" " + name + b'="' + _esc(value).encode() + b'"'
    if re.search(pattern, element):
        return re.sub(pattern, lambda _: new, element, count=1)
    end = len(element) - (2 if element.endswith(b"/>") else 1)
    return element[:end] + new + element[end:]


def _of_version(element: bytes, name: bytes) -> bytes:
    """The version attribute ``name`` at least 8, today's Excel (capture ``pivot_no_style``)."""
    m = re.search(rb"\s" + name + rb'="(\d+)"', element)
    return element if m is not None and int(m[1]) >= 8 else _set_attr(element, name, "8")


def _first(pattern: bytes, data: bytes, new: bytes) -> bytes:
    """``data`` with the first match of ``pattern`` replaced by ``new`` (taken as is)."""
    m = re.search(pattern, data, re.S)
    return data if m is None else data[: m.start()] + new + data[m.end() :]


def cache_xml(
    data: bytes,
    refresh: PivotRefresh,
    names: Sequence[str],
    records: int,
    now: datetime.datetime,
    calculated: Sequence[CalculatedItem] = (),
    stamps: bool = True,
) -> bytes:
    """The cache definition ``data`` as Excel writes it after ``refresh``.

    ``calculated``: its calculated items, in file order. ``stamps``: who refreshed it and when, and
    the fields' number formats, are the refresh's; an edit of a table leaves them.
    """
    data = unprefixed(data)
    root = re.search(rb"<pivotCacheDefinition\b[^>]*>", data)
    if root is None:
        raise ValueError("the pivot cache definition is not as Excel writes it")
    head = root[0]
    if not stamps:
        pass
    elif refresh.refreshed_by is None:  # an attribute the schema leaves optional
        head = re.sub(rb'\s+refreshedBy="[^"]*"', b"", head, count=1)
    else:
        head = _set_attr(head, b"refreshedBy", refresh.refreshed_by)
    if stamps:
        head = _set_attr(head, b"refreshedDate", repr(serial(now)))
        head = _of_version(head, b"refreshedVersion")
    head = _set_attr(head, b"recordCount", str(records))
    data = data[: root.start()] + head + data[root.end() :]
    fields = list(_FIELD.finditer(data))
    if len(fields) != len(names):
        raise ValueError("the cache's fields are not the definition's")
    out, at = b"", 0
    for name, m in zip(names, fields, strict=True):
        element = m[0]
        number_format = refresh.number_formats.get(name) if stamps else None
        if number_format is not None:
            open_tag = re.match(rb"<cacheField\b[^>]*>", element)
            assert open_tag is not None
            element = _set_attr(open_tag[0], b"numFmtId", str(number_format)) + (
                element[open_tag.end() :])  # fmt: skip
        group = refresh.groups.get(name)
        if group is not None:
            element = _first(rb"<fieldGroup\b[^>]*?(?:/>|>.*?</fieldGroup>)", element,
                             _group_xml(element, group))  # fmt: skip
        if name not in refresh.source:  # a field grouping adds: no records, no shared items
            out += data[at : m.start()] + element
            at = m.end()
            continue
        values = refresh.source[name]
        shared = refresh.shared_items.get(name)
        if shared is None:
            items = f"<sharedItems{flags(values, count=None)}/>"
        else:
            present = {identity(v) for v in values}
            mine = {c.name for c in calculated if names[c.field] == name}
            body = "".join(
                item_xml(v, ' f="1"' if v in mine else "" if identity(v) in present else ' u="1"')
                for v in shared
            )
            # items gone from the source count in the flags and bounds (pivot_slicer_states)
            held = [*values, *(v for v in shared if identity(v) not in present)]
            said = flags(held, count=len(shared), present=values)
            items = f"<sharedItems{said}>{body}</sharedItems>"
        element = _first(rb"<sharedItems\b[^>]*?(?:/>|>.*?</sharedItems>)", element,
                         items.encode())  # fmt: skip
        out += data[at : m.start()] + element
        at = m.end()
    data = _renumbered_items(out + data[at:], refresh, names, calculated)
    return with_clean_mark(data, True) if stamps else data


_SAVED_FORMULA = re.compile(  # possessive throughout: a long text fails at once
    r"""(?:
        (?:'(?:[^']|'')*+'|[^\W\d][\w.]*+) \[ (?:'(?:[^']|'')*+'|[^\]'"])++ \]  # Region[East]
        | "(?:[^"]|"")*+"                                                # a text
        | (?:\d++(?:\.\d*+)?|\.\d++)(?:[Ee][+-]?\d++)?                  # a number
        | [^\W\d][\w.]*+(?=\() | (?:TRUE|FALSE)\b | \#[A-Z0-9/]++[!?]?  # a function, a value
        | [-+*/^&=<>(),%]
    )++""",
    re.X,
)


def saved_form(formula: str) -> bool:
    """Whether a calculated item's formula is written as Excel saves one.

    Every item named with its field (``Region[East]``), without spaces or a leading ``=``. Excel
    rewrites another (``=East + 'West'``) so when it loads the file (capture
    ``pivot_calc_items``).
    """
    return not formula.startswith("=") and _SAVED_FORMULA.fullmatch(formula) is not None


def _renumbered_items(
    data: bytes, refresh: PivotRefresh, names: Sequence[str], calculated: Sequence[CalculatedItem]
) -> bytes:
    """The ``calculatedItems``, each naming its shared item where the refresh left it.

    Their formulas are the refresh's, as Excel rewrites them (captures ``pivot_calc_items``),
    or kept where it gives none; their order is kept.
    """
    block = re.search(rb"<calculatedItems\b[^>]*>.*?</calculatedItems>", data, re.S)
    if block is None or not calculated:
        return data
    out, at = b"", 0
    elements = re.finditer(rb"<calculatedItem\b[^>]*>.*?</calculatedItem>", block[0], re.S)
    for item, m in zip(calculated, elements, strict=True):
        shared = list(refresh.shared_items.get(names[item.field], ()))
        if item.name not in shared:
            raise ValueError(f"the refresh's shared items lack the calculated item {item.name!r}")
        new = re.sub(rb'<x v="\d+"', b'<x v="%d"' % shared.index(item.name), m[0], count=1)
        if refresh.calculated_items:
            end = new.index(b">") + 1
            new = _set_attr(new[:end], b"formula", item.formula) + new[end:]
        out += block[0][at : m.start()] + new
        at = m.end()
    return data[: block.start()] + out + block[0][at:] + data[block.end() :]


def _when(value: float | datetime.datetime | None) -> str:
    return _iso(value) if isinstance(value, datetime.datetime) else number_text(float(value or 0))


def _range_xml(span: GroupRange) -> str:
    """A ``rangePr`` as Excel writes it (capture ``pivot_group``)."""
    a = ""
    if not span.auto_start:
        a += ' autoStart="0"'
    if not span.auto_end:
        a += ' autoEnd="0"'
    if span.group_by != "range":
        a += f' groupBy="{span.group_by}"'
    dates = isinstance(span.start, datetime.datetime) or isinstance(span.end, datetime.datetime)
    kind = "Date" if dates else "Num"
    if span.start is not None:
        a += f' start{kind}="{_when(span.start)}"'
    if span.end is not None:
        a += f' end{kind}="{_when(span.end)}"'
    if span.interval != 1:
        a += f' groupInterval="{number_text(span.interval)}"'
    return f"<rangePr{a}/>"


def _group_xml(element: bytes, group: FieldGroup) -> bytes:
    """The field's ``fieldGroup`` with ``group``'s range and items, ``par`` and ``base`` kept."""
    old = re.search(rb"<fieldGroup\b[^>]*?(/?)>", element)
    head = old[0].rstrip(b"/>").rstrip(b">") + b">" if old else b"<fieldGroup>"
    span = _range_xml(group.range) if group.range is not None else ""
    if group.discrete:  # each base item's group, an index into the items (grouped by hand)
        span += (f'<discretePr count="{len(group.discrete)}">'
                 + "".join(f'<x v="{k}"/>' for k in group.discrete) + "</discretePr>")  # fmt: skip
    items = "".join(item_xml(v) for v in group.items)
    body = f'{span}<groupItems count="{len(group.items)}">{items}</groupItems>'
    return head + body.encode() + b"</fieldGroup>"


def records_xml(data: bytes, refresh: PivotRefresh, names: Sequence[str], count: int) -> bytes:
    """The records part ``data`` with the refresh's records."""
    data = unprefixed(data)
    root = re.search(rb"<pivotCacheRecords\b[^>]*?(/?)>", data)
    if root is None:
        raise ValueError("the pivot cache records are not as Excel writes them")
    head = _set_attr(root[0][:-2] + b">" if root[1] else root[0], b"count", str(count))
    index = {
        name: {identity(v): k for k, v in reversed(list(enumerate(shared)))}
        for name, shared in refresh.shared_items.items()
    }
    rows = []
    for r in range(count):
        cells = []
        for name in names:
            if name not in refresh.source:  # a field grouping adds has no records
                continue
            value = refresh.source[name][r]
            if name in index:
                k = index[name].get(identity(value))
                if k is None:
                    raise ValueError(f"{value!r} of field {name!r} is none of its shared items")
                cells.append(f'<x v="{k}"/>')
            else:
                cells.append(item_xml(value))
        rows.append("<r>" + "".join(cells) + "</r>")
    return data[: root.start()] + head + "".join(rows).encode() + b"</pivotCacheRecords>"


# The table ------------------------------------------------------------------------------------


@dataclass(frozen=True)
class Layout:
    """Where a refreshed table's cells go: its range, offsets, and each cell and its role."""

    top: int
    left: int
    bottom: int
    right: int
    header_row: int
    data_row: int
    data_column: int
    cells: dict[tuple[int, int], tuple[Any, str, int, int]]
    """(row, column) -> (value, role, level, number format id); role ``button``, ``plain``,
    ``row`` (a row label), ``value``."""
    pages: int = 0
    """The page fields above the table (``rowPageCount``)."""


def _header(field: PivotField) -> str:
    """A field's button: its caption where it has one (capture ``pivot_changes``, ``caption``)."""
    return field.name if field.caption is None else field.caption


def _label(item: PivotItem | None, date1904: bool) -> Any:
    if item is None:
        return None
    if item.caption is not None:
        return item.caption
    v = item.value
    if v is None:
        return "(blank)"
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, ErrorCode):
        return v.text
    if isinstance(v, datetime.datetime):
        return serial(v, date1904)
    return v


def _dated(item: PivotItem | None) -> int:
    """The number format of a date's label in a field without one; 0 for another value.

    14, with a time 22, a time of day alone 19 (captures ``pivot_refresh``, ``pivot_old_headers``).
    """
    value = None if item is None or item.caption is not None else item.value
    if not isinstance(value, datetime.datetime):
        return 0
    if value.date() == datetime.date(1899, 12, 30):
        return 19
    return 14 if value.time() == datetime.time() else 22


def _item_format(table: PivotTable, name: str, item: PivotItem | None) -> int:
    """The number format of an item's own cell: its field's, a text's too, or a date's 14."""
    own = next((f.number_format for f in table.fields if f.name == name), None) or 0
    return 0 if item is None else own or _dated(item)


def _text(refresh: PivotRefresh, field: str, position: int, label: Any) -> str:
    """An item's text in a subtotal's label.

    Its own for text, else the caller's (``PivotRefresh.item_texts``: a date or number as its
    number format shows it, the text Excel writes, capture ``pivot_tabular_formats``).

    Raises:
        ValueError: A date or number whose text the refresh does not give.
    """
    if isinstance(label, str):
        return label
    texts = refresh.item_texts.get(field, ())
    if not 0 <= position < len(texts):
        raise ValueError(f"a subtotal label of field {field!r} needs its items' texts "
                         "(item_texts)")  # fmt: skip
    return texts[position]


def chosen_items(table: PivotTable, refresh: PivotRefresh) -> list[int | None]:
    """Each page field's chosen item after ``refresh``, by position.

    The one chosen while it has data, else the next item with data, wrapping to the first;
    never (All) (capture ``pivot_page_formats``, cases ``leave_*``). ``None`` for (All) and for
    several items chosen (:func:`page_text`).
    """
    out: list[int | None] = []
    for page in table.page_fields:
        name = table.fields[page.field].name
        items = [i for i in refresh.items.get(name, ()) if i.type == "data"]
        item = refresh.page_items.get(name, page.item)
        if item is None:
            out.append(None)
            continue
        n = len(items)
        order = [(item + k) % n for k in range(n)] if n else []
        out.append(next((j for j in order if not items[j].missing), item))
    return out


def page_text(items: Sequence[PivotItem]) -> str | int:
    """A page field's cell without a chosen item, from its items after the refresh.

    ``(All)`` when no item is hidden; with items hidden (several chosen), the position of the
    one shown item that has data, if one alone has, else ``(Multiple Items)`` (capture
    ``pivot_shapes``, cases ``multi_*``: a shown item that left the data does not count, and
    none left shows ``(Multiple Items)``).
    """
    data = [i for i in items if i.type == "data"]
    if not any(i.hidden for i in data):
        return "(All)"
    shown = [k for k, i in enumerate(data) if not i.hidden and not i.missing]
    return shown[0] if len(shown) == 1 else "(Multiple Items)"


def outer_rows(table: PivotTable) -> list[PivotField]:
    """The row fields with another, or the values field, inside them."""
    return [table.fields[i] for i in table.row_fields[:-1] if i >= 0]


def tabular_form(table: PivotTable) -> bool:
    """Whether the table is in tabular form.

    No field on its axes is compact, and no outer row field in outline form: the innermost row
    field's and the column fields' outline flags lay out nothing (capture
    ``pivot_header_labels``). The table's own ``compact`` and ``outline`` only seed new fields;
    without fields on its axes, the table's own flag decides.
    """
    placed = [table.fields[i] for i in (*table.row_fields, *table.column_fields) if i >= 0]
    if not placed:
        return not table._compact_data
    outer = outer_rows(table) or placed
    return not any(f.compact for f in placed) and not any(f.outline for f in outer)


def tabular_rows(table: PivotTable) -> bool:
    """Whether the row labels are in tabular form, whatever the column fields' form.

    The table's headers are those of tabular form only where the column fields are too, and the
    innermost row field's outline flag counts where they are not (:func:`tabular_form`; captures
    ``pivot_table_options``, ``pivot_mixed_forms``).
    """
    rows = [table.fields[i] for i in table.row_fields if i >= 0]
    return tabular_form(table) or (
        bool(rows) and not any(f.compact for f in rows) and not any(f.outline for f in rows)
    )


def mixed_form(table: PivotTable) -> bool:
    """Whether its row fields are in different forms: compact or outline, and tabular.

    Each field's form says where the next one goes: its own column where it is compact, the next
    on lines of its own in outline form, the next beside its first in tabular form (capture
    ``pivot_mixed_forms``).
    """
    placed = [table.fields[i] for i in (*table.row_fields, *table.column_fields) if i >= 0]
    return bool(placed) and not tabular_rows(table) and not (
        all(f.outline for f in outer_rows(table))
        and all(f.outline for f in placed if f.compact)
    )  # fmt: skip


@dataclass(frozen=True)
class RowLevel:
    """A level of the rows of a table whose values field is among them (:func:`row_levels`)."""

    field: int  # -2: the values field
    own: bool  # its items on lines of their own, before the lines inside them
    column: int  # its column among the row labels'
    indent: int  # its place among the levels sharing that column
    outline: bool  # in outline form, its names on lines of their own where fields follow


def row_levels(table: PivotTable) -> list[RowLevel]:
    """The row fields, the values field (-2) among them, each with its place on the sheet.

    A field in outline form has its items on lines of their own, and one that is compact too
    leaves the next field in its column. The values field's form is the table's ``outlineData``
    and ``compactData``, whatever its ``outline``, ``compact`` and its fields' form (capture
    ``pivot_values_form``): Excel's menus write both, and without ``outlineData`` its names stand
    beside their blocks' first lines, in a column of their own.
    """
    out: list[RowLevel] = []
    column = first = 0
    last = len(table.row_fields) - 1
    for k, i in enumerate(table.row_fields):
        if i < 0:
            outline, compact = table._outline_data, table._compact_data
        else:
            outline, compact = bool(table.fields[i].outline), bool(table.fields[i].compact)
        out.append(RowLevel(i, outline and k < last, column, k - first, outline))
        if not (compact and outline):
            column, first = column + 1, k + 1
    return out


_MOST_VALUES = 5_000_000
"""The most value cells a table is laid out with, the empty ones among them.

Excel writes each, with its number format, so a table's cost is its lines times its columns
however few hold a value: about half a kilobyte and 12 microseconds a cell. A table above this is
refused before anything is written.
"""


def layout(
    table: PivotTable, refresh: PivotRefresh, date1904: bool, repeat: frozenset[str] = frozenset()
) -> Layout:
    """The cells :func:`_layout` gives, the fields' headers left out where the table hides them.

    "Display field captions and filter drop downs" off (``showHeaders="0"``; capture
    ``pivot_table_options``): every button of the table is blank but a lone value's name, and its
    top row goes where nothing is left in it. The page fields above keep theirs, and the classic
    layout its row for dropped fields.
    """
    count = (max(len(refresh.row_lines), 1) * max(len(refresh.column_lines), 1)
             * max(len(table.data_fields), 1))  # fmt: skip
    if count > _MOST_VALUES:
        raise ValueError(f"a pivot table of {count:,} values, empty ones among them, where xlio "
                         f"writes {_MOST_VALUES:,} at most")  # fmt: skip
    at = _layout(table, refresh, date1904, repeat)
    if table.show_field_headers or not at.cells:
        return at
    one = len(table.data_fields) == 1 and -2 not in table.row_fields
    name = table.data_fields[0].name if one else None
    cells = {k: cell for k, cell in at.cells.items()
             if k[0] < at.top or cell[1] != "button" or (k == (at.top, at.left)
                                                         and cell[0] == name)}  # fmt: skip
    if table.classic_layout or any(r == at.top for r, _ in cells):
        return replace(at, cells=cells)
    cells = {(r - (r > at.top), c): cell for (r, c), cell in cells.items()}
    return replace(at, cells=cells, bottom=at.bottom - 1, header_row=max(at.header_row - 1, 0),
                   data_row=at.data_row - 1)  # fmt: skip


def _layout(
    table: PivotTable, refresh: PivotRefresh, date1904: bool, repeat: frozenset[str]
) -> Layout:
    """The compact layout's cells for ``refresh`` of ``table`` at its location's top left.

    ``repeat``: the fields whose item labels are repeated on each of their lines in tabular form
    (``fillDownLabels``; capture ``pivot_layout_options``).

    Raises:
        ValueError: Two or more data fields with two or more column fields (not in the core
            subset).
    """
    from xlio._clear import parse_box

    box = parse_box(table.location.ref)
    if box is None:
        raise ValueError("the pivot table has no location")
    top, left = box[0], box[1]
    names = [f.name for f in table.fields]
    rows = [names[i] for i in table.row_fields if i >= 0]
    heading = [_header(table.fields[i]) for i in table.row_fields if i >= 0]
    cols = [names[i] for i in table.column_fields if i >= 0]
    data = table.data_fields
    formats = {f.name: f.number_format or 0 for f in table.fields}
    below = {f.name for f in table.fields if not f.subtotal_top or not f.outline}
    grand = table.grand_total_caption or "Grand Total"
    row_caption = table.row_header_caption or "Row Labels"
    cells: dict[tuple[int, int], tuple[Any, str, int, int]] = {}

    def item(field_name: str, position: int) -> PivotItem | None:
        items = [i for i in refresh.items[field_name] if i.type == "data"]
        return items[position] if 0 <= position < len(items) else None

    if -2 in table.row_fields:
        return _values_on_rows(table, refresh, date1904, item, cells, (top, left), repeat)
    if not rows and not cols:  # capture pivot_shapes, cases empty_*
        return _no_fields(table, refresh, date1904, item, cells, (top, left, box[2], box[3]))
    # tabular form: each row field in a column of its own, the fields' names as the headers,
    # labels plain and subtotals below their groups (capture pivot_tabular)
    tabular = tabular_form(table)
    # no field compact, nor the table: the fields' names as the headers, in outline form too, its
    # labels as tabular form's; else Row Labels and Column Labels (capture pivot_header_labels)
    placed_fields = [table.fields[i] for i in (*table.row_fields, *table.column_fields) if i >= 0]
    named = tabular or not (table._compact_data or any(f.compact for f in placed_fields))
    plain = named and not tabular and bool(rows)
    span = max(len(rows), 1) if tabular else 1  # the columns of row labels
    # outline form: a field not compact puts the next in a column of its own, its items on
    # lines of their own as in compact form (capture pivot_outline)
    levels = row_levels(table)
    column_of = [level.column for level in levels]
    if not tabular and rows:
        span = column_of[-1] + 1
    # the classic layout (gridDropZones) keeps a row above the row fields' names and a column beside
    # the column fields' for the fields dropped there (capture pivot_no_style, classic_*)
    classic = table.classic_layout and bool(data)
    if table.classic_layout and not data and not (rows and cols):
        raise ValueError("a pivot table in the classic layout without values, its rows or columns "
                         "empty, where Excel draws a placeholder")  # fmt: skip
    if not rows and cols and len(data) != 1 and not classic:  # none: the values from the table's
        span = 0  # first column (captures pivot_axis_formats, two; pivot_outline, nodata_cols)
    first_column = left + span
    slots: list[tuple[int, int]] = []
    if cols:
        # with two or more data fields the values field is one of the column fields, its items
        # the data fields (captures pivot_combos, pivot_values_first, pivot_values_rows)
        if len(data) == 1 and (rows or classic):  # without rows the name is beside the values
            cells[top, left] = (data[0].name, "button", 0, 0)
        slots = _column_heads(table, refresh, date1904, item, cells, top, first_column, named)
        heads = len(cols) + (1 if len(data) > 1 else 0)
        if tabular:
            for k, name in enumerate(heading):
                head = row_caption if k == 0 and table._compact_data else name
                cells[top + heads, left + k] = (head, "button", 0, 0)
        elif rows:
            cells[top + heads, left] = (heading[0] if plain else row_caption, "button", 0, 0)
            for k, name in enumerate(heading):  # outline form: each column's first field's name
                if k and column_of[k] != column_of[k - 1]:
                    cells[top + heads, left + column_of[k]] = (name, "button", 0, 0)
        first_row = top + 1 + heads
        width = len(slots)
        header_row, data_row = 1, 1 + heads
    else:
        # "Show the Values row" puts one above two or more values' names (capture pivot_values_row)
        headed = classic or (table.show_values_row and len(data) > 1)
        head_row = top + 1 if headed else top
        if headed:
            place = left if len(data) == 1 else first_column
            name = data[0].name if len(data) == 1 else table.data_caption
            cells[top, place] = (name, "button", 0, 0)
        if tabular:
            for k, name in enumerate(heading):
                head = row_caption if k == 0 and table._compact_data else name
                cells[head_row, left + k] = (head, "button", 0, 0)
        else:
            cells[head_row, left] = (heading[0] if plain else row_caption, "button", 0, 0)
            for k, name in enumerate(heading):  # outline form: each column's first field's name
                if k and column_of[k] != column_of[k - 1]:
                    cells[head_row, left + column_of[k]] = (name, "button", 0, 0)
        for d, df in enumerate(data):
            name = "Total" if classic and len(data) == 1 else df.name
            cells[head_row, first_column + d] = (name, "plain", 0, 0)
        first_row = head_row + 1
        width = max(len(data), 1) if data else 0
        header_row, data_row = (1 if len(data) <= 1 else 0), 1
        if headed:
            header_row, data_row = header_row + 1, 2
    beside = tabular_rows(table)  # tabular form's row labels
    shown_before: tuple[int, ...] = ()
    shown_lines = pairs(refresh.row_lines) if rows or data else []  # none: the headers alone
    for i, (members, kind) in enumerate(shown_lines):
        row = first_row + i
        if kind == "blank":  # its label cell empty in compact form (pivot_layout_options)
            if not beside and not plain:  # at its field's level (pivot_three_fields)
                level = len(members) - 1
                first = column_of.index(column_of[level])
                cells[row, left + column_of[level]] = (None, "row", level - first, 0)
        elif kind == "grand" and not rows and not span:
            pass
        elif kind == "grand" and not rows:  # the data field's name (capture pivot_layouts)
            cells[row, left] = ("Total" if classic else data[0].name, "plain", 0, 0)
        elif kind == "grand":
            number_format = formats[rows[0]] if rows else 0
            if beside or plain:  # the outer field's format (capture pivot_tabular_formats)
                cells[row, left] = (grand, "label" if number_format else "plain", 0, number_format)
            else:
                cells[row, left] = (grand, "row", 0, number_format)
        elif kind in FUNCTIONS:  # "East Count": indented as its field, or in its column in
            level = len(members) - 1  # tabular form (pivot_options, pivot_tabular_functions)
            label = _label(item(rows[level], members[-1]), date1904)
            text = _text(refresh, rows[level], members[-1], label)
            if beside:
                cells[row, left + level] = (f"{text} {function_word(kind)}", "plain", 0, 0)
            else:
                cells[row, left] = (f"{text} {function_word(kind)}", "row", level, 0)
        elif beside:
            folded = kind == "subtotal" and not getattr(
                item(rows[len(members) - 1], members[-1]), "show_details", True
            )
            if (
                folded
            ):  # a collapsed item: its own line, labeled as an item (pivot_collapsed_formats)
                kind = "item"
            if kind == "subtotal":
                level = len(members) - 1
                label = _label(item(rows[level], members[-1]), date1904)
                text = _text(refresh, rows[level], members[-1], label)
                number_format = formats[rows[level]]
                role = "label" if number_format else "plain"
                cells[row, left + level] = (f"{text} Total", role, 0, number_format)
                for outer, position in enumerate(members[:-1]):
                    if rows[outer] in repeat:  # repeated on the inner subtotals' lines too
                        shown = item(rows[outer], position)
                        outer_format = formats[rows[outer]] or _dated(shown)
                        outer_role = "label" if outer_format else "plain"
                        cells[row, left + outer] = (_label(shown, date1904), outer_role, 0,
                                                    outer_format)  # fmt: skip
                shown_before = members[:-1]  # the outer ones go on (capture pivot_three_fields)
            else:
                for level, position in enumerate(members):
                    if shown_before[: level + 1] != members[: level + 1] or rows[level] in repeat:
                        shown = item(rows[level], position)
                        # dates and numbers with the field's format, no alignment; a date in a
                        # field without one as 14 (capture pivot_tabular_formats)
                        number_format = formats[rows[level]]
                        number_format = number_format or _dated(shown)
                        role = "label" if number_format else "plain"
                        cells[row, left + level] = (_label(shown, date1904), role, 0,
                                                    number_format)  # fmt: skip
                shown_before = members
        else:
            deepest = len(members) - 1
            # below its group, but for a collapsed item's own line
            total = (
                kind == "subtotal"
                and rows[deepest] in below
                and getattr(item(rows[deepest], members[-1]), "show_details", True)
            )
            for level, position in enumerate(members):
                if level < deepest:  # an outer item: on a line of its own, or in tabular form
                    # beside the first line inside it; repeated on the others but in compact form,
                    # whose column is the inner items' (captures pivot_mixed_forms,
                    # pivot_forms_more)
                    again = rows[level] in repeat and levels[level].column != levels[deepest].column
                    above = total or shown_before[: level + 1] == members[: level + 1]
                    if (levels[level].own or above) and not again:
                        continue
                shown = item(rows[level], position)
                value = _label(shown, date1904)
                if total and level == deepest:  # captures pivot_totals, pivot_mixed_forms
                    value = f"{_text(refresh, rows[level], position, value)} Total"
                number_format = formats[rows[level]] or _dated(shown)
                at = left + column_of[level]
                if plain:  # as in tabular form: no alignment (capture pivot_build_options, outline)
                    cells[row, at] = (
                        value, "label" if number_format else "plain", 0, number_format)  # fmt: skip
                else:
                    cells[row, at] = (value, "row", levels[level].indent, number_format)
            shown_before = members[:-1] if total else members
        for j in range(width if data else 0):  # no data fields: no value cells (pivot_outline)
            c, d = slots[j] if cols else (0, j)
            got = refresh.values.get((i, c, d))
            if isinstance(got, datetime.datetime):
                got = serial(got, date1904)
            cells[row, first_column + j] = (got, "value", 0, data[d].number_format or 0)
    _page_cells(table, refresh, date1904, item, cells, top, left)
    bottom = first_row + len(shown_lines) - 1
    if first_column - 1 + width < left:  # no column a cell could take
        raise ValueError("the refresh has no column lines for a pivot table with column fields")
    return Layout(top, left, bottom, first_column - 1 + width, header_row, data_row, span, cells,
                  page_places(table)[1])  # fmt: skip


def _column_fields(table: PivotTable) -> list[int]:
    """The column fields, with the values field (-2) among them.

    It is there where two or more data fields are shown across, last where the definition does
    not place it.
    """
    fields = list(table.column_fields)
    if len(table.data_fields) > 1 and -2 not in fields and -2 not in table.row_fields:
        fields.append(-2)
    return fields


def value_columns(
    table: PivotTable, refresh: PivotRefresh
) -> list[tuple[int, tuple[int, ...], str, int | None]]:
    """The column lines as Excel shows them, as :func:`value_rows` gives the row lines.

    A collapsed item has a line per data field, labeled as a shown one (capture
    ``pivot_collapsed_columns``).
    """
    fields = _column_fields(table)
    lines = pairs(refresh.column_lines)
    if -2 not in fields:
        return [(j, members, kind, 0) for j, (members, kind) in enumerate(lines)]
    return _value_lines(lines, fields.index(-2), len(fields) - 1, len(table.data_fields),
                        own=(False,) * len(fields), tops=False,
                        folded=frozenset(m for m, kind in lines if kind == "item"
                                         and len(m) < len(fields) - 1))  # fmt: skip


def _column_heads(
    table: PivotTable,
    refresh: PivotRefresh,
    date1904: bool,
    item: Any,
    cells: dict[tuple[int, int], tuple[Any, str, int, int]],
    top: int,
    first_column: int,
    named: bool,
) -> list[tuple[int, int]]:
    """The column fields' buttons and the column lines' labels above the values.

    ``named``: a button for each field, by its name, instead of one ``Column Labels``.
    Returns each sheet column's (column line, data field). The values field is laid out as a
    column field whose items are the data fields: its names in a row of their own, a subtotal
    of a field before it once per data field (``East Sum of Amount``, ``2023 Max of Amount``),
    of one after it ``East Total``, the grand total once per data field (``Total Sum of
    Amount``) (captures ``pivot_combos``, ``pivot_options``, ``pivot_values_first``,
    ``pivot_values_rows``).
    """
    names = [f.name for f in table.fields]
    fields = _column_fields(table)
    place = fields.index(-2) if -2 in fields else len(fields)
    formats = {i: table.fields[i].number_format or 0 for i in fields if i >= 0}
    data = table.data_fields
    source_names = [f.name for f in table.cache.fields]
    grand = table.grand_total_caption or "Grand Total"
    if named:
        for k, i in enumerate(fields):
            # the table's own compact flag on: each axis's first header is its caption
            # (tests/files/pivot_formats, base_tab); the Values button among them
            name = table.data_caption if i == -2 else _header(table.fields[i])
            head = "Column Labels" if k == 0 and table._compact_data and i != -2 else name
            cells[top, first_column + k] = (head, "button", 0, 0)
    else:
        cells[top, first_column] = ("Column Labels", "button", 0, 0)

    def name_of(f: int) -> str:
        return names[fields[f]]

    slots: list[tuple[int, int]] = []
    shown: tuple[int, ...] = ()
    for k, (j, members, kind, d) in enumerate(value_columns(table, refresh)):
        column = first_column + k
        slots.append((j, d or 0))
        if kind == "grand":
            text = grand if place == len(fields) else f"Total {data[d or 0].name}"
            form = formats.get(fields[0], 0)  # the outer field's (pivot_group_changes)
            cells[top + 1, column] = (text, "label" if form else "plain", 0, form)
            shown = ()
        elif kind == "subtotal" or kind in FUNCTIONS:  # "2023 Max" (pivot_options)
            f = len(members) - 1
            label = _label(item(name_of(f), members[-1]), date1904)
            text = _text(refresh, name_of(f), members[-1], label)
            word = "Total" if kind == "subtotal" else function_word(kind)
            across = place < len(members) and members[place] == ALL_ITEMS
            if (f < place or across) and place < len(
                fields
            ):  # each data field's: "East Sum of Amount" (pivot_options)
                word = data[d or 0].name if kind == "subtotal" else (
                    f"{word} of {source_names[data[d or 0].field]}")  # fmt: skip
            form = formats.get(fields[f], 0) if kind == "subtotal" else 0
            cells[top + 1 + f, column] = (
                f"{text} {word}", "label" if form else "plain", 0, form)  # fmt: skip
            shown = members[:f]  # the outer labels stay (capture pivot_three_fields)
        else:
            for f, position in enumerate(members):
                if position == ALL_ITEMS:  # hidden under a collapsed item
                    if table.merge_labels:
                        cells[top + 1 + f, column] = (None, "hidden", 0, 0)
                    continue
                # repeated in every form over its block, not over totals (pivot_repeat_columns)
                again = f != place and table.fields[fields[f]].repeat_labels
                if shown[: f + 1] == members[: f + 1] and not again:
                    continue
                if f == place:
                    cells[top + 1 + f, column] = (data[position].name, "plain", 0, 0)
                else:  # in its field's number format (capture pivot_items_gone)
                    held = item(name_of(f), position)
                    form = _item_format(table, name_of(f), held)
                    value = _label(held, date1904)
                    cells[top + 1 + f, column] = (value, "label" if form else "plain", 0, form)
            shown = members
    return slots


def page_places(table: PivotTable) -> tuple[list[tuple[int, int]], int, int]:
    """Each page field's (row, column) among the rows and the pairs of columns above the table.

    And how many rows and pairs they take: a column of them, or as "Report filter fields per
    column" (or per row, over then down) lays them, a pair of cells each, one column empty
    between two pairs (capture ``pivot_page_columns``).
    """
    return places(len(table.page_fields), table.pages_per_line, table.pages_over_then_down)


def places(count: int, per_line: int, over: bool) -> tuple[list[tuple[int, int]], int, int]:
    """:func:`page_places` of ``count`` page fields."""
    if not count:
        return [], 0, 0
    line = min(per_line or count, count)
    other = -(-count // line)
    if over:
        return [(k // line, k % line) for k in range(count)], other, line
    return [(k % line, k // line) for k in range(count)], line, other


def _page_cells(
    table: PivotTable,
    refresh: PivotRefresh,
    date1904: bool,
    item: Any,
    cells: dict[tuple[int, int], tuple[Any, str, int, int]],
    top: int,
    left: int,
) -> None:
    """The page fields above the table, a blank row between.

    Each shows "(All)", or the item shown (captures ``pivot_pages``, ``pivot_filters``).
    """
    places, rows, _ = page_places(table)
    for k, page in enumerate(table.page_fields):
        row = top - 1 - rows + places[k][0]
        column = left + 3 * places[k][1]
        name = table.fields[page.field].name
        cells[row, column] = (_header(table.fields[page.field]), "button", 0, 0)
        picked = chosen_items(table, refresh)[k]
        cell = page_text(refresh.items.get(name, ())) if picked is None else picked
        chosen = cell if isinstance(cell, str) else _label(item(name, cell), date1904)
        shown = None if isinstance(cell, str) else item(name, cell)
        # a number or date to the left, as a row's label, in its field's format (captures
        # pivot_slicers, page_other; pivot_items_gone)
        number = isinstance(chosen, (int, float))
        form = _item_format(table, name, shown)
        role = "row" if number else "label" if form else "plain"
        cells[row, column + 1] = (chosen, role, 0, form)


def _no_fields(
    table: PivotTable,
    refresh: PivotRefresh,
    date1904: bool,
    item: Any,
    cells: dict[tuple[int, int], tuple[Any, str, int, int]],
    box: tuple[int, int, int, int],
) -> Layout:
    """The layout of a table without row or column fields (capture ``pivot_shapes``).

    Its data fields' names in a row, their totals under them, from the table's top left, its page
    fields above (capture ``pivot_page_columns``). With no data fields either but page fields, its
    one top left cell, empty; with nothing at all, the place the Insert > PivotTable dialog gives an
    empty table, whatever the location was (18 rows of 3 columns, ``firstHeaderRow`` and
    ``firstDataRow`` 1; capture ``pivot_bare``), and the placeholder Excel draws over it written as
    its cells' borders (role ``frame``, the level the cell's place: 3 x row place + column place, 0
    first, 1 between, 2 last).
    """
    top, left = box[:2]
    data = table.data_fields
    if not data:
        if table.page_fields:
            _page_cells(table, refresh, date1904, item, cells, top, left)
            return Layout(top, left, top, left, 0, 0, 0, cells, page_places(table)[1])
        bottom, right = top + 17, left + 2
        for r in range(top, bottom + 1):
            for c in range(left, right + 1):
                place = 3 * (0 if r == top else 2 if r == bottom else 1) + (
                    0 if c == left else 2 if c == right else 1)  # fmt: skip
                cells[r, c] = (None, "frame", place, 0)
        return Layout(top, left, bottom, right, 1, 1, 0, cells, 0)
    if table.classic_layout:  # capture pivot_old_formats, classic_value_alone
        if len(data) > 1:  # a row and a column for the fields dropped there (pivot_mixed_forms)
            cells[top, left + 1] = (table.data_caption, "button", 0, 0)
            cells[top + 2, left] = ("Total", "plain", 0, 0)
            for d, df in enumerate(data):
                got = refresh.values.get((0, 0, d))
                got = serial(got, date1904) if isinstance(got, datetime.datetime) else got
                cells[top + 1, left + 1 + d] = (df.name, "plain", 0, 0)
                cells[top + 2, left + 1 + d] = (got, "value", 0, df.number_format or 0)
            _page_cells(table, refresh, date1904, item, cells, top, left)
            return Layout(top, left, top + 2, left + len(data), 1, 2, 1, cells,
                          page_places(table)[1])  # fmt: skip
        got = refresh.values.get((0, 0, 0))
        got = serial(got, date1904) if isinstance(got, datetime.datetime) else got
        cells[top, left] = (data[0].name, "button", 0, 0)
        cells[top, left + 1] = cells[top + 1, left] = ("Total", "plain", 0, 0)
        cells[top + 1, left + 1] = (got, "value", 0, data[0].number_format or 0)
        _page_cells(table, refresh, date1904, item, cells, top, left)
        return Layout(top, left, top + 1, left + 1, 1, 1, 1, cells, page_places(table)[1])
    headed = int(table.show_values_row and len(data) > 1)  # capture pivot_values_row, two_alone
    if headed:
        cells[top, left] = (table.data_caption, "button", 0, 0)
    for d, df in enumerate(data):
        got = refresh.values.get((0, 0, d))
        if isinstance(got, datetime.datetime):
            got = serial(got, date1904)
        cells[top + headed, left + d] = (df.name, "plain", 0, 0)
        cells[top + headed + 1, left + d] = (got, "value", 0, df.number_format or 0)
    _page_cells(table, refresh, date1904, item, cells, top, left)
    return Layout(top, left, top + headed + 1, left + len(data) - 1,
                  1 if headed or len(data) == 1 else 0, 1 + headed, 0, cells,
                  page_places(table)[1])  # fmt: skip


def _common(a: tuple[int, ...], b: tuple[int, ...]) -> int:
    """How many leading members ``b`` shares with ``a`` (a line's ``r``)."""
    n = 0
    while n < min(len(a), len(b)) and a[n] == b[n]:
        n += 1
    return n


def value_rows(
    table: PivotTable, refresh: PivotRefresh
) -> list[tuple[int, tuple[int, ...], str, int | None]]:
    """With the values on the rows, each line as Excel shows it: ``(index, members, kind, d)``.

    Excel lays the values field out as a row field whose items are the data fields (capture
    ``pivot_values_rows``): ``members`` hold data field ``d``'s place among the row fields'
    where the line lies inside the values field. The lines under each item of the fields before
    the values field come once per data field, in a block each; a subtotal of a field before
    it once per data field after its group, its item's own line holding no values (capture
    ``pivot_shapes``, case ``nest_compact``); the grand total once per data field. Kinds:
    ``item``, ``parent`` (an item's own line, ``d`` ``None`` outside the values field),
    ``subtotal`` or a subtotal function's, ``blank``, ``grand``. A collapsed item before the
    values field has a line per data field, its hidden levels' members ``ALL_ITEMS``; a blank
    line follows each item's group of a field that asks for one (``insertBlankRow``), inside the
    values field's blocks too (capture ``pivot_more_layouts``).

    Raises:
        ValueError: Two levels hidden between a collapsed item and the values field, or subtotals
            by function of a collapsed item.
    """
    place = list(table.row_fields).index(-2)
    fields = [table.fields[i] for i in table.row_fields if i >= 0]
    lines = pairs(refresh.row_lines)
    folded = frozenset(
        m for m, kind in lines
        if 0 < len(m) < len(fields) and kind != "blank" and ALL_ITEMS not in m
        and not _shown(refresh.items.get(fields[len(m) - 1].name, ()), m[-1])
    )  # fmt: skip
    if any(place - len(m) > 1 for m in folded):
        raise ValueError("a collapsed item two fields or more before the values field on the rows")
    if any(kind in FUNCTIONS and m in folded for m, kind in lines):
        raise ValueError("subtotals by function of a collapsed item with the values on the rows")
    out = _value_lines(lines, place, len(fields), len(table.data_fields),
                       own=[level.own for level in row_levels(table)], tops=True,
                       folded=folded)  # fmt: skip
    blanks = [
        k for k, i in enumerate(table.row_fields[:-1]) if i >= 0 and table.fields[i].blank_line
    ]
    if not blanks:
        return out
    spaced: list[tuple[int, tuple[int, ...], str, int | None]] = []
    for n, line in enumerate(out):
        spaced.append(line)
        members, kind = line[1:3]
        if kind == "grand":
            continue
        after = out[n + 1][1] if n + 1 < len(out) and out[n + 1][2] != "grand" else ()
        for k in reversed(blanks):  # the deeper fields' first, one line alone
            group = members[: k + 1]
            if len(group) == k + 1 and after[: k + 1] != group:
                spaced.append((-1, group, "blank", None))
                break
    return spaced


def lines_without_values(table: PivotTable, refresh: PivotRefresh) -> set[int]:
    """The places, among the rows of the body, of the lines that hold no values.

    An item's own line whose totals stand elsewhere or nowhere, and a blank line: the text or the
    0 of "For empty cells show" is not for them (capture ``pivot_empty_cells``).
    """
    if -2 in table.row_fields:
        return {n for n, (i, _, _, d) in enumerate(value_rows(table, refresh))
                if i < 0 or d is None}  # fmt: skip
    depth = sum(i >= 0 for i in table.row_fields)
    return {n for n, (members, kind) in enumerate(pairs(refresh.row_lines))
            if kind == "blank" or (kind == "item" and len(members) < depth)}  # fmt: skip


def _value_lines(
    lines: Sequence[tuple[tuple[int, ...], str]],
    place: int,
    depth: int,
    count: int,
    *,
    own: Sequence[bool],
    tops: bool,
    folded: frozenset[tuple[int, ...]] = frozenset(),
) -> list[tuple[int, tuple[int, ...], str, int | None]]:
    """Lines of an axis with the values field at ``place`` among its ``depth`` fields.

    ``own``: for each level, the values field one of them, whether its items have a line of
    their own before their children's (outline and compact form), the values field's without
    values or a line of the refresh (its index -1); ``tops``: a subtotal given at the top of its
    group is its parent's line (rows); ``folded``: the collapsed items, each a line as the
    innermost items'.
    """
    ordered: list[tuple[int, tuple[int, ...], str]] = []
    waiting: list[tuple[int, tuple[int, ...], str]] = []  # subtotals moved after their groups

    def close(members: tuple[int, ...] | None) -> None:
        while waiting and (members is None or members[: len(waiting[-1][1])] != waiting[-1][1]):
            ordered.append(waiting.pop())

    for k, (members, kind) in enumerate(lines):
        close(members if kind != "grand" else None)
        after = lines[k + 1][0] if k + 1 < len(lines) else ()
        on_top = len(after) > len(members) and after[: len(members)] == members
        if members in folded:
            ordered.append((k, members, "item"))
            continue
        if (kind == "subtotal" or kind in FUNCTIONS) and on_top and tops:
            ordered.append((k, members, "parent"))  # its totals at the top of its group
            if len(members) <= place:  # outside the values field: after the group
                waiting.append((k, members, kind))
            continue
        level = len(members) - (len(members) <= place)  # among all, the values field's too
        if kind == "item" and len(members) < depth and own[level]:
            kind = "parent"
        ordered.append((k, members, kind))
    close(None)
    out: list[tuple[int, tuple[int, ...], str, int | None]] = []
    block: list[tuple[int, tuple[int, ...], str]] = []

    def flush() -> None:
        for d in range(count):
            if block and own[place]:
                out.append((-1, (*block[0][1][:place], d), "parent", d))
            for k, m, kind in block:
                out.append((k, (*m[:place], d, *m[place:]), kind, d))
        block.clear()

    for k, members, kind in ordered:
        if kind == "grand" and not depth:  # the values field alone: a line per data field
            out.extend((k, (d,), "item", d) for d in range(count))  # (capture pivot_grand_formats)
        elif kind == "grand":
            flush()
            out.extend((k, (), "grand", d) for d in range(count))
        elif members and members[0] == ALL_ITEMS:  # every item of the outer fields: once per
            flush()  # data field, its member every item too (capture pivot_options, cv_cols_*)
            out.extend((k, (*members[:place], ALL_ITEMS, *members[place:]), kind, d)
                       for d in range(count))  # fmt: skip
        elif len(members) > place:  # inside the values field
            if block and block[0][1][:place] != members[:place]:
                flush()
            block.append((k, members, kind))
        elif kind == "subtotal" or kind in FUNCTIONS:
            flush()
            out.extend((k, members, kind, d) for d in range(count))
        else:
            flush()
            if own[len(members) - 1]:  # the item on a line of its own, without values
                out.append((k, members, "parent", None))
            if len(members) == depth or members in folded:  # each data field's line: the values
                # field last, or an item collapsed before it
                hidden = (ALL_ITEMS,) * (place - len(members))
                out.extend((k, (*members, *hidden, d), "item", d) for d in range(count))
    flush()
    return out


def _value_rows_xml(
    lines: Sequence[tuple[int, tuple[int, ...], str, int | None]], tag: str = "rowItems"
) -> str:
    """``rowItems`` (or ``colItems``) for :func:`value_rows`' (:func:`value_columns`') lines."""

    def x(v: int) -> str:
        return f'<x v="{v}"/>' if v else "<x/>"

    out: list[str] = []
    previous: tuple[int, ...] = ()
    for _, members, kind, d in lines:
        more = f' i="{d}"' if d else ""
        if kind == "grand":
            out.append(f'<i t="grand"{more}><x/></i>')
            previous = ()
            continue
        r = min(_common(previous, members), len(members) - 1)
        if r == len(previous):  # after a collapsed item's own line, its hidden level too
            while r and members[r] == ALL_ITEMS:
                r += 1
        t = ' t="default"' if kind == "subtotal" else (
            f' t="{kind}"' if kind in FUNCTIONS or kind == "blank" else "")  # fmt: skip
        out.append(f"<i{t}" + (f' r="{r}"' if r else "") + more + ">"
                   + "".join(map(x, members[r:])) + "</i>")  # fmt: skip
        previous = members
    return f'<{tag} count="{len(out)}">' + "".join(out) + f"</{tag}>"


def _values_on_rows(
    table: PivotTable,
    refresh: PivotRefresh,
    date1904: bool,
    item: Any,
    cells: dict[tuple[int, int], tuple[Any, str, int, int]],
    corner: tuple[int, int],
    repeat: frozenset[str],
) -> Layout:
    """The layout of a table whose values field is on the rows (:func:`value_rows`' lines).

    As Excel lays it out (captures ``pivot_layouts``, ``pivot_shapes``, ``pivot_options``,
    ``pivot_values_rows``; ``tests/files/pivot_formats_rows``): each field in the column and at
    the indent :func:`row_levels` gives, each column headed by its first field's name (the
    values field's ``Values``), the first one by ``Row Labels`` in compact form. A subtotal of a
    field before the values field reads ``East Sum of Amount``, of one after it ``East Total``;
    the grand total ``Total Sum of Amount``; by function, ``East Count of Amount`` (the source
    field's name) and ``East Count``. ``repeat``: the fields whose labels stand on each line of
    their items, in a column no other field shares (capture ``pivot_more_layouts``).
    """
    top, left = corner
    names = [f.name for f in table.fields]
    rows = [names[i] for i in table.row_fields if i >= 0]
    place = list(table.row_fields).index(-2)
    data = table.data_fields
    tabular = tabular_form(table)
    placed = [table.fields[i] for i in (*table.row_fields, *table.column_fields) if i >= 0]
    # the fields' names as the headers and plain labels, as in layout()
    named = tabular or not (table._compact_data or any(f.compact for f in placed))
    cols = [names[i] for i in table.column_fields if i >= 0]
    source_names = [f.name for f in table.cache.fields]
    formats = {f.name: f.number_format or 0 for f in table.fields}
    levels = row_levels(table)
    span = levels[-1].column + 1
    first_column = left + span
    width = len(refresh.column_lines) if cols else 1
    heads = len(cols)
    if cols:
        _column_heads(table, refresh, date1904, item, cells, top, first_column, named)
    row_caption = table.row_header_caption or "Row Labels"
    for k, level in enumerate(levels):  # each column headed by its first field's name
        if level.indent:
            continue
        head = table.data_caption if level.field < 0 else _header(table.fields[level.field])
        if k == 0 and (table._compact_data if tabular else rows and not named):
            head = row_caption
        cells[top + heads, left + level.column] = (head, "button", 0, 0)
    if table.classic_layout and not cols:  # capture pivot_no_style, classic_layouts_rows_values_tab
        cells[top + heads, first_column] = ("Total", "plain", 0, 0)

    def label(k: int, position: int) -> tuple[Any, int]:
        if k == place:
            return data[position].name, 0
        name = names[levels[k].field]
        shown = item(name, position)
        number_format = formats[name] or _dated(shown)
        return _label(shown, date1904), number_format

    named = named or tabular_rows(table)  # its labels, the headers above by the columns' form too
    if levels[place].indent or (levels[place].outline and table._compact_data and rows):
        named = False  # a column shared with the values field: labels as compact form's
    aligned = "plain" if named else "row"  # a total's label
    shared = [level.column for level in levels]
    alone = [shared.count(level.column) == 1 for level in levels]
    row = top + heads + 1
    shown: tuple[int, ...] = ()
    for i, members, kind, d in value_rows(table, refresh):
        if kind == "grand":
            assert d is not None
            cells[row, left] = (f"Total {data[d].name}", aligned, 0, 0)
        elif kind == "blank":
            at = levels[len(members) - 1]
            if not named:
                cells[row, left + at.column] = (None, "row", at.indent, 0)
        elif kind == "subtotal" or kind in FUNCTIONS:
            assert d is not None
            k = len(members) - 1
            text = _text(refresh, names[levels[k].field], members[-1], label(k, members[-1])[0])
            if kind == "subtotal":
                word = data[d].name if k < place else "Total"
            else:
                word = function_word(kind)
                if k < place or members[0] == ALL_ITEMS:  # each data field's
                    word = f"{word} of {source_names[data[d].field]}"
            at = levels[k]
            if members[0] == ALL_ITEMS and shown[:1] != members[:1] and not named:
                # the first one beside the outer fields' empty labels
                cells.update({(row, left + c): (None, "row", 0, 0) for c in range(at.column)})
            cells[row, left + at.column] = (f"{text} {word}", aligned, at.indent, 0)
            shown = members[:k]  # the outer labels stay, the data field's name too
        else:
            for k, position in enumerate(members):
                again = levels[k].field >= 0 and names[levels[k].field] in repeat and alone[k]
                if position == ALL_ITEMS or (shown[: k + 1] == members[: k + 1] and not again):
                    continue
                value, number_format = label(k, position)
                at = levels[k]
                # the values field alone on the rows is plain (capture pivot_grand_formats), but in
                # a table whose own form is compact and outline (pivot_field_moves)
                lone = not rows and not (table._compact_data and table._outline_data)
                if named or (k == place and lone):
                    role = "label" if number_format else "plain"
                    cells[row, left + at.column] = (value, role, 0, number_format)
                else:
                    cells[row, left + at.column] = (value, "row", at.indent, number_format)
            shown = members
        for j in range(width):
            got = None if d is None else refresh.values.get((i, j, d))
            if isinstance(got, datetime.datetime):
                got = serial(got, date1904)
            cells[row, first_column + j] = (got, "value", 0, data[d or 0].number_format or 0)
        row += 1
    _page_cells(table, refresh, date1904, item, cells, top, left)
    return Layout(top, left, row - 1, first_column + width - 1, 1, 1 + heads if cols else 1,
                  span, cells, page_places(table)[1])  # fmt: skip


def _shown(items: Sequence[PivotItem], position: int) -> bool:
    """Whether the data item at ``position`` shows its details (not collapsed)."""
    data = [i for i in items if i.type == "data"]
    return not (0 <= position < len(data)) or data[position].show_details


def _lines(
    lines: Sequence[tuple[tuple[int, ...], str]],
    values_axis: int,
    *,
    rows: bool = False,
    bottom: frozenset[int] = frozenset(),
    folded: frozenset[tuple[int, ...]] = frozenset(),
) -> str:
    """``rowItems``' or ``colItems``' lines.

    ``bottom``: the levels whose rows' subtotals are lines of their own, below their groups.
    """
    out = []
    previous: tuple[int, ...] = ()
    if values_axis:
        for d in range(values_axis):
            x = f'<x v="{d}"/>' if d else "<x/>"
            out.append(f'<i i="{d}">{x}</i>' if d else f"<i>{x}</i>")
        return f'<colItems count="{len(out)}">' + "".join(out) + "</colItems>"
    for members, kind in lines:
        if kind == "grand":
            out.append('<i t="grand"><x/></i>')
            previous = ()
            continue
        if kind == "blank" or (
            kind == "subtotal"
            and (not rows or len(members) - 1 in bottom)
            and members not in folded
        ):
            r = 0  # an outer member shared with the line before (capture pivot_three_fields)
            while r < len(members) - 1 and r < len(previous) and previous[r] == members[r]:
                r += 1
            body = "".join(f'<x v="{m}"/>' if m else "<x/>" for m in members[r:])
            t = "blank" if kind == "blank" else "default"
            out.append(f'<i t="{t}" r="{r}">{body}</i>' if r else f'<i t="{t}">{body}</i>')
            previous = members
            continue
        if kind in FUNCTIONS:  # its members after those it shares, one at least (pivot_options)
            r = 0
            while r < len(members) - 1 and r < len(previous) and previous[r] == members[r]:
                r += 1
            body = "".join(f'<x v="{m}"/>' if m else "<x/>" for m in members[r:])
            out.append(f'<i t="{kind}" r="{r}">{body}</i>' if r else f'<i t="{kind}">{body}</i>')
            previous = members
            continue
        r = 0
        while r < len(members) - 1 and r < len(previous) and previous[r] == members[r]:
            r += 1
        body = "".join(f'<x v="{m}"/>' if m else "<x/>" for m in members[r:])
        out.append(f'<i r="{r}">{body}</i>' if r else f"<i>{body}</i>")
        previous = members
    return "".join(out)


def _items_xml(
    items: Sequence[PivotItem], tail: Sequence[bytes], calculated: Container[CacheValue] = ()
) -> bytes:
    """A field's ``items``; ``calculated``: its calculated items' names."""
    out = []
    for item in items:
        a = ""
        if item.caption is not None:
            a += f' n="{_esc(item.caption)}"'
        if item.hidden:
            a += ' h="1"'
        if not item.show_details:
            a += ' sd="0"'
        if item.value in calculated:
            a += ' f="1"'
        elif item.missing:
            a += ' m="1"'
        if item.index is not None:
            a += f' x="{item.index}"'
        out.append(f"<item{a}/>")
    body = "".join(out).encode() + b"".join(tail)
    return b'<items count="%d">' % (len(out) + len(tail)) + body + b"</items>"


_NEIGHBORS = (1048828, 1048829)  # baseItem: the previous item, the next


def _sort_dropped(element: bytes, table: PivotTable) -> bytes:
    """A field's sort by values dropped beside a value shown relative to a neighbor.

    Where its data field is shown relative to a previous or next item, Excel drops the sort:
    ``sortType`` and ``autoSortScope`` gone, ``rankBy="0"`` (capture ``pivot_options``, cases
    ``sort_by_*_prev``, ``sort_by_pdiff_next``).
    """
    scope = re.search(rb"<autoSortScope>.*?</autoSortScope>", element, re.S)
    if scope is None:
        return element
    by = re.search(rb'<reference field="4294967294"[^>]*><x v="(\d+)"/>', scope[0])
    data = table.data_fields
    if by is None or not int(by[1]) < len(data):
        return element
    d = data[int(by[1])]
    if d.show_data_as not in ("percent", "difference", "percentDiff") or (
        d.base_item not in _NEIGHBORS
    ):
        return element
    element = element[: scope.start()] + element[scope.end() :]
    head = re.match(rb"<pivotField\b[^>]*?(?=/?>)", element)
    assert head is not None
    start = re.sub(rb'\s+(sortType|rankBy)="[^"]*"', b"", head[0]) + b' rankBy="0"'
    return start + element[head.end() :]


def _with_items(element: bytes, items: bytes) -> bytes:
    """A pivot field without items given its first, before its other children."""
    head = re.match(rb"<pivotField\b[^>]*?(/?)>", element)
    assert head is not None
    if head[1]:
        return element[: head.end() - 2] + b">" + items + b"</pivotField>"
    return element[: head.end()] + items + element[head.end() :]


def table_xml(
    data: bytes, table: PivotTable, refresh: PivotRefresh, at: Layout, *, edits: bool = False
) -> bytes:
    """The table definition ``data`` as Excel writes it after ``refresh``.

    ``edits``: an edit, which leaves the items of a field on no axis (capture
    ``pivot_slicer_edits``, case ``remove_off``), not a refresh.
    """
    from xlio._clear import ref_of

    data = unprefixed(data)

    drawn = (at.top, at.left) != (at.bottom, at.right) or at.cells  # not: #SPILL!
    location = (f'<location ref="{ref_of((at.top, at.left, at.bottom, at.right))}" '
                f'firstHeaderRow="{at.header_row}" firstDataRow="{at.data_row}" '
                f'firstDataCol="{at.data_column}"'
                + (f' rowPageCount="{at.pages}" colPageCount="{page_places(table)[2]}"'
                   if at.pages and drawn else ""))  # fmt: skip
    data = re.sub(rb"<location\b[^>]*?(?=/?>)", lambda _: location.encode(), data, count=1)
    if not edits:
        data = re.sub(rb"<pivotTableDefinition\b[^>]*>",
                      lambda m: _of_version(m[0], b"updatedVersion"), data, count=1)  # fmt: skip
    if not drawn:
        # Excel turns off autofitting columns on update (capture pivot_spill, case corner: the
        # one built with it on)
        data = re.sub(rb'(<pivotTableDefinition\b[^>]*?)\s+useAutoFormatting="[^"]*"', rb"\1",
                      data, count=1)  # fmt: skip
    fields = list(re.finditer(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", data, re.S))
    out, cursor = b"", 0
    for f, m in zip(table.fields, fields, strict=False):
        element = _sort_dropped(m[0], table)
        if refresh.items.get(f.name) or (f.name in refresh.items and f.axis is not None):
            tail = [
                t[0]
                for t in re.finditer(rb"<item\b[^>]*?/>", element)
                if re.search(rb'\bt="', t[0])
            ]
            data_items = [i for i in refresh.items[f.name] if i.type == "data"]
            mine = {c.name for c in table.calculated_items
                    if table.cache.fields[c.field].name == f.name}  # fmt: skip
            items = _items_xml(data_items, tail, mine)
            if re.search(rb"<items\b", element):
                element = _first(rb"<items\b.*?</items>|<items\b[^>]*/>", element, items)
            else:  # a field on no axis a slicer or timeline has come to filter (pivot_slicers)
                # its subtotals' items after them
                kinds = ["default", *_SUBTOTAL_ATTRIBUTES]
                made = [f'<item t="{k}"/>'.encode() for k in kinds if k in f.subtotals]
                items = _items_xml(data_items, tail or made, mine)
                element = _with_items(element, items)
        elif not edits and f.axis is None and re.search(rb"<items\b", element):
            # a field on no axis keeps no items (capture pivot_layouts, case columns)
            element = re.sub(rb"<items\b.*?</items>|<items\b[^>]*/>", b"", element, count=1,
                             flags=re.S)  # fmt: skip
            if not re.search(rb"<\w", element[1:]):  # nothing left inside: self-closed
                element = re.sub(rb">\s*</pivotField>$", b"/>", element)
        out += data[cursor : m.start()] + element
        cursor = m.end()
    data = out + data[cursor:]
    rows = pairs(refresh.row_lines)
    bottom = frozenset(
        k for k, i in enumerate(i for i in table.row_fields if i >= 0)
        if not table.fields[i].subtotal_top or not table.fields[i].outline
    )  # fmt: skip
    placed = [table.fields[i].name for i in table.row_fields if i >= 0]
    folded = frozenset(
        m
        for m, k in rows
        if k == "subtotal"
        and 0 < len(m) <= len(placed)
        and not _shown(refresh.items.get(placed[len(m) - 1], ()), m[-1])
    )  # collapsed items' lines: data lines in every form (capture pivot_collapsed_formats)
    body = _lines(rows, 0, rows=True, bottom=bottom, folded=folded)
    row_items = f'<rowItems count="{len(rows)}">{body}</rowItems>'
    for page, position in zip(table.page_fields, chosen_items(table, refresh), strict=True):
        if position != page.item:  # the chosen item moved on, or all of them
            given = b"" if position is None else b' item="%d"' % position
            data = re.sub(
                rb'<pageField\b[^>]*?\bfld="%d"[^>]*>' % page.field,
                lambda m, given=given: re.sub(  # type: ignore[misc]
                    rb'(\bfld="\d+")', rb"\1" + given, re.sub(rb'\s+item="\d+"', b"", m[0])
                ),
                data, count=1,
            )  # fmt: skip
    if -2 in table.row_fields:
        row_items = _value_rows_xml(value_rows(table, refresh))
    elif not [i for i in table.row_fields if i >= 0]:  # one plain line (capture pivot_layouts)
        row_items = '<rowItems count="1"><i/></rowItems>'
    bare = not (table.row_fields or table.column_fields or table.data_fields)
    data = _with_lines(data, b"rowItems", b"" if bare else row_items.encode(), bool(drawn))
    values_axis = len(table.data_fields) if -2 in table.column_fields else 0
    if values_axis and len(table.column_fields) > 1:  # the values field among the columns
        col_items = _value_rows_xml(value_columns(table, refresh), "colItems")
    elif values_axis:
        col_items = _lines(pairs(refresh.column_lines), values_axis)
    elif table.column_fields:
        lines = pairs(refresh.column_lines)
        col_items = f'<colItems count="{len(lines)}">{_lines(lines, 0)}</colItems>'
    else:
        col_items = '<colItems count="1"><i/></colItems>'
    return _with_lines(data, b"colItems", b"" if bare else col_items.encode(), bool(drawn))


_BEFORE_LINES = {b"rowItems": rb"<(?:pivotFields|rowFields)\b",
                 b"colItems": rb"<(?:pivotFields|rowFields|rowItems|colFields)\b"}  # fmt: skip


def _with_lines(data: bytes, tag: bytes, made: bytes, adds: bool) -> bytes:
    """The definition with its row or column lines written anew, in their place.

    A table with nothing on it but page fields has none (capture ``pivot_bare``), nor one a library
    wrote without laying it out: they come with its first field (``adds``), and go with its last.
    """
    held = rb"<%s\b[^>]*/>|<%s\b.*?</%s>" % (tag, tag, tag)
    if re.search(held, data, re.S) is not None:
        return re.sub(held, lambda _: made, data, count=1, flags=re.S)
    if not made or not adds:
        return data
    end = 0
    for m in re.finditer(_BEFORE_LINES[tag] + rb"[^>]*>", data):
        name = re.match(rb"<(\w+)", m[0])
        assert name is not None
        end = m.end() if m[0].endswith(b"/>") else data.index(b"</%s>" % name[1], m.end()) + (
            len(name[1]) + 3)  # fmt: skip
    if not end:
        raise ValueError("the pivot table definition is not as Excel writes it")
    return data[:end] + made + data[end:]


# A new table ----------------------------------------------------------------------------------

_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_XR = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
_HEAD = f'xmlns="{_MAIN}" xmlns:r="{_RELS}" xmlns:mc="{_MC}" mc:Ignorable="xr" xmlns:xr="{_XR}"'
_TABLE_HEAD = f'xmlns="{_MAIN}" xmlns:mc="{_MC}" mc:Ignorable="xr" xmlns:xr="{_XR}"'
CACHE_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"
RECORDS_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"
TABLE_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"
# The extensions the Insert > PivotTable dialog writes (capture pivot_create, case dialog).
_AUTO_REFRESH = (
    '<ext uri="{DA1E1B2C-A1EE-400B-A0BD-712935E3C959}" '
    'xmlns:xlpar="http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh">'
    "<xlpar:autoRefresh>1</xlpar:autoRefresh></ext>"
)
_CLEAN = "{F4336242-56EE-4DD3-A5F7-E900642BF6E9}"
_CLEAN_MARK = (
    f'<ext uri="{_CLEAN}" '
    'xmlns:xlpdsc="http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean">'
    "<xlpdsc:dataSourceClean>1</xlpdsc:dataSourceClean></ext>"
)
_CACHE_EXTENSIONS = (
    '<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    "<x14:pivotCacheDefinition/></ext>"
    '<ext uri="{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}" '
    'xmlns:xxpvi="http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo">'
    "<xxpvi:cacheVersionInfo><xxpvi:lastRefreshFeature>Autorefresh</xxpvi:lastRefreshFeature>"
    f"</xxpvi:cacheVersionInfo></ext>{_AUTO_REFRESH}"
    f"{_CLEAN_MARK}</extLst>"
)
_VALUES_ROW_HIDDEN = (
    '<ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    '<x14:pivotTableDefinition hideValuesRow="1" '
    'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/></ext>'
)
_TABLE_EXTENSIONS = (
    f"<extLst>{_VALUES_ROW_HIDDEN}"
    '<ext uri="{747A6164-185A-40DC-8AA5-F01512510D54}" '
    'xmlns:xpdl="http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout">'
    "<xpdl:pivotTableDefinition16/></ext></extLst>"
)
RECORDS_PLACEHOLDER = "rId0"


def _extended(data: bytes, root: bytes, uri: str, made: str, before: Sequence[str] = ()) -> bytes:
    """A part with its root's extension ``uri`` written as ``made``, gone where that is empty.

    A new one goes before the first of the extensions ``before``, else last.
    """
    data = re.sub(rb"<extLst\s*/>", b"", data)
    end = data.rindex(b"</" + root + b">")
    lists = [m for m in re.finditer(rb"<extLst\b[^>]*>(.*?)</extLst>", data, re.S)
             if not data[m.end() : end].strip()]  # fmt: skip
    if not lists:
        new = f"<extLst>{made}</extLst>".encode() if made else b""
        return data[:end] + new + data[end:]
    whole = lists[-1]
    pattern = rb'<ext\b[^>]*\buri="%s"[^>]*?(?:/>|>.*?</ext>)'
    held = re.search(pattern % re.escape(uri).encode(), whole[1], re.S)
    if held is not None:
        body = whole[1][: held.start()] + made.encode() + whole[1][held.end() :]
    else:
        later = [m.start() for u in before
                 if (m := re.search(pattern % re.escape(u).encode(), whole[1], re.S))]  # fmt: skip
        at = min(later, default=len(whole[1]))
        body = whole[1][:at] + made.encode() + whole[1][at:]
    new = b"<extLst>" + body + b"</extLst>" if body.strip() else b""
    return data[: whole.start()] + new + data[whole.end() :]


def with_auto_refresh(data: bytes, on: bool) -> bytes:
    """The cache definition with Auto Refresh on or off: off, Excel writes no extension for it."""
    return _extended(data, b"pivotCacheDefinition", "{DA1E1B2C-A1EE-400B-A0BD-712935E3C959}",
                     _AUTO_REFRESH if on else "",
                     (_CLEAN,))  # fmt: skip


def marked_clean(data: bytes) -> bool:
    """Whether the cache says its source is as it was at the last refresh."""
    return re.search(rb"<(?:\w+:)?dataSourceClean>\s*(?:1|true)\s*<", data) is not None


def with_clean_mark(data: bytes, clean: bool) -> bytes:
    """The cache definition with the mark ``dataSourceClean``, or without its extension.

    Excel takes it off as a source cell changes and puts it back at a refresh, on both platforms.
    """
    return _extended(data, b"pivotCacheDefinition", _CLEAN, _CLEAN_MARK if clean else "")


_TABLE_EXT_ORDER = ("fillDownLabelsDefault", "altText", "altTextSummary", "hideValuesRow")


def with_table_extension(data: bytes, changes: Mapping[str, str | None]) -> bytes:
    """The table definition with attributes of its ``x14`` extension set, or gone (``None``).

    An extension left saying nothing goes.
    """
    uri = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}"
    held = re.search(
        rb'<ext\b[^>]*\buri="%s"[^>]*>(.*?)</ext>' % re.escape(uri).encode(), data, re.S
    )
    inner = None if held is None else re.search(rb"<(\w+:)?pivotTableDefinition\b[^>]*>", held[1])
    wanted = [(k, changes[k]) for k in reversed(_TABLE_EXT_ORDER) if k in changes]
    head = b"<x14:pivotTableDefinition/>" if inner is None else inner[0]
    for name, value in wanted:
        head = re.sub(rb'\s%s="[^"]*"' % name.encode(), b"", head)
        if value is not None:
            start = re.match(rb"<[\w:]+", head)
            assert start is not None
            head = head[: start.end()] + f' {name}="{_esc(value)}"'.encode() + head[start.end() :]
    if held is not None and inner is not None:
        bare = re.sub(rb'\sxmlns:\w+="[^"]*"', b"", head)
        if re.search(rb"\s\w+=", bare) or not head.endswith(b"/>"):  # it says something
            at = held.start(1)
            return data[: at + inner.start()] + head + data[at + inner.end() :]
        made = ""
    else:
        said = re.sub(rb"/>$", b"", head)[len(b"<x14:pivotTableDefinition") :].decode()
        made = _VALUES_ROW_HIDDEN.replace(' hideValuesRow="1"', said) if said else ""
    return _extended(data, b"pivotTableDefinition", uri, made,
                     ("{747A6164-185A-40DC-8AA5-F01512510D54}",))  # fmt: skip


def with_values_row(data: bytes, shown: bool) -> bytes:
    """The table definition showing its Values row or not: shown, Excel writes nothing for it."""
    return with_table_extension(data, {"hideValuesRow": None if shown else "1"})


def new_cache_xml(
    source: str,
    names: Sequence[str],
    formats: Sequence[int],
    uid: str,
    groups: Mapping[str, FieldGroup] | None = None,
    calculated: Mapping[str, str] | None = None,
) -> bytes:
    """A new cache definition before its refresh, as the Insert > PivotTable dialog writes one.

    Its relationship to the records is :data:`RECORDS_PLACEHOLDER`, for the caller to replace.
    ``source``: the attributes of its ``worksheetSource``.
    ``groups``: the grouped fields by name, those grouping adds (not among ``names``) after the
    source's, as Excel writes them (``tests/files/pivot_group``): an added field without records
    (``databaseField="0"``) and its base; a source field grouped itself, its base; a source field
    other fields group, the last of them as its parent (``par``). Their ranges and items are the
    refresh's. ``calculated``: each calculated field's formula by name, after the others, without
    records (``databaseField="0"``).
    """
    groups = groups or {}
    added = [n for n in groups if n not in names]
    every = [*names, *added]
    parents = {groups[n].base: every.index(n) for n in added if groups[n].base is not None}
    out = []
    for k, n in enumerate(every):
        head = f'<cacheField name="{_esc(n)}" numFmtId="{formats[k] if k < len(names) else 0}"'
        group = groups.get(n)
        if k >= len(names):
            out.append(f'{head} databaseField="0"><fieldGroup base="{group.base}"/>'
                       "</cacheField>" if group is not None and group.base is not None else
                       f'{head} databaseField="0"><fieldGroup/></cacheField>')  # fmt: skip
        elif group is not None:
            out.append(f'{head}><sharedItems/><fieldGroup base="{k}"/></cacheField>')
        elif k in parents:
            out.append(f'{head}><sharedItems/><fieldGroup par="{parents[k]}"/></cacheField>')
        else:
            out.append(f"{head}><sharedItems/></cacheField>")
    for n, formula in (calculated or {}).items():  # after the others (tests/files/pivot_calc)
        out.append(
            f'<cacheField name="{_esc(n)}" numFmtId="0" formula="{_esc(formula)}" '
            'databaseField="0"/>'
        )
        every.append(n)
    fields = "".join(out)
    names = every
    return (
        f'{_DECLARATION}<pivotCacheDefinition {_HEAD} r:id="{RECORDS_PLACEHOLDER}" '
        'refreshedBy="" refreshedDate="0" createdVersion="8" refreshedVersion="8" '
        f'minRefreshableVersion="3" recordCount="0" xr:uid="{uid}">'
        f'<cacheSource type="worksheet"><worksheetSource {source}/>'
        f'</cacheSource><cacheFields count="{len(names)}">{fields}</cacheFields>'
        f"{_CACHE_EXTENSIONS}</pivotCacheDefinition>"
    ).encode()


def new_records_xml() -> bytes:
    """A new, empty records part."""
    return f'{_DECLARATION}<pivotCacheRecords {_HEAD} count="0"/>'.encode()


def data_field_names(
    values: Sequence[tuple[str, BuildFunction]],
    source: Mapping[str, Sequence[CacheValue]],
) -> list[str]:
    """The names Excel gives new data fields, added in order (``Sum of Amount``).

    A field is added summarized by its default function, ``Sum`` for a field of numbers and
    dates only, else ``Count``, named for it with a number when the name is taken
    (``Sum of Amount2``); a function then set changes the name's first word only (captures
    ``pivot_refresh``, case ``agg``, ``pivot_combos`` and ``pivot_functions``: ``Max of Amount``
    then ``Min of Amount``, the first's default name freed by its renaming).
    """
    out: list[str] = []
    for field_name, function in values:
        numbers = all(
            isinstance(v, (int, float, datetime.datetime)) and not isinstance(v, bool)
            for v in source[field_name]
        )
        name = f"{'Sum' if numbers else 'Count'} of {field_name}"
        taken = {n.casefold() for n in out}
        k = 1
        while (name if k == 1 else f"{name}{k}").casefold() in taken:
            k += 1
        tail = f" of {field_name}" + ("" if k == 1 else str(k))
        out.append(_WORDS[function] + tail)
    return out


_DIALOG_STYLE = PivotStyleInfo("PivotStyleLight16", True, True, False, False, True)


@dataclass(frozen=True)
class TableBuild:
    """A new table's definition, every setting resolved (``add_pivot_table``'s)."""

    fields: Sequence[PivotField]
    """Every pivot field, in the source's order, its settings resolved (none ``None``)."""
    rows: Sequence[int]
    """The row fields (``-2``: the values field)."""
    columns: Sequence[int]
    """The column fields (``-2``: the values field)."""
    pages: Sequence[tuple[int, int | None]]
    """The page fields and each one's chosen item (a position), or ``None``."""
    data: Sequence[DataField]
    """The data fields, named."""
    itemized: frozenset[int] = frozenset()
    """The fields whose items the refresh gives: those on an axis and the grouped ones."""
    multiple: frozenset[int] = frozenset()
    """The page fields with several items chosen (``multipleItemSelectionAllowed``)."""
    data_on_rows: bool = False
    data_position: int | None = None
    row_grand_totals: bool = True
    column_grand_totals: bool = True
    empty_text: str | None = None
    show_empty: bool = True
    error_text: str | None = None
    merge: bool = False
    calculated: frozenset[int] = frozenset()
    """The calculated fields (a formula's, on no axis)."""
    form: str = "compact"
    """``compact``, ``outline`` or ``tabular``."""
    style: PivotStyleInfo = _DIALOG_STYLE


_SUBTOTAL_ATTRIBUTES = ("sum", "countA", "avg", "max", "min", "product", "count", "stdDev",
                        "stdDevP", "var", "varP")  # fmt: skip
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_SHOWN_AS_X14 = ("percentOfParentRow", "percentOfParentCol", "percentOfParent",
                 "percentOfRunningTotal", "rankAscending", "rankDescending")  # fmt: skip
_AXIS_OF = {"axisRow", "axisCol", "axisPage"}


def style_xml(style: PivotStyleInfo) -> str:
    """A table's style and its five boxes, as Excel writes them."""
    flags = (("showRowHeaders", style.show_row_headers),
             ("showColHeaders", style.show_column_headers),
             ("showRowStripes", style.show_row_stripes),
             ("showColStripes", style.show_column_stripes),
             ("showLastColumn", style.show_last_column))  # fmt: skip
    name = "" if style.name is None else f' name="{_esc(style.name)}"'
    return f"<pivotTableStyleInfo{name}" + "".join(f' {n}="{int(v)}"' for n, v in flags) + "/>"


def _new_field_xml(k: int, f: PivotField, build: TableBuild) -> str:
    """A pivot field's element as Excel writes it on a build.

    Its attributes in the schema's order (captures ``pivot_tabular``, ``pivot_totals``,
    ``pivot_options``, ``pivot_shapes``, ``pivot_layout_options``).
    """
    a = ""
    if f.caption is not None:
        a += f' name="{_esc(f.caption)}"'
    if f.axis is not None:
        a += f' axis="{f.axis}"'
    if f.data_field:
        a += ' dataField="1"'
    if not f.compact:
        a += ' compact="0"'
    if f.number_format:
        a += f' numFmtId="{f.number_format}"'
    if not f.outline:
        a += ' outline="0"'
    if not f.subtotal_top:
        a += ' subtotalTop="0"'
    calculated = k in build.calculated  # no axis for it (tests/files/pivot_calc)
    if calculated:
        a += ' dragToRow="0" dragToCol="0"'
    if k in build.multiple:
        a += ' multipleItemSelectionAllowed="1"'
    if calculated:
        a += ' dragToPage="0"'
    if not f.show_all:
        a += ' showAll="0"'
    if f.blank_line:
        a += ' insertBlankRow="1"'
    if f.page_break:
        a += ' insertPageBreak="1"'
    if f.include_new_items:
        a += ' includeNewItemsInFilter="1"'
    if f.sort_type != "manual":
        a += f' sortType="{f.sort_type}"'
    functions = [s for s in _SUBTOTAL_ATTRIBUTES if s in f.subtotals]
    if not f.subtotals or calculated:
        a += ' defaultSubtotal="0"'
    a += "".join(f' {s}Subtotal="1"' for s in functions)
    body = ""
    if f.axis in _AXIS_OF or k in build.itemized:  # the refresh's items, then the subtotals
        tail = ['<item t="default"/>'] if "default" in f.subtotals else []
        tail += [f'<item t="{s}"/>' for s in functions]
        body += (
            f'<items count="{len(tail)}">{"".join(tail)}</items>'
            if tail
            else ('<items count="0"></items>')
        )
    if f.sort_by is not None:
        refs = [(4294967294, f.sort_by.data_field), *f.sort_by.line]
        body += ('<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0">'
                 f'<references count="{len(refs)}">'
                 + "".join(f'<reference field="{r}" count="1" selected="0"><x v="{x}"/>'
                           "</reference>" for r, x in refs)
                 + "</references></pivotArea></autoSortScope>")  # fmt: skip
    if f.repeat_labels:
        body += (
            '<extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}" '
            f'xmlns:x14="{_X14}"><x14:pivotField fillDownLabels="1"/></ext></extLst>'
        )
    return f"<pivotField{a}>{body}</pivotField>" if body else f"<pivotField{a}/>"


def _new_data_field_xml(d: DataField) -> str:
    a = f'<dataField name="{_esc(d.name)}" fld="{d.field}"'
    if d.function != "sum":
        a += f' subtotal="{d.function}"'
    if d.show_data_as not in ("normal", *_SHOWN_AS_X14):
        a += f' showDataAs="{d.show_data_as}"'
    a += f' baseField="{max(d.base_field, 0)}"'
    a += f' baseItem="{0 if d.base_item == 1048832 else d.base_item}"'
    if d.number_format:
        a += f' numFmtId="{d.number_format}"'
    if d.show_data_as in _SHOWN_AS_X14:
        return (a + '><extLst><ext uri="{E15A36E0-9728-4e99-A89B-3F7291B0FE68}" '
                f'xmlns:x14="{_X14}"><x14:dataField pivotShowAs="{d.show_data_as}"/></ext>'
                "</extLst></dataField>")  # fmt: skip
    return a + "/>"


def new_table_xml(name: str, top_left: str, build: TableBuild, uid: str) -> bytes:
    """A new table definition before its refresh, as Excel writes one it builds.

    Its ``cacheId`` is 0, for the caller to replace; its items and lines are the refresh's.
    ``top_left``: its location's reference (an empty table's, the dialog's 18 rows of 3
    columns).
    """
    head = f'{_DECLARATION}<pivotTableDefinition {_TABLE_HEAD} xr:uid="{uid}" name="{_esc(name)}" '
    head += 'cacheId="0"'
    if build.data_on_rows:
        head += ' dataOnRows="1"'
    if build.data_position is not None:
        head += f' dataPosition="{build.data_position}"'
    head += (' applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" '
             'applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" '
             'dataCaption="Values"')  # fmt: skip
    if build.error_text is not None:
        if build.error_text:
            head += f' errorCaption="{_esc(build.error_text)}"'
        head += ' showError="1"'
    if build.empty_text:
        head += f' missingCaption="{_esc(build.empty_text)}"'
    if not build.show_empty:  # "For empty cells show" unchecked (capture pivot_layout_options)
        head += ' showMissing="0"'
    head += ' updatedVersion="8" minRefreshableVersion="3" useAutoFormatting="1"'
    if not build.row_grand_totals:
        head += ' rowGrandTotals="0"'
    if not build.column_grand_totals:
        head += ' colGrandTotals="0"'
    head += ' itemPrintTitles="1"'
    if build.merge:
        head += ' mergeItem="1"'
    head += ' createdVersion="8" indent="0"'
    if build.form == "tabular":
        head += ' compact="0" compactData="0"'
    elif build.form == "outline":  # capture pivot_outline
        head += ' compact="0" outline="1" outlineData="1" compactData="0"'
    head += ' multipleFieldFilters="0">'
    fields = [_new_field_xml(k, f, build) for k, f in enumerate(build.fields)]
    empty = not build.rows and not build.columns and not build.data
    out = [
        head,
        f'<location ref="{top_left}" firstHeaderRow="1" firstDataRow="1" '
        f'firstDataCol="{0 if empty else 1}"/>',
        f'<pivotFields count="{len(fields)}">{"".join(fields)}</pivotFields>',
    ]
    if build.rows:
        out.append(f'<rowFields count="{len(build.rows)}">'
                   + "".join(f'<field x="{r}"/>' for r in build.rows) + "</rowFields>")  # fmt: skip
    if not empty:  # an empty table has no lines (capture pivot_shapes, case empty_none)
        out.append('<rowItems count="0"/>')
    if build.columns:
        body = "".join(f'<field x="{c}"/>' for c in build.columns)
        out.append(f'<colFields count="{len(build.columns)}">{body}</colFields>')
    if not empty:
        out.append('<colItems count="1"><i/></colItems>')
    if build.pages:
        out.append(f'<pageFields count="{len(build.pages)}">'
                   + "".join(f'<pageField fld="{k}"' + ("" if i is None else f' item="{i}"')
                             + ' hier="-1"/>' for k, i in build.pages)
                   + "</pageFields>")  # fmt: skip
    if build.data:
        body = "".join(_new_data_field_xml(d) for d in build.data)
        out.append(f'<dataFields count="{len(build.data)}">{body}</dataFields>')
    out.append(style_xml(build.style))
    out.append(f"{_TABLE_EXTENSIONS}</pivotTableDefinition>")
    return "".join(out).encode()
