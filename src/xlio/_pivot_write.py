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
  ``maxDate``: the latest date, a day later when it is a whole day). The rest is kept, ``extLst``
  included.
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

import datetime
import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field, replace
from typing import Any, Literal

from xlio._errors import ErrorCode
from xlio._pivot import (
    CacheValue,
    FieldGroup,
    GroupRange,
    PivotItem,
    PivotLine,
    PivotTable,
)
from xlio._write import number_text

__all__ = [
    "Layout",
    "LineKind",
    "PivotRefresh",
    "cache_xml",
    "frame_border",
    "layout",
    "new_cache_xml",
    "new_records_xml",
    "new_table_xml",
    "records_xml",
    "table_xml",
    "tabular_form",
]

LineKind = Literal["item", "subtotal", "grand"]
BuildFunction = Literal["sum", "count", "average", "max", "min"]
_WORDS = {"sum": "Sum", "count": "Count", "average": "Average", "max": "Max", "min": "Min"}


@dataclass(frozen=True)
class PivotRefresh:
    """What a refresh of a pivot table gives, for :meth:`xlio.edit.Sheet.refresh_pivot`.

    It takes ``xlrecalc.pivot.compute``'s result field for field (errors as
    :class:`xlio.ErrorCode`, items as :class:`xlio.PivotItem`), with the source it read.

    Attributes:
        source: Every cache field's column of the source range by the field's name, top to
            bottom: a ``datetime`` for a cell its number format shows as a date, ``None`` for a
            blank.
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
            axis or grouped.
        item_texts: Each axis field's items by name, in the order of ``items``, as the pivot
            shows them (the field's number format, or ``m/d/yyyy`` for a date in a field
            without one; the workbook's regional settings), computed by the caller (through
            xlformat). Needed where Excel writes an item as text: a subtotal's label of a field
            holding dates or numbers (``31-Dec-23 Total``, ``2023 Max``); refused, naming the
            field, when missing there.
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
    item is collapsed; with the values on the rows, never.

    Raises:
        ValueError: A blank line, or a line of the values field's.
    """
    names = [f.name for f in table.fields]
    rows = [i for i in table.row_fields if i >= 0]
    tabular = tabular_form(table)
    values = -2 in table.row_fields  # its parents' totals after their groups (pivot_shapes)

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
                if len(functions) == 1 and field.subtotal_top and not tabular:
                    kind = "default"  # one function at the top: the automatic one's place
            if kind == "data" and on_rows and 0 < len(members) < len(rows) and not values:
                field = table.fields[rows[len(members) - 1]]
                items = [i for i in refresh.items.get(names[rows[len(members) - 1]], ())
                         if i.type == "data"]  # fmt: skip
                k = members[-1]
                folded = 0 <= k < len(items) and not items[k].show_details
                functions = set(field.subtotals) - {"default"}
                on = bool(field.subtotals) and field.subtotal_top and not tabular
                if folded or (on and len(functions) <= 1):
                    kind = "default"
            out.append(PivotLine(kind, 0, members))
        return out

    return replace(refresh, row_lines=resolve(refresh.row_lines, True),
                   column_lines=resolve(refresh.column_lines, False))  # fmt: skip


def whole_lines(lines: Sequence[PivotLine]) -> list[PivotLine]:
    """``lines`` with their members whole (``repeat`` resolved)."""
    out: list[PivotLine] = []
    previous: tuple[int, ...] = ()
    for line in lines:
        previous = previous[: line.repeat] + tuple(line.members)
        out.append(PivotLine(line.type, 0, previous, line.data_field))
    return out


def pairs(lines: Sequence[PivotLine]) -> list[tuple[tuple[int, ...], str]]:
    """Normal lines (:func:`normal_lines`) as (members, kind).

    The kind: ``item``, ``subtotal`` (the automatic one), ``grand``, or the subtotal function's
    line type (``sum``, ...).
    """
    kinds = {"data": "item", "default": "subtotal", "grand": "grand"}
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
    """A date as Excel's serial number (1900: before March 1900 one less, 1900 a leap year)."""
    if date1904:
        base = datetime.datetime(1904, 1, 1)
    elif value < datetime.datetime(1900, 3, 1):
        base = datetime.datetime(1899, 12, 31)
    else:
        base = datetime.datetime(1899, 12, 30)
    return (value - base) / datetime.timedelta(days=1)


def flags(values: Sequence[CacheValue], *, count: int | None) -> str:
    """A field's ``sharedItems`` attributes for ``values``, as Excel writes them."""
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
    if "date" in kinds and not (typed - {"date"}):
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
        latest = max(dates)
        whole = latest == datetime.datetime(latest.year, latest.month, latest.day)
        last = latest + datetime.timedelta(days=1) if whole else latest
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


def _first(pattern: bytes, data: bytes, new: bytes) -> bytes:
    """``data`` with the first match of ``pattern`` replaced by ``new`` (taken as is)."""
    m = re.search(pattern, data, re.S)
    return data if m is None else data[: m.start()] + new + data[m.end() :]


_MAIN_NS = b"http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def unprefixed(data: bytes) -> bytes:
    """A part written with a prefix on the main namespace's elements, as Excel writes it.

    Other programs write ``<x:pivotCacheDefinition xmlns:x="...">``; Excel writes the parts it
    saves without one, the namespace the default. Unchanged when the root has no prefix, its
    prefix is not the main namespace's, or the root already declares a default namespace.
    """
    root = re.match(rb"\s*(?:<\?xml\b[^>]*\?>)?\s*<([\w.-]+):[\w.-]+\b[^>]*>", data)
    if root is None:
        return data
    prefix = re.escape(root[1])
    declared = re.compile(rb"\sxmlns:" + prefix + b'="' + re.escape(_MAIN_NS) + b'"')
    if not declared.search(root[0]) or re.search(rb'\sxmlns="', root[0]):
        return data
    head = declared.sub(b' xmlns="' + _MAIN_NS + b'"', root[0], count=1)
    data = head + data[root.end() :]
    return re.sub(rb"<(/?)" + prefix + rb":", rb"<\1", data)


def cache_xml(
    data: bytes,
    refresh: PivotRefresh,
    names: Sequence[str],
    records: int,
    now: datetime.datetime,
) -> bytes:
    """The cache definition ``data`` as Excel writes it after ``refresh``."""
    data = unprefixed(data)
    root = re.search(rb"<pivotCacheDefinition\b[^>]*>", data)
    if root is None:
        raise ValueError("the pivot cache definition is not as Excel writes it")
    head = root[0]
    if refresh.refreshed_by is None:  # an attribute the schema leaves optional
        head = re.sub(rb'\s+refreshedBy="[^"]*"', b"", head, count=1)
    else:
        head = _set_attr(head, b"refreshedBy", refresh.refreshed_by)
    head = _set_attr(head, b"refreshedDate", repr(serial(now)))
    head = _set_attr(head, b"recordCount", str(records))
    data = data[: root.start()] + head + data[root.end() :]
    fields = list(_FIELD.finditer(data))
    if len(fields) != len(names):
        raise ValueError("the cache's fields are not the definition's")
    out, at = b"", 0
    for name, m in zip(names, fields, strict=True):
        element = m[0]
        number_format = refresh.number_formats.get(name)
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
            body = "".join(item_xml(v, "" if identity(v) in present else ' u="1"') for v in shared)
            items = f"<sharedItems{flags(values, count=len(shared))}>{body}</sharedItems>"
        element = _first(rb"<sharedItems\b[^>]*?(?:/>|>.*?</sharedItems>)", element,
                         items.encode())  # fmt: skip
        out += data[at : m.start()] + element
        at = m.end()
    return out + data[at:]


def _when(value: float | datetime.datetime | None) -> str:
    return _iso(value) if isinstance(value, datetime.datetime) else number_text(float(value or 0))


def _range_xml(span: GroupRange) -> str:
    """A ``rangePr`` as Excel writes it."""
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


def _dated(item: PivotItem | None) -> bool:
    return item is not None and item.caption is None and isinstance(item.value, datetime.datetime)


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
        if page.item is None:
            out.append(None)
            continue
        n = len(items)
        order = [(page.item + k) % n for k in range(n)] if n else []
        out.append(next((j for j in order if not items[j].missing), page.item))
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


def tabular_form(table: PivotTable) -> bool:
    """Whether the table is in tabular form: no field on its axes compact or in outline form.

    The table's own ``compact`` and ``outline`` only seed new fields; without fields on its
    axes, the table's own flag decides.
    """
    placed = [table.fields[i] for i in (*table.row_fields, *table.column_fields) if i >= 0]
    if not placed:
        return not table.compact
    return not any(f.compact or f.outline for f in placed)


def layout(table: PivotTable, refresh: PivotRefresh, date1904: bool) -> Layout:
    """The compact layout's cells for ``refresh`` of ``table`` at its location's top left.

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
    cols = [names[i] for i in table.column_fields if i >= 0]
    data = table.data_fields
    formats = {f.name: f.number_format or 0 for f in table.fields}
    source_names = [f.name for f in table.cache.fields]
    below = {f.name for f in table.fields if not f.subtotal_top}
    grand = table.grand_total_caption or "Grand Total"
    row_caption = table.row_header_caption or "Row Labels"
    cells: dict[tuple[int, int], tuple[Any, str, int, int]] = {}

    def item(field_name: str, position: int) -> PivotItem | None:
        items = [i for i in refresh.items[field_name] if i.type == "data"]
        return items[position] if 0 <= position < len(items) else None

    if -2 in table.row_fields:
        return _values_on_rows(table, refresh, date1904, item, cells, (top, left))
    if not rows and not cols:  # capture pivot_shapes, cases empty_*
        return _no_fields(table, refresh, date1904, cells, (top, left, box[2], box[3]))
    # with two or more data fields, each column line spans one column per data field, their
    # names in a row of their own (capture pivot_combos)
    per = len(data) if cols and len(data) > 1 else 1
    # tabular form: each row field in a column of its own, the fields' names as the headers,
    # labels plain and subtotals below their groups (capture pivot_tabular)
    tabular = tabular_form(table)
    first = bool(cols) and table.column_fields[0] == -2  # the values field before its column
    if tabular and per > 1 and not first and len(cols) > 1:
        raise ValueError("a pivot table in tabular form with data fields beside two or more "
                         "column fields")  # fmt: skip
    span = max(len(rows), 1) if tabular else 1  # the columns of row labels
    first_column = left + span
    col_lines = pairs(refresh.column_lines)
    slots = [(j // per, j % per) for j in range(len(col_lines) * per)] if cols else []
    if first:  # each data field a block of the column items, its grand total after them all
        items = [j for j, (_, kind) in enumerate(col_lines) if kind != "grand"]
        totals = [j for j, (_, kind) in enumerate(col_lines) if kind == "grand"]
        slots = [(j, d) for d in range(len(data)) for j in items]
        slots += [(j, d) for d in range(len(data)) for j in totals]
        if tabular:  # the Values button and the column field's (capture pivot_values_first)
            cells[top, first_column] = (table.data_caption, "button", 0, 0)
            cells[top, first_column + 1] = (cols[0], "button", 0, 0)
        else:
            cells[top, first_column] = ("Column Labels", "button", 0, 0)
        for k, (j, d) in enumerate(slots):
            members, kind = col_lines[j]
            if kind == "grand":
                cells[top + 1, first_column + k] = (f"Total {data[d].name}", "plain", 0, 0)
                continue
            if j == items[0]:
                cells[top + 1, first_column + k] = (data[d].name, "plain", 0, 0)
            label = _label(item(cols[0], members[0]), date1904)
            cells[top + 2, first_column + k] = (label, "plain", 0, 0)
        heads = 2
        if tabular:
            for k, name in enumerate(rows):
                head = row_caption if k == 0 and table.compact else name
                cells[top + heads, left + k] = (head, "button", 0, 0)
        elif rows:
            cells[top + heads, left] = (row_caption, "button", 0, 0)
        first_row = top + 1 + heads
        width = len(slots)
        header_row, data_row = 1, 1 + heads
    elif cols:
        if per == 1 and rows:  # without row fields the name is beside the values
            cells[top, left] = (data[0].name, "button", 0, 0)
        if tabular:
            for k, name in enumerate(cols):
                # the table's own compact flag on: each axis's first header is its caption
                # (tests/files/pivot_formats, base_tab)
                head = "Column Labels" if k == 0 and table.compact else name
                cells[top, first_column + k] = (head, "button", 0, 0)
            if per > 1:  # the Values button after them (capture pivot_tabular_functions)
                cells[top, first_column + len(cols)] = (table.data_caption, "button", 0, 0)
        else:
            cells[top, left + 1] = ("Column Labels", "button", 0, 0)
        heads = len(cols) + (1 if per > 1 else 0)
        if tabular:
            for k, name in enumerate(rows):
                head = row_caption if k == 0 and table.compact else name
                cells[top + heads, left + k] = (head, "button", 0, 0)
        else:
            if rows:
                cells[top + heads, left] = (row_caption, "button", 0, 0)
        previous: tuple[int, ...] = ()
        for j, (members, kind) in enumerate(pairs(refresh.column_lines)):
            column = first_column + j * per
            if kind == "grand":
                for d in range(per):
                    text = grand if per == 1 else f"Total {data[d].name}"
                    cells[top + 1, column + d] = (text, "plain", 0, 0)
            elif kind == "subtotal" or kind in FUNCTIONS:  # "2023 Max" (pivot_options)
                level = len(members) - 1
                label = _label(item(cols[level], members[-1]), date1904)
                text = _text(refresh, cols[level], members[-1], label)
                word = "Total" if kind == "subtotal" else function_word(kind)
                if per == 1:
                    cells[top + 1 + level, column] = (f"{text} {word}", "plain", 0, 0)
                for d in range(per if per > 1 else 0):  # each data field's: "East Sum of
                    head = data[d].name if kind == "subtotal" else (  # Amount" (pivot_options)
                        f"{word} of {source_names[data[d].field]}")  # fmt: skip
                    cells[top + 1 + level, column + d] = (f"{text} {head}", "plain", 0, 0)
            else:
                for level, position in enumerate(members):
                    if previous[: level + 1] != members[: level + 1]:
                        value = _label(item(cols[level], position), date1904)
                        cells[top + 1 + level, column] = (value, "plain", 0, 0)
                if per > 1:
                    for d in range(per):
                        cells[top + heads, column + d] = (data[d].name, "plain", 0, 0)
            previous = members if kind == "item" else ()
        first_row = top + 1 + heads
        width = len(refresh.column_lines) * per
        header_row, data_row = 1, 1 + heads
    else:
        if tabular:
            for k, name in enumerate(rows):
                head = row_caption if k == 0 and table.compact else name
                cells[top, left + k] = (head, "button", 0, 0)
        else:
            cells[top, left] = (table.row_header_caption or "Row Labels", "button", 0, 0)
        for d, df in enumerate(data):
            cells[top, first_column + d] = (df.name, "plain", 0, 0)
        first_row = top + 1
        width = max(len(data), 1)
        header_row, data_row = (1 if len(data) == 1 else 0), 1
    shown_before: tuple[int, ...] = ()
    for i, (members, kind) in enumerate(pairs(refresh.row_lines)):
        row = first_row + i
        if kind == "grand" and not rows:  # the data field's name (capture pivot_layouts)
            cells[row, left] = (data[0].name, "plain", 0, 0)
        elif kind == "grand":
            number_format = formats[rows[0]] if rows else 0
            if tabular:  # the outer field's format (capture pivot_tabular_formats)
                cells[row, left] = (grand, "label" if number_format else "plain", 0, number_format)
            else:
                cells[row, left] = (grand, "row", 0, number_format)
        elif kind in FUNCTIONS:  # "East Count": indented as its field, or in its column in
            level = len(members) - 1  # tabular form (pivot_options, pivot_tabular_functions)
            label = _label(item(rows[level], members[-1]), date1904)
            text = _text(refresh, rows[level], members[-1], label)
            if tabular:
                cells[row, left + level] = (f"{text} {function_word(kind)}", "plain", 0, 0)
            else:
                cells[row, left] = (f"{text} {function_word(kind)}", "row", level, 0)
        elif tabular:
            if kind == "subtotal":
                level = len(members) - 1
                label = _label(item(rows[level], members[-1]), date1904)
                text = _text(refresh, rows[level], members[-1], label)
                number_format = formats[rows[level]]
                role = "label" if number_format else "plain"
                cells[row, left + level] = (f"{text} Total", role, 0, number_format)
                shown_before = ()
            else:
                for level, position in enumerate(members):
                    if shown_before[: level + 1] != members[: level + 1]:
                        shown = item(rows[level], position)
                        # dates and numbers with the field's format, no alignment; a date in a
                        # field without one as 14 (capture pivot_tabular_formats)
                        number_format = formats[rows[level]]
                        if not number_format and _dated(shown):
                            number_format = 14
                        role = "label" if number_format else "plain"
                        cells[row, left + level] = (_label(shown, date1904), role, 0,
                                                    number_format)  # fmt: skip
                shown_before = members
        else:
            level = len(members) - 1
            shown = item(rows[level], members[-1])
            value = _label(shown, date1904)
            if kind == "subtotal" and rows[level] in below:  # capture pivot_totals
                value = f"{_text(refresh, rows[level], members[-1], value)} Total"
            number_format = formats[rows[level]]
            if (
                not number_format
                and shown is not None
                and shown.caption is None
                and isinstance(shown.value, datetime.datetime)
            ):
                number_format = (
                    14  # a date in a field without a format (capture pivot_refresh, order)
                )
            cells[row, left] = (value, "row", level, number_format)
        for j in range(width):
            c, d = slots[j] if cols else (0, j)
            got = refresh.values.get((i, c, d))
            if isinstance(got, datetime.datetime):
                got = serial(got, date1904)
            cells[row, first_column + j] = (got, "value", 0, data[d].number_format or 0)
    # the page fields above the table, a blank row between: "(All)", or the item shown
    # (captures pivot_pages, pivot_filters)
    for k, page in enumerate(table.page_fields):
        row = top - 1 - len(table.page_fields) + k
        name = table.fields[page.field].name
        cells[row, left] = (name, "button", 0, 0)
        picked = chosen_items(table, refresh)[k]
        cell = page_text(refresh.items.get(name, ())) if picked is None else picked
        chosen = cell if isinstance(cell, str) else _label(item(name, cell), date1904)
        cells[row, left + 1] = (chosen, "plain", 0, 0)
    bottom = first_row + len(refresh.row_lines) - 1
    return Layout(top, left, bottom, first_column - 1 + width, header_row, data_row, span, cells,
                  len(table.page_fields))  # fmt: skip


_GRAY, _WHITE = '<color rgb="FFABABAB"/>', '<color indexed="65"/>'


def frame_border(place: int) -> str:
    """The border of an empty table's placeholder cell at ``place`` (:func:`_no_fields`).

    Thin lines, gray on the outline, the window's background color (65) inside (capture
    ``pivot_shapes``, case ``empty_none``).
    """
    row, column = divmod(place, 3)

    def side(name: str, drawn: bool, outline: bool) -> str:
        if not drawn:
            return f"<{name}/>"
        return f'<{name} style="thin">{_GRAY if outline else _WHITE}</{name}>'

    return ("<border>" + side("left", True, column == 0) + side("right", column == 2, True)
            + side("top", True, row == 0) + side("bottom", row == 2, True)
            + "<diagonal/></border>")  # fmt: skip


def _no_fields(
    table: PivotTable,
    refresh: PivotRefresh,
    date1904: bool,
    cells: dict[tuple[int, int], tuple[Any, str, int, int]],
    box: tuple[int, int, int, int],
) -> Layout:
    """The layout of a table without row or column fields (capture ``pivot_shapes``).

    Its data fields' names in a row, their totals under them, from the table's top left. With
    no data fields either, the location is kept, the one the Insert > PivotTable dialog gives
    an empty table (18 rows of 3 columns, ``firstHeaderRow`` and ``firstDataRow`` 1), and the
    placeholder Excel draws over it written as its cells' borders (role ``frame``, the level
    the cell's place: 3 x row place + column place, 0 first, 1 between, 2 last).

    Raises:
        ValueError: An empty table elsewhere than the dialog's location.
    """
    top, left, bottom, right = box
    data = table.data_fields
    if not data:
        at = table.location
        if (bottom - top, right - left, at.first_header_row, at.first_data_row,
                at.first_data_column) != (17, 2, 1, 1, 0):  # fmt: skip
            raise ValueError("an empty pivot table whose location is not the dialog's")
        for r in range(top, bottom + 1):
            for c in range(left, right + 1):
                place = 3 * (0 if r == top else 2 if r == bottom else 1) + (
                    0 if c == left else 2 if c == right else 1)  # fmt: skip
                cells[r, c] = (None, "frame", place, 0)
        return Layout(top, left, bottom, right, 1, 1, 0, cells, 0)
    for d, df in enumerate(data):
        got = refresh.values.get((0, 0, d))
        if isinstance(got, datetime.datetime):
            got = serial(got, date1904)
        cells[top, left + d] = (df.name, "plain", 0, 0)
        cells[top + 1, left + d] = (got, "value", 0, df.number_format or 0)
    return Layout(top, left, top + 1, left + len(data) - 1, 1 if len(data) == 1 else 0, 1, 0,
                  cells, 0)  # fmt: skip


def _values_on_rows(
    table: PivotTable,
    refresh: PivotRefresh,
    date1904: bool,
    item: Any,
    cells: dict[tuple[int, int], tuple[Any, str, int, int]],
    corner: tuple[int, int],
) -> Layout:
    """The layout of a table whose values field is on the rows, after its row fields.

    As Excel lays it out (captures ``pivot_layouts``, ``pivot_shapes``): each line once per data
    field; in compact form each item on a line of its own, indented by level, the data fields'
    names under the innermost indented one more, a parent's subtotals after its group (at the
    top of it, its line holds only its label); in tabular form a column of the names under a
    ``Values`` button, the item beside the first; a parent's subtotal and the grand total once
    per data field, ``East Sum of Amount`` and ``Total Sum of Amount``.

    Raises:
        ValueError: The values field not last on the rows, or column fields beside it.
    """
    top, left = corner
    names = [f.name for f in table.fields]
    rows = [names[i] for i in table.row_fields if i >= 0]
    data = table.data_fields
    tabular = tabular_form(table)
    cols = [names[i] for i in table.column_fields if i >= 0]
    if any(k in FUNCTIONS for _, k in pairs(refresh.row_lines)):
        raise ValueError("a pivot table with its values on the rows and subtotals by function "
                         "on its row lines")  # fmt: skip
    mid = list(table.row_fields).index(-2) < len(table.row_fields) - 1
    if mid and (len(table.row_fields) != 3 or table.row_fields[1] != -2 or tabular):
        raise ValueError("a pivot table with its values on the rows before a row field, but "
                         "between two row fields in compact form")  # fmt: skip
    if len(cols) > 1 or (cols and tabular):
        raise ValueError("a pivot table with its values on the rows beside column fields or "
                         "before a row field")  # fmt: skip
    column_lines: list[tuple[tuple[int, ...], str]] = (
        pairs(refresh.column_lines) if cols else [((), "grand")]
    )
    width = len(column_lines)
    if mid:
        return _values_between(table, refresh, date1904, item, cells, corner, column_lines)
    if table.page_fields:
        raise ValueError("a pivot table with its values on the rows and page fields")
    if not rows:
        raise ValueError("a pivot table with its values on the rows and no row fields")
    formats = {f.name: f.number_format or 0 for f in table.fields}
    span = len(rows) + 1 if tabular else 1
    first_column = left + span
    if tabular:
        for k, name in enumerate(rows):
            caption = (
                (table.row_header_caption or "Row Labels") if k == 0 and table.compact else name
            )
            cells[top, left + k] = (caption, "button", 0, 0)
        cells[top, left + len(rows)] = (table.data_caption, "button", 0, 0)
    else:  # one column field: its button above, its items beside the row caption (v_rows_last)
        heads = 1 if cols else 0
        cells[top + heads, left] = (table.row_header_caption or "Row Labels", "button", 0, 0)
        if cols:
            cells[top, first_column] = ("Column Labels", "button", 0, 0)
        for j, (members, kind) in enumerate(column_lines if cols else ()):
            text = (table.grand_total_caption or "Grand Total") if kind == "grand" else (
                _label(item(cols[0], members[0]), date1904))  # fmt: skip
            cells[top + 1, first_column + j] = (text, "plain", 0, 0)
    row = top + 1 + (1 if cols else 0)
    shown: tuple[int, ...] = ()

    def value(i: int, d: int) -> None:
        for j in range(width):
            got = refresh.values.get((i, j, d))
            if isinstance(got, datetime.datetime):
                got = serial(got, date1904)
            cells[row, first_column + j] = (got, "value", 0, data[d].number_format or 0)

    for i, members, kind in value_row_order(pairs(refresh.row_lines)):
        if kind == "grand":
            for d in range(len(data)):
                role = "plain" if tabular else "row"
                cells[row, left] = (f"Total {data[d].name}", role, 0, 0)
                value(i, d)
                row += 1
            continue
        level = len(members) - 1
        if kind == "subtotal":
            label = _label(item(rows[level], members[-1]), date1904)
            text = _text(refresh, rows[level], members[-1], label)
            for d in range(len(data)):
                at = (row, left + level) if tabular else (row, left)
                cells[at] = (f"{text} {data[d].name}", "plain" if tabular else "row", 0, 0)
                value(i, d)
                row += 1
            shown = ()
            continue
        if not tabular:  # the item on a line of its own, its cells empty
            label = item(rows[level], members[-1])
            number_format = formats[rows[level]] or (14 if _dated(label) else 0)
            cells[row, left] = (_label(label, date1904), "row", level, number_format)
            for j in range(width):
                cells[row, first_column + j] = (None, "value", 0, data[0].number_format or 0)
            row += 1
            if len(members) < len(rows):  # a parent's line: its values are its subtotals'
                continue
        for d in range(len(data)):
            if tabular:
                for k, position in enumerate(members):
                    if d == 0 and shown[: k + 1] != members[: k + 1]:
                        label = item(rows[k], position)
                        number_format = formats[rows[k]] or (14 if _dated(label) else 0)
                        role = "label" if number_format else "plain"
                        cells[row, left + k] = (_label(label, date1904), role, 0, number_format)
                cells[row, left + len(rows)] = (data[d].name, "plain", 0, 0)
            else:
                cells[row, left] = (data[d].name, "row", len(rows), 0)
            value(i, d)
            row += 1
        shown = members
    return Layout(top, left, row - 1, first_column + width - 1, 1, 2 if cols else 1, span, cells,
                  0)  # fmt: skip


def _values_between(
    table: PivotTable,
    refresh: PivotRefresh,
    date1904: bool,
    item: Any,
    cells: dict[tuple[int, int], tuple[Any, str, int, int]],
    corner: tuple[int, int],
    column_lines: list[tuple[tuple[int, ...], str]],
) -> Layout:
    """The layout of a compact table whose values field is between its two row fields.

    As Excel lays it out (capture ``pivot_options``, case ``v_rows_mid``): the outer field's
    items and the data fields' names in the first column, the inner field's items in a column of
    their own under its button, each data field's name on its first inner item's row; a
    parent's subtotals after its group and the grand total once per data field.
    """
    top, left = corner
    names = [f.name for f in table.fields]
    outer, inner = names[table.row_fields[0]], names[table.row_fields[2]]
    data = table.data_fields
    cols = bool([i for i in table.column_fields if i >= 0])
    width = len(column_lines)
    first_column = left + 2
    heads = 1 if cols else 0
    cells[top + heads, left] = (table.row_header_caption or "Row Labels", "button", 0, 0)
    cells[top + heads, left + 1] = (inner, "button", 0, 0)
    if cols:
        cells[top, first_column] = ("Column Labels", "button", 0, 0)
        col_field = names[next(i for i in table.column_fields if i >= 0)]
        for j, (members, kind) in enumerate(column_lines):
            text = (table.grand_total_caption or "Grand Total") if kind == "grand" else (
                _label(item(col_field, members[0]), date1904))  # fmt: skip
            cells[top + 1, first_column + j] = (text, "plain", 0, 0)
    formats = {f.name: f.number_format or 0 for f in table.fields}
    row = top + 1 + heads

    def values(i: int | None, d: int) -> None:
        for j in range(width):
            got = None if i is None else refresh.values.get((i, j, d))
            if isinstance(got, datetime.datetime):
                got = serial(got, date1904)
            cells[row, first_column + j] = (got, "value", 0, data[d].number_format or 0)

    leaves: list[tuple[int, tuple[int, ...]]] = []

    def flush() -> None:
        nonlocal row
        for d in range(len(data)):
            for n, (i, members) in enumerate(leaves):
                if n == 0:
                    cells[row, left] = (data[d].name, "row", 1, 0)
                label = item(inner, members[-1])
                number_format = formats[inner] or (14 if _dated(label) else 0)
                cells[row, left + 1] = (_label(label, date1904), "row", 0, number_format)
                values(i, d)
                row += 1
        leaves.clear()

    for i, members, kind in value_row_order(pairs(refresh.row_lines)):
        if kind == "item" and len(members) == 2:
            leaves.append((i, members))
            continue
        flush()
        if kind == "grand" or kind == "subtotal":
            for d in range(len(data)):
                if kind == "grand":
                    text = f"Total {data[d].name}"
                else:
                    label = _label(item(outer, members[0]), date1904)
                    text = f"{_text(refresh, outer, members[0], label)} {data[d].name}"
                cells[row, left] = (text, "row", 0, 0)
                values(i, d)
                row += 1
            continue
        label = item(outer, members[0])  # the outer item's own line, its cells empty
        number_format = formats[outer] or (14 if _dated(label) else 0)
        cells[row, left] = (_label(label, date1904), "row", 0, number_format)
        values(None, 0)
        row += 1
    flush()
    return Layout(top, left, row - 1, first_column + width - 1, 1, 1 + heads, 2, cells, 0)


def _between_row_lines(lines: Sequence[tuple[tuple[int, ...], str]], count: int) -> str:
    """``rowItems`` for :func:`_values_between`.

    Each inner line under each data field, the data field's member between the outer item's and
    the inner one's.
    """

    def x(v: int) -> str:
        return f'<x v="{v}"/>' if v else "<x/>"

    out: list[str] = []
    previous: tuple[int, ...] = ()
    leaves: list[tuple[int, ...]] = []

    def flush() -> None:
        nonlocal previous
        for d in range(count):
            for members in leaves:
                full = (members[0], d, members[1])
                r = _common(previous, full)
                more = f' i="{d}"' if d else ""
                attrs = (f' r="{r}"' if r else "") + more
                out.append(f"<i{attrs}>" + "".join(map(x, full[r:])) + "</i>")
                previous = full
        leaves.clear()

    for _, members, kind in value_row_order(lines):
        if kind == "item" and len(members) == 2:
            leaves.append(members)
            continue
        flush()
        if kind in ("subtotal", "grand"):
            t = "default" if kind == "subtotal" else "grand"
            for d in range(count):
                more = f' i="{d}"' if d else ""
                out.append(f'<i t="{t}"{more}>' + "".join(map(x, members or (0,))) + "</i>")
            previous = ()
            continue
        out.append(f"<i>{x(members[0])}</i>")
        previous = members
    flush()
    return f'<rowItems count="{len(out)}">' + "".join(out) + "</rowItems>"


def _common(a: tuple[int, ...], b: tuple[int, ...]) -> int:
    """How many leading members ``b`` shares with ``a`` (a line's ``r``)."""
    n = 0
    while n < min(len(a), len(b)) and a[n] == b[n]:
        n += 1
    return n


def value_row_order(
    lines: Sequence[tuple[tuple[int, ...], str]],
) -> list[tuple[int, tuple[int, ...], str]]:
    """With the values on the rows, each line by its index, in the order Excel shows them.

    A parent's subtotal line given at the top of its group (compute's ``subtotal_top``) is
    shown as the parent's own line there and its subtotals after the group, as Excel lays out
    a table with its values on the rows (capture ``pivot_shapes``, case ``nest_compact``).
    """
    out: list[tuple[int, tuple[int, ...], str]] = []
    waiting: list[tuple[int, tuple[int, ...]]] = []  # subtotals moved after their groups

    def close(members: tuple[int, ...] | None) -> None:
        while waiting and (members is None or members[: len(waiting[-1][1])] != waiting[-1][1]):
            k, m = waiting.pop()
            out.append((k, m, "subtotal"))

    for k, (members, kind) in enumerate(lines):
        close(members if kind != "grand" else None)
        if kind == "subtotal" and k + 1 < len(lines):
            after = lines[k + 1][0]
            if len(after) > len(members) and after[: len(members)] == members:  # at the top
                out.append((k, members, "item"))
                waiting.append((k, members))
                continue
        out.append((k, members, kind))
    close(None)
    return out


def _value_row_lines(
    lines: Sequence[tuple[tuple[int, ...], str]], count: int, tabular: bool, depth: int
) -> str:
    """``rowItems`` for lines each shown once per data field, under ``depth`` row fields.

    The values field is last on the rows (captures ``pivot_layouts``, ``pivot_shapes``).
    """

    def x(v: int) -> str:
        return f'<x v="{v}"/>' if v else "<x/>"

    out: list[str] = []
    previous: tuple[int, ...] = ()
    for _, members, kind in value_row_order(lines):
        if kind != "item":
            first = (members or (0,)) if kind == "subtotal" else (0,)
            t = "default" if kind == "subtotal" else "grand"
            for d in range(count):
                more = f' i="{d}"' if d else ""
                out.append(f'<i t="{t}"{more}>' + "".join(map(x, first)) + "</i>")
            previous = ()
            continue
        if not tabular:  # the item's own line, then each data field's
            r = _common(previous, members)
            out.append((f'<i r="{r}">' if r else "<i>") + "".join(map(x, members[r:])) + "</i>")
            previous = members
            if len(members) < depth:  # a parent's own line
                continue
        for d in range(count):
            full = (*members, d)
            if d or not tabular:
                r = len(members)
                more = f' i="{d}"' if d else ""
                out.append(f'<i r="{r}"{more}>{x(d)}</i>')
            else:
                r = _common(previous, full)
                out.append((f'<i r="{r}">' if r else "<i>") + "".join(map(x, full[r:])) + "</i>")
            previous = full
    return f'<rowItems count="{len(out)}">' + "".join(out) + "</rowItems>"


def _lines(
    lines: Sequence[tuple[tuple[int, ...], str]],
    values_axis: int,
    *,
    rows: bool = False,
    bottom: frozenset[int] = frozenset(),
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
        if kind == "subtotal" and (not rows or len(members) - 1 in bottom):
            body = "".join(f'<x v="{m}"/>' if m else "<x/>" for m in members)
            out.append(f'<i t="default">{body}</i>')
            previous = ()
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


def _data_lines(lines: Sequence[tuple[tuple[int, ...], str]], count: int) -> str:
    """``colItems`` for column lines each shown once per data field.

    The values field is last among the column fields (capture ``pivot_combos``).
    """
    out = []
    previous: tuple[int, ...] = ()
    for members, kind in lines:
        for d in range(count):
            i = f' i="{d}"' if d else ""
            if kind == "grand":
                out.append(f'<i t="grand"{i}><x/></i>')
                previous = ()
                continue
            if kind == "subtotal" or kind in FUNCTIONS:  # once per data field (pivot_options)
                t = "default" if kind == "subtotal" else kind
                body = "".join(f'<x v="{m}"/>' if m else "<x/>" for m in members)
                out.append(f'<i t="{t}"{i}>{body}</i>')
                previous = ()
                continue
            line = (*members, d)
            r = 0
            while r < len(line) - 1 and r < len(previous) and previous[r] == line[r]:
                r += 1
            body = "".join(f'<x v="{m}"/>' if m else "<x/>" for m in line[r:])
            out.append(f'<i r="{r}"{i}>{body}</i>' if r else f"<i{i}>{body}</i>")
            previous = line
    return f'<colItems count="{len(out)}">' + "".join(out) + "</colItems>"


def _first_lines(lines: Sequence[tuple[tuple[int, ...], str]], count: int) -> str:
    """``colItems`` with the values field before the column field.

    Each data field's block of the column lines, then each data field's grand total (capture
    ``pivot_values_first``).
    """
    out = []
    previous: tuple[int, ...] = ()
    for d in range(count):
        i = f' i="{d}"' if d else ""
        for members, kind in lines:
            if kind == "grand":
                continue
            line = (d, *members)
            r = _common(previous, line) if previous else 0
            r = min(r, len(line) - 1)
            body = "".join(f'<x v="{m}"/>' if m else "<x/>" for m in line[r:])
            out.append(f'<i r="{r}"{i}>{body}</i>' if r else f"<i{i}>{body}</i>")
            previous = line
    out.extend(f'<i t="grand" i="{d}"><x/></i>' if d else '<i t="grand"><x/></i>'
               for d in range(count))  # fmt: skip
    return f'<colItems count="{len(out)}">' + "".join(out) + "</colItems>"


def _items_xml(items: Sequence[PivotItem], tail: Sequence[bytes]) -> bytes:
    out = []
    for item in items:
        a = ""
        if item.caption is not None:
            a += f' n="{_esc(item.caption)}"'
        if item.hidden:
            a += ' h="1"'
        if not item.show_details:
            a += ' sd="0"'
        if item.missing:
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


def table_xml(data: bytes, table: PivotTable, refresh: PivotRefresh, at: Layout) -> bytes:
    """The table definition ``data`` as Excel writes it after ``refresh``."""
    from xlio._clear import ref_of

    data = unprefixed(data)

    location = (f'<location ref="{ref_of((at.top, at.left, at.bottom, at.right))}" '
                f'firstHeaderRow="{at.header_row}" firstDataRow="{at.data_row}" '
                f'firstDataCol="{at.data_column}"'
                + (f' rowPageCount="{at.pages}" colPageCount="1"' if at.pages else ""))  # fmt: skip
    data = re.sub(rb"<location\b[^>]*?(?=/?>)", lambda _: location.encode(), data, count=1)
    if (at.top, at.left) == (at.bottom, at.right) and not at.cells:  # not drawn: #SPILL!
        # Excel turns off autofitting columns on update (capture pivot_spill, case corner: the
        # one built with it on)
        data = re.sub(rb'(<pivotTableDefinition\b[^>]*?)\s+useAutoFormatting="[^"]*"', rb"\1",
                      data, count=1)  # fmt: skip
    fields = list(re.finditer(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", data, re.S))
    out, cursor = b"", 0
    for f, m in zip(table.fields, fields, strict=False):
        element = _sort_dropped(m[0], table)
        if f.name in refresh.items:
            tail = [
                t[0]
                for t in re.finditer(rb"<item\b[^>]*?/>", element)
                if re.search(rb'\bt="', t[0])
            ]
            data_items = [i for i in refresh.items[f.name] if i.type == "data"]
            items = _items_xml(data_items, tail)
            if re.search(rb"<items\b", element):
                element = _first(rb"<items\b.*?</items>|<items\b[^>]*/>", element, items)
        elif f.axis is None and re.search(rb"<items\b", element):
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
    row_items = (
        f'<rowItems count="{len(rows)}">{_lines(rows, 0, rows=True, bottom=bottom)}</rowItems>'
    )
    for page, position in zip(table.page_fields, chosen_items(table, refresh), strict=True):
        if position is not None and position != page.item:  # the chosen item moved on
            data = re.sub(
                rb'(<pageField\b[^>]*?\bfld="%d"[^>]*?\bitem=")\d+"' % page.field,
                rb'\g<1>%d"' % position, data, count=1,
            )  # fmt: skip
    if not [i for i in table.row_fields if i >= 0]:  # one plain line (capture pivot_layouts)
        row_items = '<rowItems count="1"><i/></rowItems>'
    elif -2 in table.row_fields:
        depth = len([i for i in table.row_fields if i >= 0])
        if list(table.row_fields).index(-2) < len(table.row_fields) - 1:
            row_items = _between_row_lines(rows, len(table.data_fields))
        else:
            row_items = _value_row_lines(rows, len(table.data_fields), tabular_form(table), depth)
    data = re.sub(rb"<rowItems\b.*?</rowItems>|<rowItems\b[^>]*/>", lambda _: row_items.encode(),
                  data, count=1, flags=re.S)  # fmt: skip
    values_axis = len(table.data_fields) if -2 in table.column_fields else 0
    if values_axis and table.column_fields[0] == -2 and len(table.column_fields) > 1:
        col_items = _first_lines(pairs(refresh.column_lines), values_axis)
    elif values_axis and len(table.column_fields) > 1:  # each line once per data field
        col_items = _data_lines(pairs(refresh.column_lines), values_axis)
    elif values_axis:
        col_items = _lines(pairs(refresh.column_lines), values_axis)
    elif table.column_fields:
        lines = pairs(refresh.column_lines)
        col_items = f'<colItems count="{len(lines)}">{_lines(lines, 0)}</colItems>'
    else:
        col_items = '<colItems count="1"><i/></colItems>'
    return re.sub(rb"<colItems\b.*?</colItems>|<colItems\b[^>]*/>", lambda _: col_items.encode(),
                  data, count=1, flags=re.S)  # fmt: skip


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
_CACHE_EXTENSIONS = (
    '<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    "<x14:pivotCacheDefinition/></ext>"
    '<ext uri="{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}" '
    'xmlns:xxpvi="http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo">'
    "<xxpvi:cacheVersionInfo><xxpvi:lastRefreshFeature>Autorefresh</xxpvi:lastRefreshFeature>"
    "</xxpvi:cacheVersionInfo></ext>"
    '<ext uri="{DA1E1B2C-A1EE-400B-A0BD-712935E3C959}" '
    'xmlns:xlpar="http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh">'
    "<xlpar:autoRefresh>1</xlpar:autoRefresh></ext>"
    '<ext uri="{F4336242-56EE-4DD3-A5F7-E900642BF6E9}" '
    'xmlns:xlpdsc="http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean">'
    "<xlpdsc:dataSourceClean>1</xlpdsc:dataSourceClean></ext></extLst>"
)
_TABLE_EXTENSIONS = (
    '<extLst><ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    '<x14:pivotTableDefinition hideValuesRow="1" '
    'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/></ext>'
    '<ext uri="{747A6164-185A-40DC-8AA5-F01512510D54}" '
    'xmlns:xpdl="http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout">'
    "<xpdl:pivotTableDefinition16/></ext></extLst>"
)
RECORDS_PLACEHOLDER = "rId0"


def new_cache_xml(sheet: str, ref: str, names: Sequence[str], formats: Sequence[int],
                  uid: str) -> bytes:  # fmt: skip
    """A new cache definition before its refresh, as the Insert > PivotTable dialog writes one.

    Its relationship to the records is :data:`RECORDS_PLACEHOLDER`, for the caller to replace.
    """
    fields = "".join(
        f'<cacheField name="{_esc(n)}" numFmtId="{f}"><sharedItems/></cacheField>'
        for n, f in zip(names, formats, strict=True)
    )
    return (
        f'{_DECLARATION}<pivotCacheDefinition {_HEAD} r:id="{RECORDS_PLACEHOLDER}" '
        'refreshedBy="" refreshedDate="0" createdVersion="8" refreshedVersion="8" '
        f'minRefreshableVersion="3" recordCount="0" xr:uid="{uid}">'
        f'<cacheSource type="worksheet"><worksheetSource ref="{ref}" sheet="{_esc(sheet)}"/>'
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


def new_table_xml(
    name: str,
    top_left: str,
    names: Sequence[str],
    formats: Sequence[int],
    rows: Sequence[int],
    columns: Sequence[int],
    values: Sequence[tuple[int, BuildFunction]],
    value_names: Sequence[str],
    uid: str,
) -> bytes:
    """A new table definition before its refresh, as the Insert > PivotTable dialog writes one.

    Its ``cacheId`` is 0, for the caller to replace; its items and lines are the refresh's.
    """
    fields = []
    data = {f for f, _ in values}
    for k in range(len(names)):
        a = ""
        if k in rows:
            a += ' axis="axisRow"'
        elif k in columns:
            a += ' axis="axisCol"'
        if k in data:
            a += ' dataField="1"'
        if formats[k]:
            a += f' numFmtId="{formats[k]}"'
        items = '<items count="1"><item t="default"/></items>' if k in rows or k in columns else ""
        fields.append(f'<pivotField{a} showAll="0">{items}</pivotField>' if items else
                      f'<pivotField{a} showAll="0"/>')  # fmt: skip
    out = [
        f'{_DECLARATION}<pivotTableDefinition {_TABLE_HEAD} xr:uid="{uid}" name="{_esc(name)}" '
        'cacheId="0" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" '
        'applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" '
        'dataCaption="Values" updatedVersion="8" minRefreshableVersion="3" '
        'useAutoFormatting="1" itemPrintTitles="1" createdVersion="8" indent="0" '
        'multipleFieldFilters="0">',
        f'<location ref="{top_left}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>',
        f'<pivotFields count="{len(names)}">{"".join(fields)}</pivotFields>',
        f'<rowFields count="{len(rows)}">'
        + "".join(f'<field x="{r}"/>' for r in rows)
        + "</rowFields>",
        '<rowItems count="0"/>',
    ]
    shown = [*columns, *([-2] if len(values) > 1 else [])]  # the values field last
    if shown:
        out.append(f'<colFields count="{len(shown)}">'
                   + "".join(f'<field x="{c}"/>' for c in shown) + "</colFields>")  # fmt: skip
    out.append('<colItems count="1"><i/></colItems>')
    out.append(f'<dataFields count="{len(values)}">')
    for (f, function), value_name in zip(values, value_names, strict=True):
        subtotal = "" if function == "sum" else f' subtotal="{function}"'
        number_format = f' numFmtId="{formats[f]}"' if formats[f] else ""
        out.append(f'<dataField name="{_esc(value_name)}" fld="{f}"'
                   f'{subtotal} baseField="0" baseItem="0"{number_format}/>')  # fmt: skip
    out.append(
        '</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" '
        'showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
    )
    out.append(f"{_TABLE_EXTENSIONS}</pivotTableDefinition>")
    return "".join(out).encode()
