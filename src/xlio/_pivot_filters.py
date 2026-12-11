"""A pivot table's field filters (``filters``), refreshed and new, as Excel writes them.

A refresh writes the days a relative date filter spans, a label filter's criterion as the value it
reads as, an equals by a text as a list of it, and drops the filters that can apply nothing (both
platforms: xlrecalc's captures ``pivot_filter`` and ``pivot_number_format``,
https://github.com/sheetmill/xlrecalc/tree/main/tests/captures/windows). A new
filter takes the form Excel for Windows' object model gives its kind
(``tests/files/pivot_set_filters.xlsx``).
"""

from __future__ import annotations

import datetime
import re
from collections.abc import Callable, Sequence

from xlio import _entry
from xlio._filter_write import autofilter_element
from xlio._pivot import CacheValue, PivotFilter, PivotTable
from xlio._pivot_write import PivotRefresh, _esc, _first, serial
from xlio._tables import AutoFilter, CustomFilter, DynamicFilter, FilterColumn
from xlio._write import number_text

BLOCK = re.compile(rb"<filters\b[^>]*>(.*)</filters>|<filters\b[^>]*/>", re.S)
"""A table definition's ``filters``, to the last end tag: an equals filter holds one of its own."""
FILTER = re.compile(rb"<filter\b(?:[^>]*[^>/])?>.*?</filter>", re.S)
"""A ``filter`` of them; a values filter's own (``<filter val="x"/>``) are empty."""
TOP = frozenset({"count", "percent", "sum"})
_OPERATORS = {
    "Equal": "equal", "NotEqual": "notEqual", "GreaterThan": "greaterThan",
    "GreaterThanOrEqual": "greaterThanOrEqual", "LessThan": "lessThan",
    "LessThanOrEqual": "lessThanOrEqual", "OlderThan": "lessThan",
    "OlderThanOrEqual": "lessThanOrEqual", "NewerThan": "greaterThan",
    "NewerThanOrEqual": "greaterThanOrEqual",
}  # fmt: skip
_PATTERNS = {"BeginsWith": "{}*", "EndsWith": "*{}", "Contains": "*{}*"}
_PERIODS = frozenset({*(f"Q{k}" for k in range(1, 5)), *(f"M{k}" for k in range(1, 13))})
_WHOLE_DAY = (
    '<extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" '
    'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
    '<x15:pivotFilter useWholeDay="1"/></ext></extLst>'
)

_WHOLE = b'pivotFilter useWholeDay="1"'


def _month(year: int, month: int) -> datetime.date:
    """The first day of a month, ``month`` counted on past the year's end or back before it."""
    years, rest = divmod(month - 1, 12)
    return datetime.date(year + years, rest + 1, 1)


def _spans() -> dict[str, Callable[[datetime.date], tuple[datetime.date, datetime.date]]]:
    day = datetime.timedelta(days=1)

    def week(t: datetime.date, k: int) -> tuple[datetime.date, datetime.date]:
        first = t - day * ((t.weekday() + 1) % 7) + 7 * k * day  # Sunday's
        return first, first + 7 * day

    def months(t: datetime.date, size: int, k: int) -> tuple[datetime.date, datetime.date]:
        first = (t.month - 1) // size * size + 1 + size * k
        return _month(t.year, first), _month(t.year, first + size)

    out: dict[str, Callable[[datetime.date], tuple[datetime.date, datetime.date]]] = {
        "yesterday": lambda t: (t - day, t),
        "today": lambda t: (t, t + day),
        "tomorrow": lambda t: (t + day, t + 2 * day),
        "yearToDate": lambda t: (_month(t.year, 1), t + day),
    }
    for name, k in (("last", -1), ("this", 0), ("next", 1)):
        out[f"{name}Week"] = lambda t, k=k: week(t, k)  # type: ignore[misc]
        out[f"{name}Month"] = lambda t, k=k: months(t, 1, k)  # type: ignore[misc]
        out[f"{name}Quarter"] = lambda t, k=k: months(t, 3, k)  # type: ignore[misc]
        out[f"{name}Year"] = lambda t, k=k: months(t, 12, k)  # type: ignore[misc]
    return out


_SPANS = _spans()
RELATIVE = frozenset(_SPANS)


def span(kind: str, today: datetime.date, date1904: bool) -> tuple[float, float]:
    """The days a relative date filter spans, as serials: the first, and the day after the last."""
    start, end = _SPANS[kind](today)
    midnight = datetime.time()
    return (serial(datetime.datetime.combine(start, midnight), date1904),
            serial(datetime.datetime.combine(end, midnight), date1904))  # fmt: skip


def kind_of(filter_type: str) -> str:
    """``label``, ``value`` (the Top 10 ones too) or ``date``.

    Raises:
        ValueError: A type Excel's filters do not have.
    """
    if filter_type in TOP:
        return "value"
    if filter_type in RELATIVE or filter_type in _PERIODS:
        return "date"
    m = re.fullmatch(r"(caption|value|date)(\w+)", filter_type)
    if m is not None:
        rest = m[2].removeprefix("Not")
        known = {
            "caption": {*_PATTERNS, "Between", "Equal"},
            "value": {"Between", "Equal"},
            "date": {"Between", "Equal"},
        }[m[1]]
        ordered = rest == m[2] and rest in _OPERATORS and (
            rest[:5] in ("Older", "Newer")) == (m[1] == "date")  # fmt: skip
        if rest in known or (ordered and rest != "NotEqual"):
            return {"caption": "label"}.get(m[1], m[1])
    raise ValueError(f"no pivot filter of type {filter_type!r}")


def _xml(text: str) -> str:
    """A filter criterion's text, as the AutoFilter's reader gives it back (escapes as stored)."""
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _unescaped(text: str) -> str | None:
    """A criterion's literal text, its ``~`` escapes undone; ``None`` with a live wildcard."""
    if re.search(r"(?<!~)(?:~~)*[*?]", text):
        return None
    return re.sub(r"~([*?~])", r"\1", text)


_FRACTION = re.compile(r" *(-?)(\d+)/(\d+) *")
_CRITERION = re.compile(rb"(<customFilter\b[^>]*?\sval=\")[^\"]*\"")


def _read(text: str, today: datetime.date, date1904: bool) -> str | None:
    """A label filter's criterion as a refresh writes the value it reads as; ``None``: a text.

    It is read as a text typed into a cell, but that two whole numbers with a slash are a fraction
    (``5/1`` is 5), as each of the capture's is (``pivot_number_format``). Dates it has none of,
    without a year or in the 1904 system, stay as they are written, as does one longer than the 255
    characters Excel takes.
    """
    if len(text) > 255:
        return text
    if (m := _FRACTION.fullmatch(text)) and int(m[3]) != 0:
        return number_text(int(m[2]) / int(m[3]) * (-1 if m[1] else 1))
    value = _entry._general(text, today, "typed")
    if value is None or value[0] not in "nbe":
        return None
    if value[0] != "n":
        return str(value[1]).upper()
    if value[2] == 16 or (date1904 and value[2] in (14, 15, 17, 22)):
        return text
    return number_text(float(value[1]))  # type: ignore[arg-type]


def applies(f: PivotFilter, values: Sequence[CacheValue], data_fields: int) -> bool:
    """Whether a refresh keeps the filter, given its field's values and the count of data fields.

    It drops a label filter on a field of dates alone, a date filter on a field without a date and
    a value filter by a data field the table lacks.
    """
    kind = kind_of(f.filter_type)
    if kind == "value":
        return f.data_field is not None and 0 <= f.data_field < data_fields
    held = [isinstance(v, datetime.datetime) for v in values if v is not None]
    return any(held) if kind == "date" else not held or not all(held)


def _values(table: PivotTable, refresh: PivotRefresh, field: int) -> Sequence[CacheValue]:
    """The records' values of a field; of one grouping adds, its groups' texts."""
    f = table.cache.fields[field]
    return refresh.source.get(f.name, ()) if f.database_field else ("",)


def refreshed(
    data: bytes, table: PivotTable, refresh: PivotRefresh, today: datetime.date, date1904: bool
) -> bytes:
    """The table's definition with its stored filters as a refresh rewrites them."""
    block = BLOCK.search(data)
    if block is None:
        return data
    by_number = {f.id: f for f in table.filters}
    kept = []
    for m in FILTER.finditer(block[1] or b""):
        number = re.search(rb'\sid="(\d+)"', m[0][: m[0].index(b">")])
        f = by_number.get(int(number[1])) if number is not None else None
        if f is None or f' type="{f.filter_type}"'.encode() not in m[0]:  # a timeline's, its id
            # moved on
            kept.append(m[0])
            continue
        try:
            stays = applies(f, _values(table, refresh, f.field), len(table.data_fields))
        except ValueError:  # a type this does not know
            stays = True
        if stays:
            kept.append(_rewritten(m[0], f, today, date1904))
    return measured(_replaced(data, kept), table)


def _rewritten(element: bytes, f: PivotFilter, today: datetime.date, date1904: bool) -> bytes:
    head = element[: element.index(b">")]
    element = re.sub(rb'\sevalOrder="0"', b"", head) + element[len(head) :]
    if f.filter_type in RELATIVE:
        start, end = (number_text(v) for v in span(f.filter_type, today, date1904))

        def dynamic(m: re.Match[bytes]) -> bytes:
            bare = re.sub(rb'\s+(?:val|maxVal)="[^"]*"', b"", m[1])
            return bare + f' val="{start}" maxVal="{end}"'.encode() + m[2]

        return re.sub(rb"(<dynamicFilter\b[^>]*?)(/?>)", dynamic, element, count=1)
    columns = f.auto_filter.columns if f.auto_filter is not None else ()
    comparison = f.filter_type.removeprefix("caption").removeprefix("Not")
    if not f.filter_type.startswith("caption") or comparison in _PATTERNS or len(columns) != 1:
        return element
    custom = columns[0].custom  # the list form (``filters``) has none, and stays as it is
    if not custom or any(c.value is None for c in custom):
        return element
    written = [c.value or "" for c in custom]
    read = [None if _unescaped(v) is None else _read(v, today, date1904) for v in written]
    if f.filter_type == "captionEqual" and len(custom) == 1 and read[0] is None:
        literal = _unescaped(written[0])
        if custom[0].operator == "equal" and literal is not None:
            listed = f'<filters><filter val="{_xml(literal)}"/></filters>'
            return _first(rb"<customFilters\b.*?</customFilters>", element, listed.encode())
        return element
    values = iter(zip(written, read, strict=True))

    def criterion(m: re.Match[bytes]) -> bytes:
        old, new = next(values)
        return m[0] if new is None or new == old else m[1] + _xml(new).encode() + b'"'

    return _CRITERION.sub(criterion, element, count=len(custom))


def _replaced(data: bytes, filters: Sequence[bytes]) -> bytes:
    """The definition holding ``filters``, in their place; none, and no element."""
    made = b'<filters count="%d">' % len(filters) + b"".join(filters) + b"</filters>"
    if not filters:
        made = b""
    block = BLOCK.search(data)
    if block is not None:
        return data[: block.start()] + made + data[block.end() :]
    if not made:
        return data
    after = re.search(rb"<(?:rowHierarchiesUsage|colHierarchiesUsage|extLst)\b", data[_top(data) :])
    at = _top(data) + after.start() if after is not None else data.rindex(b"</")
    return data[:at] + made + data[at:]


def versioned(data: bytes, had: bool, timed: bool) -> bytes:
    """The definition with the version a filter by whole days needs, the first Excel reads it in.

    5 in every table Excel gives one, 3 in one without (``tests/files/pivot_set_filters.xlsx``), and
    3 again once the last is cleared (capture ``pivot_two_filters``, case ``whole_cleared``), but
    for a table a timeline filters. ``had``: it held one before.
    """
    pattern = rb'(<pivotTableDefinition\b[^>]*\sminRefreshableVersion=")%s"'
    if _WHOLE in data:
        return re.sub(pattern % b"[0-4]", rb'\g<1>5"', data, count=1)
    if had and not timed:
        return re.sub(pattern % b"5", rb'\g<1>3"', data, count=1)
    return data


def _top(data: bytes) -> int:
    """Where the definition's last child before ``filters`` that fields could hold ends."""
    last = 0
    for tag in (rb"pivotFields", rb"rowItems", rb"colItems", rb"pageFields", rb"dataFields",
                rb"formats", rb"conditionalFormats", rb"chartFormats",
                rb"pivotHierarchies"):  # fmt: skip
        for m in re.finditer(rb"</" + tag + rb">", data):
            last = max(last, m.end())
    style = re.search(rb"<pivotTableStyleInfo\b[^>]*/>", data)
    return max(last, style.end() if style is not None else 0)


_AFTER_MEASURE = (
    rb"\s(?:includeNewItemsInFilter|itemPageCount|sortType|dataSourceSort|nonAutoSortDefault|"
    rb"rankBy|\w+Subtotal|showPropCell|showPropTip|showPropAsCaption|defaultAttributeDrillState)="
)


def measured(data: bytes, table: PivotTable) -> bytes:
    """The definition with ``measureFilter`` on the fields that value filters filter, no other."""
    block = BLOCK.search(data)
    mine = set()
    for m in FILTER.finditer((block[1] or b"") if block is not None else b""):
        kind = re.search(rb'\stype="(\w+)"', m[0])
        field = re.search(rb'\sfld="(\d+)"', m[0])
        if kind is None or field is None:
            continue
        if kind[1].startswith(b"value") or kind[1].decode() in TOP:
            mine.add(int(field[1]))
    out, cursor = b"", 0
    for k, m in enumerate(re.finditer(rb"<pivotField\b[^>]*?(?=/?>)", data)):
        head = re.sub(rb'\smeasureFilter="[^"]*"', b"", m[0])
        if k in mine:
            later = re.search(_AFTER_MEASURE, head)
            at = later.start() if later is not None else len(head)
            head = head[:at] + b' measureFilter="1"' + head[at:]
        out += data[cursor : m.start()] + head
        cursor = m.end()
    return out + data[cursor:]


# New filters ----------------------------------------------------------------------------------


def _criterion(f: PivotFilter, value: object, kind: str, date1904: bool) -> str:
    """A value a filter compares with, as its comparison writes it."""
    if kind == "date":
        if not isinstance(value, datetime.datetime):
            raise ValueError(f"a {f.filter_type} filter by {value!r}, not a datetime")
        return number_text(serial(value, date1904))
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return number_text(float(value))
    if kind == "label" and isinstance(value, str) and value:
        return value
    need = "a number" if kind == "value" else "a text or a number"
    raise ValueError(f"a {f.filter_type} filter by {value!r}, not {need}")


def _column(f: PivotFilter, today: datetime.date, date1904: bool) -> FilterColumn:
    """The comparison of a filter given without one, in the form Excel writes for its type."""
    kind = kind_of(f.filter_type)
    if f.filter_type in TOP:
        raise ValueError(f"a Top 10 filter ({f.filter_type}) needs its auto_filter, a Top10: its "
                         "type does not say top or bottom")  # fmt: skip
    if f.filter_type in RELATIVE or f.filter_type in _PERIODS:
        if f.value1 is not None or f.value2 is not None:
            raise ValueError(f"a {f.filter_type} filter takes no values")
        bounds = span(f.filter_type, today, date1904) if f.filter_type in RELATIVE else ()
        return FilterColumn(0, dynamic=DynamicFilter(f.filter_type, *bounds))
    comparison = re.sub(r"^(caption|value|date)", "", f.filter_type)
    between = comparison in ("Between", "NotBetween")
    if (f.value2 is not None) != between:
        raise ValueError(f"a {f.filter_type} filter takes {'two values' if between else 'one'}")
    first = _criterion(f, f.value1, kind, date1904)
    if between:
        second = _criterion(f, f.value2, kind, date1904)
        both = comparison == "Between"
        return FilterColumn(0, custom=(
            CustomFilter("greaterThanOrEqual" if both else "lessThan", first),
            CustomFilter("lessThanOrEqual" if both else "greaterThan", second),
        ), custom_and=both)  # fmt: skip
    if comparison.removeprefix("Not") in _PATTERNS:
        negated = comparison.startswith("Not")
        pattern = _PATTERNS[comparison.removeprefix("Not")].format(first)
        return FilterColumn(0, custom=(CustomFilter("notEqual" if negated else "equal", pattern),))
    literal = _unescaped(first) if f.filter_type == "captionEqual" else None
    if literal is not None:
        return FilterColumn(0, values=(literal,))
    operator = _OPERATORS[comparison]
    return FilterColumn(0, custom=(CustomFilter(operator, first),))  # type: ignore[arg-type]


def filter_xml(f: PivotFilter, number: int, today: datetime.date, date1904: bool) -> bytes:
    """A filter as Excel writes one: what is not given derived, ``number`` the id it takes."""
    kind = kind_of(f.filter_type)
    order = -1 if f.eval_order is None else f.eval_order
    head = f'<filter fld="{f.field}" type="{f.filter_type}"'
    head += f' evalOrder="{order}"' if order else ""
    head += f' id="{number if f.id is None else f.id}"'
    if f.data_field is not None:
        head += f' iMeasureFld="{f.data_field}"'
    if f.name is not None:
        head += f' name="{_esc(f.name)}"'
    strings = kind == "label" or f.auto_filter is not None
    for name, value in (("stringValue1", f.value1), ("stringValue2", f.value2)):
        if strings and value is not None:
            text = value if isinstance(value, str) else _criterion(f, value, kind, date1904)
            head += f' {name}="{_esc(text)}"'
    auto = f.auto_filter or AutoFilter("A1", (_column(f, today, date1904),))
    extension = _WHOLE_DAY if f.whole_day else ""
    return f"{head}>{autofilter_element('', auto)}{extension}</filter>".encode()


def checked(
    filters: Sequence[PivotFilter], table: PivotTable, refresh: PivotRefresh
) -> Sequence[PivotFilter]:
    """The filters, each one Excel lets a person or a program add.

    Raises:
        ValueError: A filter that filters nothing (on a field on no axis, or one a refresh drops),
            a second one of a kind on a field, or a negative Top 10 sum, whose file Excel does not
            open.
    """
    seen: set[tuple[int, bool]] = set()
    numbers: set[int] = set()
    for f in filters:
        kind = kind_of(f.filter_type)
        if not 0 <= f.field < len(table.fields):
            raise ValueError(f"a filter of field {f.field}, which the pivot cache lacks")
        name = table.cache.fields[f.field].name
        if (kind == "value") != (f.data_field is not None):
            raise ValueError(f"a {f.filter_type} filter of field {name!r} "
                             + ("needs its data_field" if kind == "value" else "with a data_field")
                             )  # fmt: skip
        if not applies(f, _values(table, refresh, f.field), len(table.data_fields)):
            raise ValueError(f"a {f.filter_type} filter of field {name!r}, "
                             + ("by a data field the table lacks" if kind == "value" else
                                "which holds dates alone" if kind == "label" else
                                "which holds no date"))  # fmt: skip
        if (f.field, kind == "value") in seen:
            raise ValueError(f"a second {kind} filter of field {name!r}, which Excel refuses"
                             if kind == "value" else
                             f"a second label or date filter of field {name!r}, which Excel "
                             "refuses")  # fmt: skip
        seen.add((f.field, kind == "value"))
        if f.id is not None:
            if f.id in numbers:
                raise ValueError(f"two filters of id {f.id}")
            numbers.add(f.id)
        columns = f.auto_filter.columns if f.auto_filter is not None else ()
        top = columns[0].top10 if columns else None
        if f.filter_type in TOP and f.auto_filter is not None and top is None:
            raise ValueError(f"a Top 10 filter ({f.filter_type}) whose auto_filter has no Top10")
        if f.filter_type == "sum" and top is not None and top.value < 0:
            raise ValueError("a Top 10 filter by a sum below 0, whose file Excel does not open")
    return filters


def given(
    data: bytes,
    filters: Sequence[PivotFilter],
    table: PivotTable,
    timed: frozenset[str],
    today: datetime.date,
    date1904: bool,
) -> bytes:
    """The table's definition with ``filters`` in place of its own, each new one as Excel adds it.

    One of the table's own given back is kept as it is stored; a timeline's stays, given or not.
    ``timed``: the fields timelines filter.
    """
    block = BLOCK.search(data)
    stored = FILTER.findall((block[1] or b"") if block is not None else b"")
    own = (
        dict(zip(table.filters, stored, strict=False)) if len(stored) == len(table.filters) else {}
    )
    whole = block is not None and _WHOLE in block[0]
    names = [f.name for f in table.cache.fields]
    filters = [*(f for f in own if f not in filters and f.filter_type == "dateBetween"
                 and names[f.field] in timed), *filters]  # fmt: skip
    highest = max((f.id for f in filters if f.id is not None), default=0)
    out = []
    for f in filters:
        if f in own:
            out.append(_rewritten(own[f], f, today, date1904))
            continue
        if f.id is None:
            highest += 1
        out.append(filter_xml(f, highest, today, date1904))
    return measured(versioned(_replaced(data, out), whole, bool(timed)), table)
