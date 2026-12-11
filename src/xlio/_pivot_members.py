"""Which group each record of a pivot cache is in, for the slicers on grouped fields (private).

The records hold the values grouped, never their groups: those are computed, as Excel computes them
(captures ``pivot_group`` and ``pivot_grouped_slicers``). A group is named by its item's text, since
a refresh keeps the order the items had and may move any of them.
"""

from __future__ import annotations

import datetime
import itertools
import math
from collections.abc import Callable, Sequence

from xlio._pivot import CacheField, CacheValue, FieldGroup, PivotCache
from xlio._pivot_write import PivotRefresh, identity

__all__ = ["field_items", "is_grouped", "record_items"]

_FIRST = datetime.date(2000, 1, 1)


def is_grouped(field: CacheField) -> bool:
    """Whether a field's items are groups: not a field only grouped by others."""
    g = field.group
    return g is not None and (g.range is not None or bool(g.discrete))


def field_items(field: CacheField) -> tuple[CacheValue, ...]:
    """The items a slicer of a field lists by index: its groups, or its shared items."""
    if is_grouped(field):
        assert field.group is not None
        return field.group.items
    return field.items


def record_items(cache: PivotCache, refresh: PivotRefresh, name: str) -> Sequence[CacheValue]:
    """Each record's item of the field ``name`` after ``refresh``: its value, or its group.

    Raises:
        ValueError: Groups whose items are not those their range gives.
    """
    field = next(f for f in cache.fields if f.name == name)
    group = refresh.groups.get(name) or (field.group if is_grouped(field) else None)
    if group is None:
        return refresh.source[name]
    base = field if group.base is None else cache.fields[group.base]
    column = refresh.source[base.name]
    if group.discrete:
        shared = refresh.shared_items.get(base.name, base.items)
        of = {identity(v): group.items[k]
              for v, k in zip(shared, group.discrete, strict=False)}  # fmt: skip
        return [of.get(identity(v)) for v in column]
    place = _by_number(group, name) if group.range is not None and (
        group.range.group_by == "range") else _by_period(group, name)  # fmt: skip
    below = next((t for t in group.items if str(t).startswith(("<", "("))), None)
    return [below if v is None else place(v) for v in column]


def _unknown(name: str) -> ValueError:
    return ValueError(f"a slicer beside the groups of field {name!r}, whose items are not those "
                      "its range gives")  # fmt: skip


def _ends(group: FieldGroup) -> tuple[CacheValue, CacheValue, list[CacheValue]]:
    """The items before the first group and after the last, and the groups in their order."""
    low = next((t for t in group.items if str(t).startswith(("<", "("))), None)
    high = next((t for t in group.items if str(t).startswith(">")), None)
    return low, high, [t for t in group.items if t is not low and t is not high]


def _by_number(group: FieldGroup, name: str) -> Callable[[CacheValue], CacheValue]:
    low, high, middle = _ends(group)
    span = group.range
    assert span is not None
    start, end, step = span.start, span.end, span.interval
    if not isinstance(start, (int, float)) or not isinstance(end, (int, float)) or step <= 0:
        raise _unknown(name)
    count = len(middle)
    first: dict[str, CacheValue] = {}  # each group by its text up to the number that ends it
    for k in range(count):
        head = f"{start + k * step:.15g}-"
        found = [t for t in middle if str(t).startswith(head)]
        if len(found) != 1:
            raise _unknown(name)
        first[head] = found[0]
    ordered = list(first.values())

    def place(value: CacheValue) -> CacheValue:
        if not isinstance(value, (int, float)) or isinstance(value, bool) or value < start:
            return low
        if value > end:
            return high
        return ordered[min(math.floor((value - start) / step), count - 1)]

    return place


def _by_period(group: FieldGroup, name: str) -> Callable[[CacheValue], CacheValue]:
    low, high, middle = _ends(group)
    span = group.range
    assert span is not None
    start, end, by = span.start, span.end, span.group_by
    if not isinstance(start, datetime.datetime) or not isinstance(end, datetime.datetime):
        raise _unknown(name)
    parts: dict[str, tuple[int, Callable[[datetime.datetime], int]]] = {
        "months": (12, lambda d: d.month - 1),
        "quarters": (4, lambda d: (d.month - 1) // 3),
        "hours": (24, lambda d: d.hour),
        "minutes": (60, lambda d: d.minute),
        "seconds": (60, lambda d: d.second),
        "days": (366, lambda d: (datetime.date(2000, d.month, d.day) - _FIRST).days),
    }
    if by == "years":
        years = {str(t): t for t in middle}
        if any(str(y) not in years for y in range(start.year, end.year + 1)):
            raise _unknown(name)

        def index(d: datetime.datetime) -> CacheValue:
            return years[str(d.year)]
    elif by == "days" and span.interval > 1:
        first = datetime.datetime(start.year, start.month, start.day)
        step = datetime.timedelta(days=span.interval)
        starts = list(itertools.takewhile(lambda d: d < end, (
            first + k * step for k in range(len(middle) + 1))))  # fmt: skip
        of = {}
        for k, d in enumerate(starts):
            head = f"{d.month}/{d.day}/{d.year} - "
            found = [t for t in middle if str(t).startswith(head)]
            if len(found) != 1:
                raise _unknown(name)
            of[k] = found[0]

        def index(d: datetime.datetime) -> CacheValue:
            return of[min((d - first) // step, len(of) - 1)]
    else:
        count, part = parts[by]
        if len(middle) != count:
            raise _unknown(name)

        def index(d: datetime.datetime) -> CacheValue:
            return middle[part(d)]

    def place(value: CacheValue) -> CacheValue:
        if not isinstance(value, datetime.datetime) or value < start:
            return low
        return high if value > end else index(value)

    return place
