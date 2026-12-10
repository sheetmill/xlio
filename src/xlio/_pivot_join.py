"""A new pivot table on the pivot cache of one that exists, as Insert > PivotTable makes it.

Excel puts a second table over a source that has one on the first's cache (capture ``pivot_join``):
the new table has every field of the cache, those grouping and formulas added among them, and the
cache lists the values of a field that comes to an axis.
"""

from __future__ import annotations

import dataclasses
from collections.abc import Mapping, Sequence

from xlio._pivot import CacheValue, PivotCache, PivotSource
from xlio._pivot_write import PivotRefresh, identity

__all__ = ["aligned", "checked", "listed"]


def checked(
    cache: PivotCache,
    source: PivotSource | None,
    refresh: PivotRefresh,
    formulas: Mapping[str, str],
) -> None:
    """Refuse a table that cannot join ``cache``.

    Raises:
        ValueError: Another source, other records than the cache's (a source changed since its last
            refresh, or a cache saved without them), other groupings, calculated fields or
            calculated items than its own, naming which.
    """
    if source != cache.source:
        raise ValueError("a pivot table over another source than the pivot cache's")
    names = [f.name for f in cache.fields if f.database_field]
    if list(refresh.source) != names:
        raise ValueError("the refresh's source names other fields than the pivot cache's")
    records = list(cache.records())
    if not records:
        raise ValueError("a pivot cache saved without its records: refresh it first")
    if any(list(map(identity, column)) != [identity(r[k]) for r in records]
           for k, column in enumerate(refresh.source.values())):  # fmt: skip
        raise ValueError("the source changed since the pivot cache was refreshed: refresh it "
                         "first (a table joined over a changed source is not modeled yet)"
                         )  # fmt: skip
    own = {f.name: f.group for f in cache.fields
           if f.group is not None and (f.group.range is not None or f.group.discrete)}  # fmt: skip
    for name in sorted({*own, *refresh.groups}):
        mine, given = own.get(name), refresh.groups.get(name)
        if mine is None or given is None or (mine.range, mine.discrete, mine.items) != (
                given.range, given.discrete, given.items):  # fmt: skip
            raise ValueError(f"field {name!r} grouped otherwise than in the pivot cache")
    held = {f.name: f.formula for f in cache.fields if f.formula is not None}
    if held != dict(formulas):
        name = next(iter(sorted({*held.items()} ^ {*formulas.items()})))[0]
        raise ValueError(f"the calculated field {name!r} is not the pivot cache's")
    items = [(c.field, c.name, c.formula) for c in cache._calculated]
    if [(c.field, c.name, c.formula) for c in refresh.calculated_items] != items:
        raise ValueError("the refresh's calculated items are not the pivot cache's, in their order")


def aligned(cache: PivotCache, refresh: PivotRefresh) -> PivotRefresh:
    """The refresh with the shared items in the cache's order, and its items' indexes by them.

    Raises:
        ValueError: A field of the table whose values the cache lists beside others, gone from the
            source: not captured.
    """
    shared, items = dict(refresh.shared_items), dict(refresh.items)
    for f in cache.fields:
        given = shared.get(f.name)
        if given is None or not f.items:
            continue
        places = {identity(v): k for k, v in enumerate(f.items)}
        if {identity(v) for v in given} != set(places):
            raise ValueError(f"the pivot cache lists items of field {f.name!r} gone from the "
                             "source: refresh it without them first (not captured)"
                             )  # fmt: skip
        to = [places[identity(v)] for v in given]
        shared[f.name] = f.items
        if f.name in items and f.name not in refresh.groups:
            items[f.name] = [i if i.index is None else dataclasses.replace(i, index=to[i.index])
                             for i in items[f.name]]  # fmt: skip
    return dataclasses.replace(refresh, shared_items=shared, items=items)


def listed(cache: PivotCache, refresh: PivotRefresh) -> dict[str, Sequence[CacheValue]]:
    """Each field's shared items once the table is on the cache: its own, or else the table's."""
    out = {f.name: f.items for f in cache.fields if f.items and f.database_field}
    return {**dict(refresh.shared_items), **out}
