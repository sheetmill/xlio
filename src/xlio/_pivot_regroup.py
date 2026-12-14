"""Fields of an existing pivot cache grouped or ungrouped, in every pivot table on it.

As Excel writes it (capture ``pivot_regroup``): numbers are grouped in place, their field's items
made anew; dates and items by hand by fields added after the cache's others, which ungrouping
takes away again. The change is made over the old and the new fields together (``Regrouping``):
those added come first, on no axis, the table is changed to its definition
(``_pivot_change.changed``), and then those that leave go.
"""

from __future__ import annotations

import dataclasses
import re
from collections.abc import Sequence
from typing import NamedTuple

from xlio import _pivot_moves
from xlio._pivot import (
    CacheField,
    FieldGroup,
    PageField,
    PivotCache,
    PivotField,
    PivotFilter,
    PivotItem,
    PivotTable,
)
from xlio._pivot_source import rebuilt_cache, rebuilt_table
from xlio._pivot_write import _esc, identity

_VALUES = -2


class Regrouping(NamedTuple):
    """A pivot cache's fields before and after, over both: the old ones, then those added."""

    fields: tuple[CacheField, ...]
    """Every field, old or added, grouped as after the change."""
    old: int
    """How many there were: the first ones."""
    gone: frozenset[int]
    """Those that leave: the fields of a grouping that goes."""
    renewed: frozenset[int]
    """Those whose own items become groups, other groups or items again."""
    after: tuple[int, ...]
    """The fields after the change, in their order there."""

    @property
    def added(self) -> tuple[int, ...]:
        return tuple(range(self.old, len(self.fields)))


def _same(a: FieldGroup | None, b: FieldGroup | None) -> bool:
    """Whether two groupings say the same, their groups' items aside: a computation's."""
    if a is None or b is None:
        return a is b
    return (a.range, a.discrete) == (b.range, b.discrete)


def planned(old: PivotCache, new: PivotCache) -> Regrouping | None:
    """What changes between the fields of two definitions' caches, or ``None`` for nothing.

    Raises:
        ValueError: Fields that grouping neither adds nor takes away, or a grouping that
            contradicts itself, or one whose writing by Excel is not known.
    """
    if [(f.name, f.group) for f in old.fields] == [(f.name, f.group) for f in new.fields]:
        return None
    names = {f.name: k for k, f in enumerate(old.fields)}
    place: list[int] = []
    added: list[CacheField] = []
    for f in new.fields:
        k = names.get(f.name)
        if k is None:
            if f.group is None or f.database_field or f.group.base is None:
                raise ValueError(
                    f"field {f.name!r} is not one the pivot cache has or grouping adds"
                )
            k = len(old.fields) + len(added)
            added.append(f)
        place.append(k)
    if len(set(place)) != len(place):
        raise ValueError("a pivot cache with two fields of one name")
    stay = [k for k in place if k < len(old.fields)]
    if stay != sorted(stay) or (added and place[-len(added) :] != list(
            range(len(old.fields), len(old.fields) + len(added)))):  # fmt: skip
        raise ValueError("a pivot cache's fields in another order: those grouping adds come last")
    gone = set(range(len(old.fields))) - set(stay)
    for k in gone:
        f = old.fields[k]
        if f.database_field or f.group is None:
            raise ValueError(f"field {f.name!r} left out, which no grouping added")

    def moved(group: FieldGroup | None, name: str) -> FieldGroup | None:
        """The grouping with its base and parent by their place over both."""
        if group is None:
            return None
        at = []
        for which, k in (("parent", group.parent), ("base", group.base)):
            if k is not None and not 0 <= k < len(place):
                raise ValueError(f"field {name!r}'s grouping names field {k} as its {which}, and "
                                 f"the pivot cache has {len(place)}")  # fmt: skip
            at.append(None if k is None else place[k])
        return dataclasses.replace(group, parent=at[0], base=at[1])

    fields = list(old.fields) + added
    renewed = set()
    for j, k in enumerate(place):
        f, now = fields[k], moved(new.fields[j].group, new.fields[j].name)
        if k < len(old.fields):
            was = old.fields[k].group
            own = [g is not None and (g.range is not None or bool(g.discrete)) for g in (was, now)]
            if f.database_field and any(own) and not _same(was, now):
                renewed.add(k)
            elif not f.database_field and not _same(was, now):
                raise ValueError(f"field {f.name!r} grouped otherwise: ungroup it and group it "
                                 "again (not captured)")  # fmt: skip
        fields[k] = dataclasses.replace(f, group=now, grouped=now is not None)
    for k in gone:
        fields[k] = dataclasses.replace(fields[k], group=None)
    _checked(fields, gone)
    return Regrouping(tuple(fields), len(old.fields), frozenset(gone), frozenset(renewed),
                      tuple(place))  # fmt: skip


def _checked(fields: Sequence[CacheField], gone: set[int]) -> None:
    """Refuse groupings whose fields do not name each other."""
    for k, f in enumerate(fields):
        if k in gone or f.group is None:
            continue
        base, parent = f.group.base, f.group.parent
        if (base is not None and base in gone) or (parent is not None and parent in gone):
            raise ValueError(f"field {f.name!r} grouped with a field left out")
        grouping = [j for j, g in enumerate(fields) if j not in gone and j != k
                    and g.group is not None and g.group.base == k]  # fmt: skip
        if f.database_field and f.group.range is None and not f.group.discrete and not grouping:
            raise ValueError(f"field {f.name!r} grouped by no field")
        if grouping and (parent is None or parent not in grouping):
            raise ValueError(f"field {f.name!r}, grouped by {fields[grouping[-1]].name!r}, does "
                             "not name it as its parent")  # fmt: skip


def cache_over_both(data: bytes, plan: Regrouping) -> bytes:
    """The cache definition with the fields added, and every field's grouping as after it.

    The groups' ranges and items are the refresh's (``_pivot_write.cache_xml``).
    """
    names = [f.name for f in plan.fields]
    mapping = [*range(plan.old), *([None] * len(plan.added))]
    data = rebuilt_cache(data, names, mapping)
    block = re.search(rb"(<cacheFields\b[^>]*>)(.*?)(</cacheFields>)", data, re.S)
    assert block is not None
    made = re.findall(rb"<cacheField\b[^>]*?(?:/>|>.*?</cacheField>)", block[2], re.S)
    out = []
    for k, (element, field) in enumerate(zip(made, plan.fields, strict=True)):
        if k >= plan.old:
            base = field.group.base if field.group is not None else None
            parent = field.group.parent if field.group is not None else None
            par = "" if parent is None else f' par="{parent}"'
            out.append(f'<cacheField name="{_esc(field.name)}" numFmtId="0" databaseField="0">'
                       f'<fieldGroup{par} base="{base}"/></cacheField>'.encode())  # fmt: skip
            continue
        held = re.search(rb"<fieldGroup\b[^>]*?(?:/>|>.*?</fieldGroup>)", element, re.S)
        bare = element if held is None else element[: held.start()] + element[held.end() :]
        if field.group is None:
            out.append(element if k in plan.gone else bare)
            continue
        if held is not None and k not in plan.renewed and not field.database_field:
            out.append(element)  # a grouping that stays, its field's number the same
            continue
        own = field.group.range is not None or field.group.discrete
        at = "" if field.group.parent is None else f' par="{field.group.parent}"'
        at += f' base="{k}"' if own else ""
        head = re.match(rb"<cacheField\b[^>]*?(/?)>", bare)
        assert head is not None
        if head[1]:
            bare = head[0][:-2] + b"></cacheField>"
        shared = re.search(rb"<sharedItems\b[^>]*?(?:/>|>.*?</sharedItems>)", bare, re.S)
        end = shared.end() if shared is not None else bare.index(b">") + 1
        out.append(bare[:end] + f"<fieldGroup{at}/>".encode() + bare[end:])
    return data[: block.start()] + block[1] + b"".join(out) + block[3] + data[block.end() :]


def cache_after(data: bytes, plan: Regrouping) -> bytes:
    """The cache definition over both without the fields that leave."""
    if not plan.gone:
        return data
    return rebuilt_cache(data, [plan.fields[k].name for k in plan.after], list(plan.after))


def table_over_both(data: bytes, plan: Regrouping) -> bytes:
    """A table's definition with the fields added, on no axis."""
    return rebuilt_table(data, [*range(plan.old), *([None] * len(plan.added))])


def table_after(data: bytes, plan: Regrouping) -> bytes:
    """A table's definition without the fields that leave, taken off its axes before."""
    return rebuilt_table(data, list(plan.after), ungrouped=True) if plan.gone else data


def renewed(data: bytes, plan: Regrouping) -> bytes:
    """A table's definition without its formats naming a field whose items are made anew."""
    return _pivot_moves.without(data, plan.renewed) if plan.renewed else data


def over_both(wanted: PivotTable, table: PivotTable, plan: Regrouping) -> PivotTable:
    """A definition given by its fields after the change, as one over both.

    ``table``: the table over both, as :func:`table_over_both` reads.
    """
    at = plan.after

    def to(k: int) -> int:
        if k == _VALUES:
            return k
        if not 0 <= k < len(at):
            raise ValueError(f"a pivot table's definition names field {k}, and its cache has "
                             f"{len(at)}")  # fmt: skip
        return at[k]

    if len(wanted.fields) != len(at):
        raise ValueError(f"a pivot table's definition of {len(wanted.fields)} fields, and its "
                         f"cache has {len(at)}")  # fmt: skip
    fields: list[PivotField] = [
        dataclasses.replace(f, axis=None, data_field=False) for f in table.fields
    ]
    for j, f in enumerate(wanted.fields):
        sort = f.sort_by
        if sort is not None:
            sort = dataclasses.replace(sort, line=tuple((to(k), x) for k, x in sort.line))
        held = table.fields[at[j]]
        # axes and data fields left as the table has them follow the definition's lists
        fields[at[j]] = dataclasses.replace(f, sort_by=sort, name=held.name)
    for k in plan.gone:
        fields[k] = table.fields[k]
    return dataclasses.replace(
        wanted, cache=table.cache, fields=tuple(fields), unparsed=table.unparsed,
        formats=table.formats,
        calculated_items=table.calculated_items,
        row_fields=tuple(map(to, wanted.row_fields)),
        column_fields=tuple(map(to, wanted.column_fields)),
        page_fields=tuple(dataclasses.replace(p, field=to(p.field)) for p in wanted.page_fields),
        data_fields=tuple(
            dataclasses.replace(d, field=to(d.field),
                                base_field=to(d.base_field) if d.base_field >= 0 else d.base_field)
            for d in wanted.data_fields),
        filters=tuple(dataclasses.replace(f, field=to(f.field)) for f in wanted.filters),
    )  # fmt: skip


def followed(table: PivotTable, plan: Regrouping) -> PivotTable:
    """Another table on the cache, over both, as Excel leaves it.

    Fields that group dates come before the dates they group, where those are on the rows or the
    columns, the coarsest first, and else on no axis; fields that group by hand on none. Where the
    fields of a grouping leave, the dates they grouped take the place of the first, if they are on
    no axis themselves.
    """
    placed = {*table.row_fields, *table.column_fields, *(p.field for p in table.page_fields)}

    def axis(fields: Sequence[int]) -> tuple[int, ...]:
        out: list[int] = []
        for k in fields:
            if k in plan.gone:
                base = _base(table.cache, k)
                if base is not None and base not in placed and base not in out:
                    out.append(base)
                continue
            mine = [j for j in plan.added if _ranges(plan.fields[j], k)]
            out += [*reversed(mine), k]
        return tuple(out)

    if any(p.field in plan.gone for p in table.page_fields):
        raise ValueError(f"pivot table {table.name!r} has a field of the grouping on its page "
                         "fields: take it off there first (not captured)")  # fmt: skip
    pages: tuple[PageField, ...] = table.page_fields
    filters: tuple[PivotFilter, ...] = tuple(
        f for f in table.filters if f.field not in plan.gone
    )  # fmt: skip
    return dataclasses.replace(
        table, row_fields=axis(table.row_fields), column_fields=axis(table.column_fields),
        page_fields=pages, filters=filters,
    )  # fmt: skip


def _ranges(field: CacheField, base: int) -> bool:
    g = field.group
    return g is not None and g.base == base and g.range is not None


def _base(cache: PivotCache, k: int) -> int | None:
    """The dates a field groups by periods; ``None`` for one that groups by hand."""
    g = cache.fields[k].group
    return g.base if g is not None and not g.discrete else None


def off_axis_items(group: FieldGroup, held: Sequence[PivotItem] = ()) -> tuple[PivotItem, ...]:
    """The items of a field grouping adds that is on no axis: every group, in order.

    By hand, the groups' names and the items left alone sorted as texts; by ranges as they run, or,
    but for months, as the field ``held`` them, new ones last (capture ``pivot_grouped_slicers``).
    """
    order = list(range(len(group.items)))
    places = {identity(i.value): k for k, i in enumerate(i for i in held if i.type == "data")}
    if places and group.range is not None and group.range.group_by != "months":
        order.sort(key=lambda k: places.get(identity(group.items[k]), len(places)))
    if group.discrete:
        order.sort(key=lambda k: str(group.items[k]).casefold())
    return tuple(PivotItem("data", k, group.items[k]) for k in order)


__all__ = [
    "Regrouping", "cache_after", "cache_over_both", "followed", "off_axis_items",
    "over_both", "planned", "renewed", "table_after", "table_over_both",
]  # fmt: skip
