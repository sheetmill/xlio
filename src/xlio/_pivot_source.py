"""A pivot table's fields rebuilt after its source changed its columns, or broke a grouping.

As Excel's refresh rebuilds them (capture ``pivot_source_change``, alike on both platforms): the
cache's fields become the source's columns in order, each matched to the old field of its name
whatever the case (the name taken as the source writes it); an old field no column names leaves
the table, with its place on an axis, its data field, its filters and grouping, its calculated
items and every format naming it (capture ``pivot_source_driven``); a column no old field names is a
new field on no axis. Every field index in the table and the cache is renumbered.

A grouping the source's values no longer fit goes the same way (:func:`broken_groupings`): the
fields it added leave, and the field they grouped stays only where it stood itself.
"""

from __future__ import annotations

import datetime
import re
from collections.abc import Callable, Collection, Mapping, Sequence
from xml.sax.saxutils import unescape

from xlio import _pivot_moves
from xlio._cells import unescape as x_unescape
from xlio._pivot import CacheValue, PivotCache
from xlio._pivot_write import _NEIGHBORS, identity
from xlio._write import attribute_escape

__all__ = [
    "broken_groupings",
    "field_map",
    "rebuilt_cache",
    "rebuilt_table",
    "repointed",
    "with_added",
]

_FIELD = re.compile(rb"<cacheField\b[^>]*?(?:/>|>.*?</cacheField>)", re.S)
_PIVOT_FIELD = re.compile(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", re.S)
_DATA = 4294967294  # a reference's field: the values field


def _esc(text: str) -> str:
    return attribute_escape(text)


def field_map(old: Sequence[str], new: Sequence[str]) -> list[int | None]:
    """Each new field's old index, matched by name whatever the case, or ``None``.

    Raises:
        ValueError: Two new fields of one name (Excel numbers a repeated header: the caller's
            names are the cache's).
    """
    if len({n.casefold() for n in new}) != len(new):  # the caller names them as the cache does
        raise ValueError("a source with two fields of one name: xlio.cache_field_names numbers "
                         "a header repeated as Excel does")  # fmt: skip
    index = {n.casefold(): k for k, n in reversed(list(enumerate(old)))}
    return [index.get(n.casefold()) for n in new]


def broken_groupings(
    cache: PivotCache, source: Mapping[int, Sequence[CacheValue]]
) -> frozenset[int]:
    """The source fields, by index, whose grouping a refresh removes.

    Grouped by ranges or periods, one whose values in ``source`` are of another class than those it
    was grouped over (:func:`_class`): anything joining numbers or dates alone, the blanks leaving
    one grouped with them, a text joining dates and blanks. Grouped by hand, one of dates alone
    that lost a date of a group (capture ``pivot_group_changes``).

    Raises:
        ValueError: A text, a logical or an error joining numbers grouped over blanks: Excel keeps
            the grouping and saves a file it does not open again. Values all of another kind than
            before, which was not captured.
    """
    out = set()
    for k, f in enumerate(cache.fields):
        group = f.group
        if group is None or (group.range is None and not group.discrete):
            continue
        base = k if group.base is None else group.base
        values = source.get(base)
        if values is None:
            continue
        if group.range is not None:
            old, new = _kinds(cache.fields[base].items), _kinds(values)
            if not old:  # a cache that does not list them: as grouped over one kind
                old = {"number" if group.range.group_by == "range" else "date"}
            if not new:
                continue
            if not (old & new) - {"blank"}:  # numbers all become dates, or dates numbers
                raise ValueError(
                    "a refresh in which every value of the grouped field "
                    f"{cache.fields[base].name!r} is of another kind than before (not captured)"
                )
            if _class(old) != _class(new) or _class(new) == "mixed":
                out.add(base)
            elif group.range.group_by == "range" and new & {"text", "other"}:
                raise ValueError(
                    "a refresh in which a text, a logical or an error joins the numbers of "
                    f"{cache.fields[base].name!r}, grouped over blanks: Excel saves such a table "
                    "in a file it does not open again"
                )
        elif _dates(cache.fields[base].items):
            now = {identity(v) for v in values}
            for value, g in zip(cache.fields[base].items, group.discrete, strict=False):
                named = 0 <= g < len(group.items) and isinstance(group.items[g], str)
                if named and identity(value) not in now:
                    out.add(base)
    return frozenset(out)


def _kinds(values: Sequence[CacheValue]) -> set[str]:
    def kind(v: CacheValue) -> str:
        if v is None:
            return "blank"
        if isinstance(v, datetime.datetime):
            return "date"
        if isinstance(v, bool) or not isinstance(v, (int, float, str)):
            return "other"  # a logical, an error
        return "text" if isinstance(v, str) else "number"

    return {kind(v) for v in values}


def _class(kinds: set[str]) -> str:
    """The class of a grouped column's values, which its grouping outlives a refresh within."""
    if "date" in kinds:
        others = kinds - {"date"}
        return "dates" if not others else "dates and blanks" if others == {"blank"} else "mixed"
    return "numbers" if kinds <= {"number"} else "numbers and others"


def _dates(values: Sequence[CacheValue]) -> bool:
    return all(isinstance(v, datetime.datetime) for v in values)


def with_added(
    cache: PivotCache, mapping: Sequence[int | None], broken: Collection[int] = ()
) -> list[int | None]:
    """``mapping`` with the fields grouping or a formula adds after the source's.

    Those that group a field the source lost go with it, through their parents' chain, as do those
    of a grouping of ``broken`` removed; one a formula makes stays, whatever its formula names
    (capture ``pivot_source_driven``).
    """
    kept = {k for k in mapping if k is not None} - set(broken)
    out = list(mapping)
    for k, f in enumerate(cache.fields):
        if f.database_field:
            continue
        base = f.group.base if f.group is not None else None
        if base is None or base in kept:
            out.append(k)
    return out


def rebuilt_cache(
    data: bytes,
    new: Sequence[str],
    mapping: Sequence[int | None],
    ungrouped: Collection[int] = (),
) -> bytes:
    """The cache definition with its fields rebuilt: kept ones renamed, new ones empty.

    ``mapping`` may go on past ``new``: the fields grouping or a formula adds
    (:func:`with_added`), as they are. A grouped field's base and parent, and a calculated
    item's field and references, are renumbered; the calculated items of a field that left go.
    ``ungrouped``: the old fields whose grouping goes.
    """
    moved = {k: j for j, k in enumerate(mapping) if k is not None}
    block = re.search(rb"<cacheFields\b[^>]*>(.*?)</cacheFields>", data, re.S)
    if block is None:
        raise ValueError("the pivot cache definition is not as Excel writes it")
    fields = [m[0] for m in _FIELD.finditer(block[1])]

    def group(m: re.Match[bytes]) -> bytes:
        k = int(m[3])
        return m[1] + m[2] + b'="%d"' % moved[k] if k in moved else m[1].rstrip()

    out = []
    for j, k in enumerate(mapping):
        if k is None:
            out.append(f'<cacheField name="{_esc(new[j])}" numFmtId="0"><sharedItems/>'
                       "</cacheField>".encode())  # fmt: skip
            continue
        field = fields[k]
        if j < len(new):
            head = re.search(rb'(<cacheField\b[^>]*?\bname=")[^"]*"', field)
            assert head is not None
            renamed = head[1] + _esc(new[j]).encode() + b'"'
            field = field[: head.start()] + renamed + field[head.end() :]
        if k in ungrouped:
            field = re.sub(rb"<fieldGroup\b[^>]*?(?:/>|>.*?</fieldGroup>)", b"", field, count=1,
                           flags=re.S)  # fmt: skip
        for attribute in (b"par", b"base"):
            field = re.sub(rb'(<fieldGroup\b[^>]*?\s)(%s)="(\d+)"' % attribute, group, field)
        out.append(field)
    body = b'<cacheFields count="%d">' % len(out) + b"".join(out) + b"</cacheFields>"
    lost = {f["name"] for k, f in enumerate(map(_attributes, fields)) if k not in moved}

    def formula(m: re.Match[bytes]) -> bytes:
        return m[1] + _esc(_unnamed(_text(m[2]), lost)).encode() + b'"'

    body = re.sub(rb'(<cacheField\b[^>]*?\sformula=")([^"]*)"', formula, body)
    data = data[: block.start()] + body + data[block.end() :]
    return _calculated_items(data, moved)


def _text(value: bytes) -> str:
    return x_unescape(unescape(value.decode(), {"&quot;": '"', "&apos;": "'"}))


def _attributes(field: bytes) -> dict[str, str]:
    head = re.match(rb"<cacheField\b[^>]*>", field)
    found = re.findall(rb'\s(\w+)="([^"]*)"', head[0]) if head is not None else []
    return {"name": "", **{k.decode(): _text(v) for k, v in found}}


def _unnamed(formula: str, lost: set[str]) -> str:
    """A calculated field's formula with ``#NAME?`` for each field the source lost."""
    gone = {n.casefold() for n in lost}

    def to(m: re.Match[str]) -> str:
        if m[0].startswith('"'):
            return m[0]
        name = m[0][1:-1].replace("''", "'") if m[0].startswith("'") else m[0]
        return "#NAME?" if name.casefold() in gone else m[0]

    return re.sub(r""""(?:[^"]|"")*"|'(?:[^']|'')*'|[^\W\d][\w.]*(?!\w|\()""", to, formula)


def _calculated_items(data: bytes, moved: dict[int, int]) -> bytes:
    """The cache's calculated items with the fields they are of and read renumbered."""
    m = re.search(rb"<calculatedItems\b[^>]*>(.*?)</calculatedItems>", data, re.S)
    if m is None:
        return data
    kept = []
    for item in re.findall(rb"<calculatedItem\b.*?</calculatedItem>", m[1], re.S):
        named = [int(x) for x in re.findall(rb'<reference\b[^>]*?\bfield="(\d+)"', item)]
        own = re.search(rb'<calculatedItem\b[^>]*?\bfield="(\d+)"', item)
        if any(f != _DATA and f not in moved for f in [*named, *([int(own[1])] if own else [])]):
            continue
        kept.append(_fields_moved(item, moved))
    new = b'<calculatedItems count="%d">' % len(kept) + b"".join(kept) + b"</calculatedItems>"
    return data[: m.start()] + (new if kept else b"") + data[m.end() :]


def _fields_moved(element: bytes, moved: dict[int, int]) -> bytes:
    """``element`` with the ``field`` of its area and its references renumbered."""

    def to(m: re.Match[bytes]) -> bytes:
        k = int(m[2])
        return m[1] + (m[2] if k == _DATA else b"%d" % moved[k]) + b'"'

    return re.sub(rb'(<(?:reference|pivotArea|calculatedItem)\b[^>]*?\bfield=")(\d+)"', to, element)


def rebuilt_table(
    data: bytes,
    mapping: Sequence[int | None],
    *,
    values_stay: bool = True,
    formats: Sequence[int] = (),
    ungrouped: bool = False,
) -> bytes:
    """The table definition with its fields rebuilt and every index renumbered.

    ``values_stay``: a data field leaving beside others is refused, where the caller does not
    write the values field's place anew. ``formats``: the source's fields' number formats, which
    a new one takes. ``ungrouped``: the fields that leave are those of a grouping removed.

    A field that left takes along its filters, its sort by values and the data fields shown
    relative to it, which become normal; a data field that left, the sorts and filters by its
    values (capture ``pivot_source_driven``).

    Raises:
        ValueError: A table whose rebuild was not captured: a field leaving the axis the values
            field is on, one data field left of several.
    """
    moved = {k: j for j, k in enumerate(mapping) if k is not None}
    block = re.search(rb"<pivotFields\b[^>]*>(.*?)</pivotFields>", data, re.S)
    if block is None:
        raise ValueError("the pivot table definition is not as Excel writes it")
    olds = [m[0] for m in _PIVOT_FIELD.finditer(block[1])]
    held = [int(m[1]) for m in re.finditer(rb'<dataField\b[^>]*?\bfld="(\d+)"', data)]
    places = {k: n for n, k in enumerate(k for k, f in enumerate(held) if f in moved)}
    olds = [_sorted_by(f, moved, places) for f in olds]
    fields = []
    for j, k in enumerate(mapping):
        code = formats[j] if j < len(formats) else 0
        made = b"<pivotField" + (b' numFmtId="%d"' % code if code else b"") + b' showAll="0"/>'
        fields.append(made if k is None else olds[k])
    body = b'<pivotFields count="%d">' % len(fields) + b"".join(fields) + b"</pivotFields>"
    data = data[: block.start()] + body + data[block.end() :]
    for tag in (b"rowFields", b"colFields"):
        m = re.search(rb"<%s\b[^>]*>(.*?)</%s>" % (tag, tag), data, re.S)
        if m is None:
            continue
        xs = [int(x) for x in re.findall(rb'<field x="(-?\d+)"/>', m[1])]
        kept = [x if x < 0 else moved[x] for x in xs if x < 0 or x in moved]
        last = ungrouped and xs[-1] == -2  # capture pivot_group_changes, values_rows
        if len(kept) != len(xs) and -2 in xs and not last:
            raise ValueError("a field leaving an axis beside the values field (not captured)")
        new = (b'<%s count="%d">' % (tag, len(kept))
               + b"".join(b'<field x="%d"/>' % x for x in kept) + b"</%s>" % tag)  # fmt: skip
        data = data[: m.start()] + (new if kept else b"") + data[m.end() :]
    data = _renumbered(data, b"pageFields", b"pageField", b"fld", moved)
    before = len(re.findall(rb"<dataField\b", data))
    data = _renumbered(data, b"dataFields", b"dataField", b"fld", moved)
    after = len(re.findall(rb"<dataField\b", data))
    if values_stay and after != before and after == 1:
        raise ValueError("a data field leaving beside one other (not captured)")
    if values_stay and after == 0 < before:  # no values field without them
        data = re.sub(rb'<(rowFields|colFields) count="\d+">(.*?)</\1>', _without_values, data,
                      flags=re.S)  # fmt: skip
        data = re.sub(rb'(<pivotTableDefinition\b[^>]*?)\sdataPosition="\d+"', rb"\1", data)
        data = re.sub(rb'(<pivotTableDefinition\b[^>]*?)\sdataOnRows="1"', rb"\1", data)
    data = re.sub(rb"<dataField\b[^>]*?(?:/>|>.*?</dataField>)", lambda m: _shown_as(m[0], moved),
                  data, flags=re.S)  # fmt: skip
    data = _filters(data, moved, places)
    return _formats(data, moved)


def _without_values(m: re.Match[bytes]) -> bytes:
    """An axis's fields without the values field, or nothing where it was alone."""
    xs = [x for x in re.findall(rb'<field x="(-?\d+)"/>', m[2]) if x != b"-2"]
    if not xs:
        return b""
    return (b'<%s count="%d">' % (m[1], len(xs)) + b"".join(b'<field x="%s"/>' % x for x in xs)
            + b"</%s>" % m[1])  # fmt: skip


def _sorted_by(field: bytes, moved: dict[int, int], places: dict[int, int]) -> bytes:
    """A pivot field with its sort by values renumbered, or gone with what it sorts by."""
    m = re.search(rb"<autoSortScope\b.*?</autoSortScope>", field, re.S)
    if m is None:
        return field
    scope = m[0]
    for ref in re.findall(rb"<reference\b.*?</reference>", scope, re.S):
        named = re.search(rb'\bfield="(\d+)"', ref)
        k = int(named[1]) if named else _DATA
        values = [int(x) for x in re.findall(rb'<x v="(\d+)"', ref)]
        if (k == _DATA and any(v not in places for v in values)) or (k != _DATA and k not in moved):
            head = field[: m.start()] + field[m.end() :]
            return re.sub(rb'(<pivotField\b[^>]*?)\ssortType="\w+"', rb"\1", head, count=1)
        if k == _DATA:
            new = re.sub(rb'<x v="(\d+)"', lambda v: b'<x v="%d"' % places[int(v[1])], ref)
            scope = scope.replace(ref, new, 1)
    return field[: m.start()] + _fields_moved(scope, moved) + field[m.end() :]


def repointed(
    data: bytes, moved: Callable[[int, int], int | None], counts: Mapping[int, int]
) -> bytes:
    """The table definition pointing at its items where the refresh leaves them.

    A value shown relative to an item follows it, and is shown normally once the item is dropped; a
    sort at an item keeps its position, and goes once past the end (capture ``pivot_items_gone``).
    ``moved``: an item's new position by its field and old one; ``counts``: the items of each field
    the refresh gives.
    """

    def shown(m: re.Match[bytes]) -> bytes:
        element = m[0]
        form = re.search(rb'\sshowDataAs="(\w+)"', element)
        base = re.search(rb'\sbaseField="(\d+)"', element)
        item = re.search(rb'\sbaseItem="(\d+)"', element)
        if form is None or base is None or form[1] not in _AT_ITEM:
            return element
        k, at = int(base[1]), int(item[1]) if item is not None else 0
        if k not in counts or at in _NEIGHBORS:
            return element
        new = moved(k, at)
        if new is None:
            element = element.replace(form[0], b"", 1)
            return re.sub(rb'\s(baseField|baseItem)="\d+"', rb' \1="0"', element)
        return re.sub(rb'\sbaseItem="\d+"', b' baseItem="%d"' % new, element, count=1)

    def sort(m: re.Match[bytes]) -> bytes:
        scope = re.search(rb"<autoSortScope\b.*?</autoSortScope>", m[0], re.S)
        at = (
            re.findall(rb'<reference field="(\d+)"[^>]*>\s*<x v="(\d+)"', scope[0]) if scope else []
        )
        if scope is None or all(int(v) < counts.get(int(f), int(v) + 1) for f, v in at):
            return m[0]
        head = m[0][: scope.start()] + m[0][scope.end() :]
        return re.sub(rb'(<pivotField\b[^>]*?)\ssortType="\w+"', rb"\1", head, count=1)

    data = _PIVOT_FIELD.sub(sort, data)
    return re.sub(rb"<dataField\b[^>]*>", shown, data)


_AT_ITEM = frozenset({b"difference", b"percent", b"percentDiff"})


def _shown_as(element: bytes, moved: dict[int, int]) -> bytes:
    """A data field with the field it is shown relative to renumbered, or shown normally."""
    base = re.search(rb'\sbaseField="(-?\d+)"', element)
    extended = re.search(rb'\bpivotShowAs="(\w+)"', element)
    shown = re.search(rb'\sshowDataAs="(\w+)"', element)
    if base is None or (shown is None and extended is None):
        return element
    form = (extended or shown)[1].decode()  # type: ignore[index]
    if form not in _RELATIVE:
        return element
    k = int(base[1])
    if k in moved:
        return element.replace(base[0], b' baseField="%d"' % moved[k], 1)
    if extended is not None:
        raise ValueError(f"a data field shown as {form} of a field the source lost (not captured)")
    element = re.sub(rb'\sshowDataAs="\w+"', b"", element, count=1)
    return re.sub(rb'\s(baseField|baseItem)="-?\d+"', rb' \1="0"', element)


_RELATIVE = frozenset({
    "difference", "percent", "percentDiff", "runTotal", "percentOfParent",
    "percentOfRunningTotal", "rankAscending", "rankDescending",
})  # fmt: skip
"""The forms of Show Values As relative to a base field."""


def _filters(data: bytes, moved: dict[int, int], places: dict[int, int]) -> bytes:
    """The table's filters renumbered; those of a field or by a data field that left gone."""
    m = re.search(rb"<filters\b[^>]*>(.*)</filters>", data, re.S)
    if m is None:
        return data
    kept = []
    for one in re.findall(rb"<filter\b.*?</filter>", m[1], re.S):
        head = re.match(rb"<filter\b[^>]*>", one)
        field = re.search(rb'\sfld="(\d+)"', one)
        assert head is not None
        assert field is not None
        measure = re.search(rb'\siMeasureFld="(\d+)"', head[0])
        if int(field[1]) not in moved or (measure and int(measure[1]) not in places):
            continue
        new = head[0].replace(field[0], b' fld="%d"' % moved[int(field[1])], 1)
        if measure:
            new = new.replace(measure[0], b' iMeasureFld="%d"' % places[int(measure[1])], 1)
        kept.append(new + one[head.end() :])
    body = b'<filters count="%d">' % len(kept) + b"".join(kept) + b"</filters>"
    return data[: m.start()] + (body if kept else b"") + data[m.end() :]


def _renumbered(data: bytes, block: bytes, tag: bytes, attr: bytes, moved: dict[int, int]) -> bytes:
    m = re.search(rb"<%s\b[^>]*>(.*?)</%s>" % (block, block), data, re.S)
    if m is None:
        return data
    items = re.findall(rb"<%s\b[^>]*?(?:/>|>.*?</%s>)" % (tag, tag), m[1], re.S)
    kept = []
    for item in items:
        k = int(re.search(rb'\b%s="(\d+)"' % attr, item)[1])  # type: ignore[index]
        if k in moved:
            kept.append(re.sub(rb'\b%s="\d+"' % attr, b'%s="%d"' % (attr, moved[k]), item,
                               count=1))  # fmt: skip
    new = b'<%s count="%d">' % (block, len(kept)) + b"".join(kept) + b"</%s>" % block
    return data[: m.start()] + (new if kept else b"") + data[m.end() :]


def _formats(data: bytes, moved: dict[int, int]) -> bytes:
    """The format records renumbered.

    A record naming a field that left is removed, the list too when none is left. Likewise the
    conditional formats of its fields.
    """

    def area(held: bytes) -> bytes | None:
        named = [int(x) for x in re.findall(rb'\bfield="(\d+)"', held)]
        return None if any(f != _DATA and f not in moved for f in named) else (
            _fields_moved(held, moved))  # fmt: skip

    data = _pivot_moves.conditions(data, area)
    m = re.search(rb"<formats\b[^>]*>(.*?)</formats>", data, re.S)
    if m is None:
        return data
    records = re.findall(rb"<format\b[^>]*?(?:/>|>.*?</format>)", m[1], re.S)
    kept = []
    for record in records:
        fields = [int(x) for x in re.findall(rb'<reference field="(\d+)"', record)]
        named = re.search(rb'<pivotArea\b[^>]*?\bfield="(\d+)"', record)
        if named is not None:
            fields.append(int(named[1]))
        if any(f != _DATA and f not in moved for f in fields):
            continue
        record = re.sub(
            rb'(<reference field=")(\d+)"',
            lambda r: (
                r[1] + (r[2] if int(r[2]) == _DATA else str(moved[int(r[2])]).encode()) + b'"'
            ),
            record,
        )
        record = re.sub(
            rb'(<pivotArea\b[^>]*?\bfield=")(\d+)"',
            lambda r: r[1] + str(moved[int(r[2])]).encode() + b'"',
            record,
            count=1,
        )
        kept.append(record)
    new = b'<formats count="%d">' % len(kept) + b"".join(kept) + b"</formats>"
    return data[: m.start()] + (new if kept else b"") + data[m.end() :]
