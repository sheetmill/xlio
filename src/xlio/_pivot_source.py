"""A pivot table's fields rebuilt after its source renamed a header or gained a column.

As Excel's refresh rebuilds them (capture ``pivot_source_change``, alike on both platforms): the
cache's fields become the source's columns in order, each matched to the old field of its name
whatever the case (the name taken as the source writes it); an old field no column names leaves
the table, with its place on an axis, its data field and every format naming it; a column no old
field names is a new field on no axis. Every field index in the table is renumbered.
"""

from __future__ import annotations

import re
from collections.abc import Sequence

__all__ = ["field_map", "rebuilt_cache", "rebuilt_table"]

_FIELD = re.compile(rb"<cacheField\b[^>]*?(?:/>|>.*?</cacheField>)", re.S)
_PIVOT_FIELD = re.compile(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", re.S)
_DATA = 4294967294  # a reference's field: the values field


def _esc(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;")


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


def rebuilt_cache(data: bytes, new: Sequence[str], mapping: Sequence[int | None]) -> bytes:
    """The cache definition with its fields rebuilt: kept ones renamed, new ones empty."""
    block = re.search(rb"<cacheFields\b[^>]*>(.*?)</cacheFields>", data, re.S)
    if block is None:
        raise ValueError("the pivot cache definition is not as Excel writes it")
    fields = [m[0] for m in _FIELD.finditer(block[1])]
    out = []
    for name, k in zip(new, mapping, strict=True):
        if k is None:
            out.append(f'<cacheField name="{_esc(name)}" numFmtId="0"><sharedItems/>'
                       "</cacheField>".encode())  # fmt: skip
        else:
            head = re.search(rb'(<cacheField\b[^>]*?\bname=")[^"]*"', fields[k])
            assert head is not None
            renamed = head[1] + _esc(name).encode() + b'"'
            out.append(fields[k][: head.start()] + renamed + fields[k][head.end() :])
    body = b'<cacheFields count="%d">' % len(out) + b"".join(out) + b"</cacheFields>"
    return data[: block.start()] + body + data[block.end() :]


def rebuilt_table(data: bytes, mapping: Sequence[int | None], *, values_stay: bool = True) -> bytes:
    """The table definition with its fields rebuilt and every index renumbered.

    ``values_stay``: a data field leaving beside others is refused, where the caller does not
    write the values field's place anew.

    Raises:
        ValueError: A table whose rebuild was not captured: a field removed beside the values
            field's place, a sort by values, a data field shown as another field's value, or
            calculated items naming a field.
    """
    moved = {k: j for j, k in enumerate(mapping) if k is not None}
    block = re.search(rb"<pivotFields\b[^>]*>(.*?)</pivotFields>", data, re.S)
    if block is None:
        raise ValueError("the pivot table definition is not as Excel writes it")
    olds = [m[0] for m in _PIVOT_FIELD.finditer(block[1])]
    if re.search(rb"<autoSortScope\b|<calculatedItems\b", data):
        raise ValueError("a pivot table sorted by values or with calculated items whose source "
                         "changed its fields (not captured)")  # fmt: skip
    fields = [olds[k] if k is not None else b'<pivotField showAll="0"/>' for k in mapping]
    body = b'<pivotFields count="%d">' % len(fields) + b"".join(fields) + b"</pivotFields>"
    data = data[: block.start()] + body + data[block.end() :]
    for tag in (b"rowFields", b"colFields"):
        m = re.search(rb"<%s\b[^>]*>(.*?)</%s>" % (tag, tag), data, re.S)
        if m is None:
            continue
        xs = [int(x) for x in re.findall(rb'<field x="(-?\d+)"/>', m[1])]
        kept = [x if x < 0 else moved[x] for x in xs if x < 0 or x in moved]
        if len(kept) != len(xs) and -2 in xs:
            raise ValueError("a field leaving an axis beside the values field (not captured)")
        new = (b'<%s count="%d">' % (tag, len(kept))
               + b"".join(b'<field x="%d"/>' % x for x in kept) + b"</%s>" % tag)  # fmt: skip
        data = data[: m.start()] + (new if kept else b"") + data[m.end() :]
    data = _renumbered(data, b"pageFields", b"pageField", b"fld", moved)
    before = len(re.findall(rb"<dataField\b", data))
    data = _renumbered(data, b"dataFields", b"dataField", b"fld", moved)
    if values_stay and 1 < before != len(re.findall(rb"<dataField\b", data)):
        raise ValueError("a data field leaving beside others (not captured)")
    for m in re.finditer(rb"<dataField\b[^>]*>", data):
        if b"showDataAs=" in m[0] or b"<extLst" in data[m.end() : m.end() + 20]:
            raise ValueError("a data field shown as another value whose source changed its "
                             "fields (not captured)")  # fmt: skip
    return _formats(data, moved)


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

    A record naming a field that left is removed, the list too when none is left.
    """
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
