"""Calculated fields and items of a pivot cache replaced, as Excel writes its dialogs' edits.

Both belong to the cache, so every pivot table on it changes: a field is one more field of each, an
item one more of its field's items (capture ``pivot_calc_edits``, Excel for Windows).
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence

from xlio._pivot import CacheValue, CalculatedItem, DataField, PivotTable
from xlio._pivot_source import rebuilt_table
from xlio._pivot_write import BuildFunction, _esc, _new_data_field_xml, data_field_names

_FIELD = re.compile(rb"<cacheField\b[^>]*?(?:/>|>.*?</cacheField>)", re.S)
_VALUES = -2
NEW_FIELD = (b'<pivotField%s dragToRow="0" dragToCol="0" dragToPage="0" showAll="0" '
             b'defaultSubtotal="0"/>')  # fmt: skip


def cache_with_fields(data: bytes, formulas: Mapping[str, str]) -> tuple[bytes, list[int | None]]:
    """The cache definition holding the calculated fields ``formulas`` names, and no other.

    Returns it with each field's old index, ``None`` for one added. A field kept keeps its place,
    its formula the one given; the added come last, in the order given.

    Raises:
        ValueError: A name another field has, or a field leaving before a grouping's.
    """
    block = re.search(rb"<cacheFields\b[^>]*>(.*?)</cacheFields>", data, re.S)
    if block is None:
        raise ValueError("the pivot cache definition is not as Excel writes it")
    wanted = {_esc(n).casefold(): (n, f.removeprefix("=")) for n, f in formulas.items()}
    if len(wanted) != len(formulas) or "" in wanted or not all(f for _, f in wanted.values()):
        raise ValueError("calculated fields need a name and a formula each, no two one name")
    out: list[bytes] = []
    mapping: list[int | None] = []
    left = False
    for k, m in enumerate(_FIELD.finditer(block[1])):
        head = re.match(rb"<cacheField\b[^>]*>", m[0])
        assert head is not None
        name = re.search(rb'\sname="([^"]*)"', head[0])
        key = name[1].decode().casefold() if name is not None else ""
        if re.search(rb"\sformula=", head[0]) is None:
            if key in wanted:
                raise ValueError(f"a calculated field named {wanted[key][0]!r}, as a field is")
            if left and b"<fieldGroup" in m[0]:
                raise ValueError("a calculated field leaving before the fields grouping adds (not "
                                 "captured)")  # fmt: skip
            out.append(m[0])
            mapping.append(k)
            continue
        given = wanted.pop(key, None)
        if given is None:
            left = True
            continue
        formula = f' formula="{_esc(given[1])}"'.encode()
        new = re.sub(rb'\sformula="[^"]*"', lambda _, f=formula: f, head[0])  # type: ignore[misc]
        out.append(new + m[0][head.end() :])
        mapping.append(k)
    for n, f in wanted.values():
        out.append(f'<cacheField name="{_esc(n)}" numFmtId="0" formula="{_esc(f)}" '
                   'databaseField="0"/>'.encode())  # fmt: skip
        mapping.append(None)
    body = b'<cacheFields count="%d">' % len(out) + b"".join(out) + b"</cacheFields>"
    return data[: block.start()] + body + data[block.end() :], mapping


def table_with_fields(
    data: bytes,
    table: PivotTable,
    mapping: Sequence[int | None],
    added: Sequence[DataField],
    names: Sequence[str],
    source: Mapping[str, Sequence[CacheValue]],
) -> bytes:
    """A table's definition with the cache's fields as :func:`cache_with_fields` leaves them.

    A field gone takes its data fields with it. ``added``: the data fields added last, by the new
    indexes of the fields ``names``. ``source``: the records' columns.

    Raises:
        ValueError: A data field added of another field than a new or a kept one, of a name
            taken, or a shape not captured.
    """
    kept = [d for d in table.data_fields if d.field in mapping]
    if len(kept) < len(table.data_fields):
        if any(f.data_field is not None for f in table.filters):
            raise ValueError("a data field leaving a pivot table filtered by values (not captured)")
        if len(kept) == 0 and not added:
            raise ValueError("a pivot table left without data fields (not captured)")
    if None in mapping[:-1] or len([k for k in mapping if k is not None]) < len(table.fields):
        gone = len([k for k in mapping if k is not None]) < len(table.fields)
        if gone:
            if re.search(rb"<autoSortScope\b", data):
                raise ValueError("a calculated field leaving a pivot table sorted by values (not "
                                 "captured)")  # fmt: skip
            new = [k for k in mapping if k is not None]
            data = rebuilt_table(data, new, values_stay=False)
    made = b""
    values = {d.field for d in added}
    for j, k in enumerate(mapping):
        if k is None:
            made += NEW_FIELD % (b' dataField="1"' if j in values else b"")
    if made:
        count = len(mapping)
        data = re.sub(rb'(<pivotFields\b[^>]*\scount=")\d+"', rb'\g<1>%d"' % count, data, count=1)
        data = data.replace(b"</pivotFields>", made + b"</pivotFields>", 1)
    if added:
        data = _with_data(data, table, kept, added, mapping, names, source)
    return _values_field(data, len(kept) + len(added))


def _with_data(
    data: bytes,
    table: PivotTable,
    kept: Sequence[DataField],
    added: Sequence[DataField],
    mapping: Sequence[int | None],
    names: Sequence[str],
    source: Mapping[str, Sequence[CacheValue]],
) -> bytes:
    columns = {**dict.fromkeys(names, ()), **source}  # a formula's field counts as numbers
    asked: list[tuple[str, BuildFunction]] = []
    for d in added:
        if not 0 <= d.field < len(names):
            raise ValueError(f"a data field of field {d.field}, which the cache lacks")
        asked.append((names[d.field], d.function))
    taken = {d.name.casefold() for d in kept} | {n.casefold() for n in names}
    out = b""
    for d, (name, function) in zip(added, asked, strict=True):
        own = d.name
        if not own:
            before = [(names[mapping.index(x.field)], x.function) for x in kept]
            own = data_field_names([*before, (name, function)], columns)[-1]
        if own.casefold() in taken:
            raise ValueError(f"a data field named {own!r}, a name the pivot table has")
        taken.add(own.casefold())
        shown = DataField(own, d.field, d.function, d.show_data_as, d.base_field, d.base_item,
                          d.number_format)  # fmt: skip
        out += _new_data_field_xml(shown).encode()
        head = re.compile(rb"<pivotField\b")  # a source field summarized again is one already
        places = list(head.finditer(data))
        at = places[d.field].end()
        end = data.index(b">", at)
        if b"dataField=" not in data[at:end]:
            axis = re.search(rb'\saxis="[^"]*"', data[at:end])
            at += axis.end() if axis is not None else 0
            data = data[:at] + b' dataField="1"' + data[at:]
    block = re.search(rb"<dataFields\b[^>]*>(.*?)</dataFields>", data, re.S)
    if block is not None:
        count = len(kept) + len(added)
        body = b'<dataFields count="%d">' % count + block[1] + out + b"</dataFields>"
        return data[: block.start()] + body + data[block.end() :]
    after = re.search(rb"<(?:formats|conditionalFormats|chartFormats|pivotHierarchies|"
                      rb"pivotTableStyleInfo|filters|extLst)\b|</pivotTableDefinition>",
                      data[data.index(b"</pivotFields>") :])  # fmt: skip
    if after is None:
        raise ValueError("the pivot table definition is not as Excel writes it")
    at = data.index(b"</pivotFields>") + after.start()
    whole = b'<dataFields count="%d">' % len(added) + out + b"</dataFields>"
    return data[:at] + whole + data[at:]


def _values_field(data: bytes, count: int) -> bytes:
    """The table's values field, on the columns, last, where it comes to have two data fields.

    Gone from its axis where it comes to have one.
    """
    entry = b'<field x="%d"/>' % _VALUES
    for tag in (b"rowFields", b"colFields"):
        block = re.search(rb"<%s\b[^>]*>(.*?)</%s>" % (tag, tag), data, re.S)
        if block is None or entry not in block[1]:
            continue
        if count > 1:
            return data
        left = block[1].replace(entry, b"")
        fields = left.count(b"<field ")
        new = b'<%s count="%d">' % (tag, fields) + left + b"</%s>" % tag if fields else b""
        data = re.sub(rb'(<pivotTableDefinition\b[^>]*?)\sdata(?:OnRows|Position)="[^"]*"', rb"\1",
                      data[: block.start()] + new + data[block.end() :])  # fmt: skip
        return data
    if count < 2:
        return data
    block = re.search(rb"<colFields\b[^>]*>(.*?)</colFields>", data, re.S)
    if block is not None:
        fields = block[1].count(b"<field ") + 1
        new = b'<colFields count="%d">' % fields + block[1] + entry + b"</colFields>"
        return data[: block.start()] + new + data[block.end() :]
    at = data.find(b"<colItems")
    if at < 0:
        raise ValueError("the pivot table definition is not as Excel writes it")
    return data[:at] + b'<colFields count="1">' + entry + b"</colFields>" + data[at:]


def cache_with_items(data: bytes, items: Sequence[CalculatedItem], fields: int) -> bytes:
    """The cache definition with ``items`` as its calculated items, in the solve order.

    Each one's place among its field's shared items is the refresh's to write.

    Raises:
        ValueError: A field the cache lacks, a name given twice, or no formula.
    """
    named = [(c.field, c.name.casefold()) for c in items]
    if len(set(named)) != len(named) or not all(c.name and c.formula for c in items):
        raise ValueError("calculated items need a name of their own and a formula")
    if any(not 0 <= c.field < fields for c in items):
        raise ValueError("a calculated item of a field the pivot cache lacks")
    body = "".join(
        f'<calculatedItem formula="{_esc(c.formula.removeprefix("="))}"><pivotArea cacheIndex="1" '
        f'outline="0" fieldPosition="0"><references count="1"><reference field="{c.field}" '
        'count="1"><x v="0"/></reference></references></pivotArea></calculatedItem>'
        for c in items
    )
    made = f'<calculatedItems count="{len(items)}">{body}</calculatedItems>' if items else ""
    block = re.search(rb"<calculatedItems\b[^>]*>.*?</calculatedItems>", data, re.S)
    if block is not None:
        return data[: block.start()] + made.encode() + data[block.end() :]
    start = data.index(b"</cacheFields>")
    after = re.search(rb"<(?:calculatedMembers|dimensions|measureGroups|maps|extLst)\b|"
                      rb"</pivotCacheDefinition>", data[start:])  # fmt: skip
    if after is None:
        raise ValueError("the pivot cache definition is not as Excel writes it")
    at = start + after.start()
    return data[:at] + made.encode() + data[at:]
