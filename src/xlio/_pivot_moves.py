"""A pivot table's own formats after its fields change places, as Excel rewrites their records.

A record (``<format>``) names fields, not axes, so most stay as they are when a field moves between
the rows, the columns and the page fields, leaves or returns, and as data fields are added or leave
(capture ``pivot_field_moves``). What changes is written here: the records that go with a field or a
place, the axis and the place of the field a record is named after, its grand total flags, and the
data fields' numbers.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Collection, Mapping, Sequence
from typing import NamedTuple

from xlio._pivot import PivotTable

__all__ = ["Places", "conditions", "dropped", "moved", "naming", "places", "with_rules", "without"]

_VALUES = -2
_DATA = 4294967294  # the values field in a reference

Attributes = dict[str, str]


class Places(NamedTuple):
    """Where a table's fields stand, by index: the values field is ``-2``."""

    rows: tuple[int, ...]
    columns: tuple[int, ...]
    pages: tuple[int, ...]
    data: int  # how many data fields

    def of(self, field: int) -> tuple[str, int] | None:
        """A field's axis and its place there."""
        for axis, fields in self.axes().items():
            if field in fields:
                return axis, fields.index(field)
        return None

    def axes(self) -> dict[str, tuple[int, ...]]:
        return {"axisRow": self.rows, "axisCol": self.columns, "axisPage": self.pages}


def places(table: PivotTable) -> Places:
    """Where the fields of ``table`` stand."""
    pages = tuple(p.field for p in table.page_fields)
    return Places(table.row_fields, table.column_fields, pages, len(table.data_fields))


class _Reference(NamedTuple):
    field: int
    attributes: Attributes
    items: tuple[int, ...]
    raw: bytes


class _Area(NamedTuple):
    attributes: Attributes
    references: tuple[_Reference, ...]


_ATTRIBUTE = re.compile(rb'\s([\w:]+)="([^"]*)"')
_REFERENCE = re.compile(rb"<reference\b([^>]*?)(?:/>|>(.*?)</reference>)", re.S)


def _attributes(head: bytes) -> Attributes:
    return {m[1].decode(): m[2].decode() for m in _ATTRIBUTE.finditer(head)}


def _read(record: bytes) -> _Area:
    head = re.search(rb"<pivotArea\b([^>]*)>", record)
    if head is None:
        raise ValueError("a pivot format without its area")
    references = []
    for m in _REFERENCE.finditer(record):
        attributes = _attributes(m[1])
        field = int(attributes.get("field", _DATA))
        items = tuple(int(x) for x in re.findall(rb'<x\b[^>]*?\bv="(\d+)"', m[2] or b""))
        references.append(_Reference(_VALUES if field in (_VALUES, _DATA) else field, attributes,
                                     items, m[0]))  # fmt: skip
    return _Area(_attributes(head[1].removesuffix(b"/")), tuple(references))


def _turned(offset: str) -> str:
    """An offset inside a label's cells with its columns and rows changed over.

    ``IV1`` (the last column of the old grid, the first row) is ``A256``, and back.
    """

    def one(cell: str) -> str:
        found = re.fullmatch(r"([A-Z]+)(\d+)", cell)
        if found is None:
            raise ValueError(f"a pivot format with the offset {offset!r}")
        column, letters = 0, ""
        for c in found[1]:
            column = column * 26 + ord(c) - 64
        n = int(found[2])
        while n:
            n, k = divmod(n - 1, 26)
            letters = chr(65 + k) + letters
        return f"{letters}{column}"

    return ":".join(one(a) for a in offset.split(":"))


def _named(area: _Area, before: Places, after: Places) -> None:
    """The attributes of a record named after a field, written for the field's new place."""
    at = area.attributes
    if "field" not in at:
        return
    field = int(at["field"])
    field = _VALUES if field == _DATA else field
    old, new = before.of(field), after.of(field)
    if new is None:
        if old is None:
            return
        at.pop("axis", None)  # it stays, on no axis
        at.pop("fieldPosition", None)
        for name, fields in (("grandRow", after.rows), ("grandCol", after.columns)):
            if not any(k >= 0 for k in fields):  # with the axis's grand total line gone
                at.pop(name, None)
        if field == _VALUES and after.data:  # the one data field's own name
            at["axis"], at["fieldPosition"] = "axisValues", "0"
        return
    axis, place = new
    at["axis"], at["fieldPosition"] = axis, str(place)
    if at.get("type") == "button":
        return
    label = at.get("labelOnly") == "1"
    own, other = ("grandRow", "grandCol") if axis == "axisRow" else ("grandCol", "grandRow")
    across = after.columns if axis == "axisRow" else after.rows
    if old is not None and {old[0], axis} == {"axisRow", "axisCol"}:
        # the flags turn with the field: its own axis's grand total line, or else the other axis's,
        # unless that axis holds the values field alone
        if at.pop(other, None):
            at[own] = "1"
        else:
            at.pop(own, None)
            if not label and across != (_VALUES,):
                at[other] = "1"
    else:  # a flag goes with the line, as an axis comes to hold the values field alone
        for name, side, was, now in (
            ("grandCol", "axisCol", before.columns, after.columns),
            ("grandRow", "axisRow", before.rows, after.rows),
        ):
            if side != axis and at.get(name) == "1" and now == (_VALUES,) != was:
                at.pop(name)


def _offset_kept(area: _Area, before: Places, after: Places) -> bool:
    """Whether a label's record of some of its cells stays, its offset turned with its fields.

    It goes where a field it references changes its place on its axis or goes to the page fields;
    one that changes axis is put last there, and keeps it where it is last still.
    """
    at = area.attributes
    kept = True
    for ref in area.references:
        old, new = before.of(ref.field), after.of(ref.field)
        if new is None or old is None:
            kept = kept and not (ref.field == _VALUES and old is not None)
        elif new[0] == old[0]:
            kept = kept and new[1] == old[1]
        elif new[0] == "axisPage":
            kept = False
        else:
            kept = kept and new[1] == len(after.axes()[new[0]]) - 1
            if ref.attributes.get("selected", "1") == "1":
                at["offset"] = _turned(at["offset"])
    return kept


def _moved(
    record: bytes, before: Places, after: Places, data: Mapping[int, int | None]
) -> bytes | None:
    """A record after the change, or ``None`` where it goes."""
    area = _read(record)
    references = []
    for ref in area.references:
        if ref.field == _VALUES and ref.items:
            items = [n for x in ref.items if (n := data.get(x)) is not None]
            if not items:  # its data fields all left
                return None
            if tuple(items) != ref.items:
                body = b"".join(b'<x v="%d"/>' % x for x in items)
                head = re.match(rb"<reference\b[^>]*>", ref.raw)
                assert head is not None
                start = re.sub(rb'\scount="\d+"', b' count="%d"' % len(items), head[0])
                ref = ref._replace(items=tuple(items), raw=start + body + b"</reference>")
        elif ref.field != _VALUES and before.of(ref.field) and not after.of(ref.field):
            return None  # of a field that left the table
        references.append(ref)
    held = dict(area.attributes)
    _named(area, before, after)
    label = area.attributes.get("labelOnly") == "1"
    if (
        label
        and "offset" in held
        and references
        and not _offset_kept(_Area(area.attributes, tuple(references)), before, after)
    ):
        return None
    for old, new in zip(area.references, references, strict=True):
        if new.raw != old.raw:
            record = record.replace(old.raw, new.raw, 1)
    if area.attributes != held:
        record = _with_area(record, area.attributes)
    return record


_AREA_ORDER = ("field", "type", "dataOnly", "labelOnly", "grandRow", "grandCol", "cacheIndex",
               "outline", "offset", "collapsedLevelsAreSubtotals", "axis",
               "fieldPosition")  # fmt: skip


def _with_area(record: bytes, attributes: Attributes) -> bytes:
    ordered = sorted(attributes, key=lambda n: _AREA_ORDER.index(n) if n in _AREA_ORDER else 99)
    made = "".join(f' {n}="{attributes[n]}"' for n in ordered).encode()
    return re.sub(rb"(<pivotArea\b)[^>]*?(/?>)", lambda m: m[1] + made + m[2], record, count=1)


def _records(data: bytes) -> tuple[re.Match[bytes], list[bytes]] | None:
    found = re.search(rb"<formats\b[^>]*>(.*?)</formats>", data, re.S)
    if found is None:
        return None
    return found, re.findall(rb"<format\b[^>]*?(?:/>|>.*?</format>)", found[1], re.S)


def moved(data: bytes, before: Places, after: Places, numbers: Mapping[int, int | None]) -> bytes:
    """The definition ``data`` with its ``<formats>`` as Excel rewrites them.

    ``numbers``: each data field's number after the change by its number before, ``None`` one that
    left.
    """
    data = conditions(data, lambda area: _moved(area, before, after, numbers))
    held = _records(data)
    if held is None:
        return data
    found, records = held
    made = [r for record in records if (r := _moved(record, before, after, numbers)) is not None]
    if made == records:
        return data
    body = b'<formats count="%d">' % len(made) + b"".join(made) + b"</formats>" if made else b""
    return data[: found.start()] + body + data[found.end() :]


_CONDITIONS = re.compile(rb"<conditionalFormats\b[^>]*>(.*?)</conditionalFormats>", re.S)


_CONDITION = re.compile(rb"<conditionalFormat\b.*?</conditionalFormat>", re.S)


def _areas(record: bytes) -> list[bytes]:
    return re.findall(rb"<pivotArea\b[^>]*/>|<pivotArea\b.*?</pivotArea>", record, re.S)


def conditions(
    data: bytes,
    change: Callable[[bytes], bytes | None],
    turned: bool = False,
    priorities: Mapping[int, int] = {},
) -> bytes:
    """The definition ``data`` with ``change`` made to each area of its conditional formats.

    A rule one of whose areas goes (``None``) goes with it. ``turned``: the list written the other
    way round, as Excel writes it at each save (capture ``pivot_conditions``). ``priorities``:
    the rules' new ones, by their old.
    """
    found = _CONDITIONS.search(data)
    if found is None:
        return data
    made = []

    def number(m: re.Match[bytes]) -> bytes:
        k = int(m[2])
        return m[1] + b'%d"' % priorities.get(k, k)

    for record in _CONDITION.findall(found[1]):
        new = [change(a) for a in _areas(record)]
        if None in new:
            continue
        record = re.sub(rb'(<conditionalFormat\b[^>]*?\spriority=")(\d+)"', number, record, count=1)
        body = b'<pivotAreas count="%d">' % len(new) + b"".join(a or b"" for a in new)
        made.append(re.sub(rb"<pivotAreas\b.*</pivotAreas>",
                           lambda _, body=body: body + b"</pivotAreas>",  # type: ignore[misc]
                           record, count=1, flags=re.S))  # fmt: skip
    if turned:
        made.reverse()
    block = b'<conditionalFormats count="%d">' % len(made) + b"".join(made)
    return (data[: found.start()] + (block + b"</conditionalFormats>" if made else b"")
            + data[found.end() :])  # fmt: skip


_CLOSED = re.compile(rb"</(?:location|pivotFields|rowFields|rowItems|colFields|colItems|pageFields|"
                     rb"dataFields|formats)>")  # fmt: skip
_AFTER = re.compile(rb"<(?:chartFormats|pivotHierarchies|pivotTableStyleInfo|filters|"
                    rb"rowHierarchiesUsage|colHierarchiesUsage|extLst)\b|"
                    rb"</pivotTableDefinition>")  # fmt: skip


def with_rules(data: bytes, rules: Mapping[int, Sequence[bytes] | None]) -> bytes:
    """The definition ``data`` with the conditional formats ``rules`` gives, by their priority.

    Each its areas, as Excel's dialog writes them for selected cells; ``None``: its record goes. One
    there keeps its place and loses its ``scope``, the others go last, in their order (Excel's
    dialog and Clear Rules: ``tests/captures/windows/pivot_conditions_selected_1.tsv`` to
    ``_4.tsv``).

    Raises:
        ValueError: A definition spelled with another default namespace.
    """
    if not rules:
        return data
    found = _CONDITIONS.search(data)
    made, left = [], dict(rules)
    for record in _CONDITION.findall(found[1]) if found is not None else ():
        number = re.search(rb'^<conditionalFormat\b[^>]*?\spriority="(\d+)"', record)
        if number is None or int(number[1]) not in rules:
            made.append(record)
            continue
        areas = left.pop(int(number[1]), None)
        if areas is None:
            continue
        head = re.match(rb"<conditionalFormat\b[^>]*>", record)
        assert head is not None
        record = re.sub(rb'\sscope="[^"]*"', b"", head[0]) + record[head.end() :]
        body = _pivot_areas(areas)
        made.append(re.sub(rb"<pivotAreas\b.*</pivotAreas>", lambda _, body=body: body,  # type: ignore[misc]
                           record, count=1, flags=re.S))  # fmt: skip
    made += [b'<conditionalFormat priority="%d">' % k + _pivot_areas(v) + b"</conditionalFormat>"
             for k, v in left.items() if v is not None]  # fmt: skip
    block = (b'<conditionalFormats count="%d">' % len(made) + b"".join(made)
             + b"</conditionalFormats>" if made else b"")  # fmt: skip
    if found is not None:
        return data[: found.start()] + block + data[found.end() :]
    data = re.sub(rb"<conditionalFormats\b[^>]*/>", b"", data)
    start = max((m.end() for m in _CLOSED.finditer(data)), default=0)
    at = _AFTER.search(data, start)
    if at is None or not re.search(rb"<pivotTableDefinition\b", data[:4096]):
        raise ValueError("a pivot table's part spelled with another default namespace, as no "
                         "program is known to write it")  # fmt: skip
    return data[: at.start()] + block + data[at.start() :]


def _pivot_areas(areas: Sequence[bytes]) -> bytes:
    return b'<pivotAreas count="%d">' % len(areas) + b"".join(areas) + b"</pivotAreas>"


def without(data: bytes, fields: Collection[int]) -> bytes:
    """The definition ``data`` without the format records referencing any of ``fields``.

    One only named after such a field, its button's, stays (capture ``pivot_regroup``).
    """

    def kept(area: bytes) -> bytes | None:
        return None if any(x.field in fields for x in _read(area).references) else area

    data = conditions(data, kept)
    held = _records(data)
    if held is None:
        return data
    found, records = held
    made = [r for r in records if not any(x.field in fields for x in _read(r).references)]
    if len(made) == len(records):
        return data
    body = b'<formats count="%d">' % len(made) + b"".join(made) + b"</formats>" if made else b""
    return data[: found.start()] + body + data[found.end() :]


def _every(data: bytes) -> list[list[bytes]]:
    """Each record's areas: the table's formats, then the conditional formats of its fields."""
    held = _records(data)
    out = [[r] for r in (held[1] if held is not None else ())]
    found = _CONDITIONS.search(data)
    if found is not None:
        out += [_areas(r) for r in _CONDITION.findall(found[1])]
    return out


def _told(areas: Sequence[bytes]) -> Sequence[int]:
    """The fields a record names, over its areas, each once."""
    return tuple(dict.fromkeys(k for a in areas for k in _fields(_read(a))))


def naming(data: bytes, fields: Collection[int]) -> list[Sequence[int]]:
    """The records :func:`without` leaves out, each as the fields it names, by index, in order.

    The table's formats, then the conditional formats of its fields.
    """
    return [_told(areas) for areas in _every(data)
            if any(x.field in fields for a in areas for x in _read(a).references)]  # fmt: skip


def _fields(area: _Area) -> tuple[int, ...]:
    """The fields a record names, its own first, each once; the values field ``-2``."""
    named = [int(area.attributes["field"])] if "field" in area.attributes else []
    every = [_VALUES if k == _DATA else k for k in (*named, *(r.field for r in area.references))]
    return tuple(dict.fromkeys(every))


def dropped(
    data: bytes, before: Places, after: Places, numbers: Mapping[int, int | None]
) -> list[Sequence[int]]:
    """The records :func:`moved` leaves out, as :func:`naming` gives them."""
    return [_told(areas) for areas in _every(data)
            if any(_moved(a, before, after, numbers) is None for a in areas)]  # fmt: skip
