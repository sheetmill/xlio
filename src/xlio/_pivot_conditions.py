"""The conditional formats of a pivot table's fields, kept as the table changes.

Excel writes such a rule twice: in the sheet, a ``<conditionalFormatting pivot="1">`` whose
``sqref`` is where it applies now (with a data bar, its Excel 2010 twin in the sheet's ``extLst``
too); and in the table's part, a ``<conditionalFormat>`` of the same ``priority`` whose pivot
areas say which of the table's values those are. The areas are those of the table's own formats
(``_pivot_formats``). Where the table is laid out anew, the areas stay and the ``sqref`` is
computed from them (captures ``pivot_conditions_made`` and ``pivot_conditions``).
"""

from __future__ import annotations

import dataclasses
import re
import xml.etree.ElementTree as ET
from collections.abc import Mapping, Sequence
from typing import NamedTuple

from xlio import _cf_write, _clear, ns
from xlio._extlist import add_entry, entry_span
from xlio._hooks import Stage
from xlio._pivot import PivotTable
from xlio._pivot_formats import PivotFormat, _area, _cells, _Grid, _local, remapped
from xlio._pivot_write import Layout, PivotRefresh

__all__ = [
    "Carried",
    "Condition",
    "Lifted",
    "added",
    "collapsed",
    "lifted",
    "placed",
    "read_conditions",
    "rectangles",
    "stage",
    "uncovered",
]

Cell = tuple[int, int]
Rectangle = tuple[int, int, int, int]


class Condition(NamedTuple):
    """A record of ``<conditionalFormats>``: its sheet rule's priority, and its areas."""

    priority: int
    areas: tuple[PivotFormat, ...]


def read_conditions(root: ET.Element) -> tuple[Condition, ...]:
    """The table part's ``<conditionalFormats>`` records.

    Raises:
        ValueError: A record of a shape not modeled (named in the message).
    """
    out: list[Condition] = []
    for held in (c for c in root if _local(c.tag) == "conditionalFormats"):
        for record in held:
            areas = []
            for child in record:
                if _local(child.tag) == "extLst":
                    continue
                if _local(child.tag) != "pivotAreas":
                    raise ValueError(f"a pivot table's conditional format with "
                                     f"<{_local(child.tag)}>")  # fmt: skip
                areas += [_area(None, a) for a in child]
            out.append(Condition(int(record.get("priority", "0")), tuple(areas)))
    return tuple(out)


def rectangles(cells: set[Cell]) -> list[Rectangle]:
    """The cells as rectangles: rows alike in their columns together, then each run of columns."""
    columns: dict[int, list[int]] = {}
    for r, c in sorted(cells):
        columns.setdefault(r, []).append(c)
    bands: list[tuple[int, int, list[int]]] = []
    for r, held in columns.items():
        if bands and bands[-1][1] == r - 1 and bands[-1][2] == held:
            bands[-1] = (bands[-1][0], r, held)
        else:
            bands.append((r, r, held))
    out: list[Rectangle] = []
    for top, bottom, held in bands:
        start = last = held[0]
        for c in held[1:]:
            if c != last + 1:
                out.append((top, start, bottom, last))
                start = c
            last = c
        out.append((top, start, bottom, last))
    return out


def placed(
    table: PivotTable, refresh: PivotRefresh, at: Layout, conditions: Sequence[Condition]
) -> dict[int, list[Rectangle] | None]:
    """Where each rule applies in the table laid out ``at``, by its priority.

    Its areas in their order, a cell two of them cover given by both; ``None`` for a rule that goes,
    an area of its naming only items gone. An area naming a field on the report filters covers
    nothing, but where it names the item chosen there (captures ``pivot_conditions``, cases
    ``*_filter``, and ``pivot_conditions_more``).
    """
    g = _Grid(table, refresh, at)
    out: dict[int, list[Rectangle] | None] = {}
    for condition in conditions:
        areas = [a for a in remapped(table, refresh, condition.areas) if a is not None]
        if len(areas) < len(condition.areas):
            out[condition.priority] = None
            continue
        seen: list[Rectangle] = []
        for area in areas:
            pages = [r for r in area.references if r.field in g.page_fields]
            if any(r.items is None or not g.page_matches(r) for r in pages):
                continue
            rest = tuple(r for r in area.references if r not in pages)
            # the values alone, as a normal area's
            kind = "normal" if area.kind == "data" else area.kind
            area = dataclasses.replace(area, kind=kind, references=rest)
            seen += rectangles(_cells(g, area))
        out[condition.priority] = seen
    return out


def collapsed(held: Mapping[int, Sequence[Rectangle] | None], at: Layout
              ) -> dict[int, list[Rectangle] | None]:  # fmt: skip
    """Where the rules apply while the table has no room to be drawn, ``#SPILL!`` in its one cell.

    That cell stands for the first of its values, as it would be drawn (``held``, ``at``): the rules
    on that one are there, the others nowhere (capture ``pivot_conditions_edges``, cases
    ``room_*``, both platforms).
    """
    r, c = at.top + at.data_row, at.left + at.data_column
    corner = (at.top, at.left, at.top, at.left)
    return {k: None if boxes is None else
            [corner] if any(b[0] <= r <= b[2] and b[1] <= c <= b[3] for b in boxes) else []
            for k, boxes in held.items()}  # fmt: skip


class Carried(NamedTuple):
    """What moves with a table: the cells it leaves, as a person cuts them, and how far."""

    box: Rectangle
    rows: int
    columns: int

    @property
    def to(self) -> Rectangle:
        """The cells it goes to."""
        return (self.box[0] + self.rows, self.box[1] + self.columns,
                self.box[2] + self.rows, self.box[3] + self.columns)  # fmt: skip

    def moved(self, boxes: Sequence[Rectangle]) -> list[Rectangle]:
        """What of a rule's ranges moves, where it goes."""
        out = []
        for box in boxes:
            top, left = max(box[0], self.box[0]), max(box[1], self.box[1])
            bottom, right = min(box[2], self.box[2]), min(box[3], self.box[3])
            if top <= bottom and left <= right:
                out.append((top + self.rows, left + self.columns,
                            bottom + self.rows, right + self.columns))  # fmt: skip
        return out

    def after(self, boxes: Sequence[Rectangle], leaves: bool, comes: bool) -> list[Rectangle]:
        """A rule's ranges after the move, on the sheet the table ``leaves``, ``comes`` to or both.

        The cells it goes to lose the rules they had (capture ``pivot_conditions_edges``).
        """
        out = list(boxes)
        if leaves:
            out = _clear.cut(out, self.box)
        if comes:
            out = _clear.cut(out, self.to)
        return out + (self.moved(boxes) if leaves and comes else [])


_P = rb"(?:[\w.-]+:)?"
_X14_FORMAT = re.compile(
    rb"<(" + _P + rb")conditionalFormatting\b[^>]*>.*?</\1conditionalFormatting>", re.S
)
_EMPTIED = re.compile(
    rb"<(" + _P + rb")ext\b[^>]*>\s*<(" + _P + rb")conditionalFormattings\b[^>]*>\s*"
    rb"</\2conditionalFormattings>\s*</\1ext>")  # fmt: skip


def _joined(element: bytes | None) -> bytes | None:
    """What is left of a rule's ranges, each joined to the one right under it, as Excel does."""

    def join(m: re.Match[bytes]) -> bytes:
        out: dict[int, Rectangle] = {}  # by their order, with where each ends and starts
        ends: dict[tuple[int, int, int], int] = {}
        starts: dict[tuple[int, int, int], int] = {}
        for k, ref in enumerate(m[2].decode().split()):
            box = _clear.parse_box(ref)
            if box is None:
                return m[0]
            top, left, bottom, right = box
            above = ends.pop((left, right, top - 1), None)
            if above is not None:
                top = out.pop(above)[0]
                starts.pop((left, right, top), None)
            below = starts.pop((left, right, bottom + 1), None)
            if below is not None:
                bottom = out.pop(below)[2]
                ends.pop((left, right, bottom), None)
            out[k] = (top, left, bottom, right)
            ends[left, right, bottom] = starts[left, right, top] = k
        return m[1] + " ".join(map(_clear.ref_of, out.values())).encode() + m[3]

    if element is None:
        return None
    element = re.sub(rb'(\ssqref=")([^"]*)(")', join, element, count=1)
    return re.sub(rb"(<xm:sqref>)([^<]*)(<)", join, element)


def uncovered(boxes: Sequence[Rectangle], values: Rectangle) -> list[Rectangle]:
    """A sheet's own rule's ranges as a table laid out with its ``values`` leaves them."""
    if not any(_clear._meets(b, values) for b in boxes):
        return list(boxes)
    left = _clear.cut(boxes, values)
    joined = _joined(b' sqref="%s"' % " ".join(map(_clear.ref_of, left)).encode())
    assert joined is not None
    held = [_clear.parse_box(r) for r in joined[8:-1].decode().split()]
    return [b for b in held if b is not None]


_ATTRIBUTE = re.compile(rb'\ssqref="([^"]*)"')
_ELEMENT = re.compile(rb"<(" + _P + rb")sqref>([^<]*)</\1sqref>")
_PIVOT = re.compile(rb'^<[^>]*\bpivot="(?:1|true)"')


def _carry(element: bytes, held: re.Pattern[bytes], moves: Sequence[Move]) -> bytes:
    """A rule of the sheet's own after tables came, left or moved; ``b""`` where nothing is left."""
    found = held.search(element)
    if found is None:
        return element
    boxes: list[Rectangle] = []
    for ref in found[held.groups].decode().split():
        box = _clear.parse_box(ref)
        if box is None:
            return element
        boxes.append(box)
    new = boxes
    for carried, leaves, comes in moves:
        new = carried.after(new, leaves, comes)
    if new == boxes:
        return element
    if not new:
        return b""
    text = " ".join(map(_clear.ref_of, new)).encode()
    joined = _joined(element[: found.start(held.groups)] + text + element[found.end(held.groups) :])
    assert joined is not None
    return joined


Move = tuple[Carried, bool, bool]
"""A table's move, whether it leaves this sheet, and whether it comes to it."""


class Lifted(NamedTuple):
    """The rules a table takes to another sheet, as written there."""

    rules: tuple[bytes, ...]  # <conditionalFormatting>, each in the source's order
    twins: tuple[bytes, ...]  # <x14:conditionalFormatting>
    priorities: Mapping[int, int]  # each rule's there, by its priority here


def lifted(
    data: bytes,
    areas: Mapping[int, Sequence[Rectangle] | None],
    carried: Carried,
    values: Rectangle | None,
) -> Lifted:
    """What goes with a table from its sheet, part ``data``, to another one.

    Its fields' rules, where ``areas`` says, and of the sheet's own rules the part of their ranges
    that lies in the cells moved. They take the priorities from 1 on in their order, before the
    rules of the sheet they come to (capture ``pivot_conditions_more``, case ``moved_over_rules``).
    One of the sheet's own that comes to lie on the table's ``values`` alone is marked as the
    table's, though its part does not name it (capture ``pivot_conditions_edges``, ``part_sheet``).
    """

    def own(element: bytes, boxes: Sequence[Rectangle]) -> bytes:
        if values is None or not all(
            values[0] <= b[0] and values[1] <= b[1] and b[2] <= values[2] and b[3] <= values[3]
            for b in boxes
        ):
            return element
        return re.sub(rb"^(<[^\s>]+)", rb'\1 pivot="1"', element, count=1)

    def there(boxes: str) -> list[Rectangle]:
        held = [_clear.parse_box(r) for r in boxes.split()]
        return carried.moved([b for b in held if b is not None])

    def number(element: bytes) -> list[int]:
        return [int(k) for k in re.findall(
            rb"<" + _P + rb'cfRule\b[^>]*?\spriority="(\d+)"', element)]  # fmt: skip

    tail = data[max(data.rfind(b"</sheetData>"), 0) :]
    cut = tail.find(b"extLst>", max(tail.rfind(b"</conditionalFormatting>"), 0))
    extension = tail[cut:] if cut >= 0 else b""
    ids: dict[bytes, int] = {}
    rules: list[bytes] = []
    for m in _X14_FORMAT.finditer(tail):
        if m[1].endswith(b"x14:"):
            continue
        numbers, found, mark = number(m[0]), _ATTRIBUTE.search(m[0]), False
        if _PIVOT.match(m[0]):
            if not numbers or (held := areas.get(numbers[0])) is None:
                continue
            boxes = list(held)
        else:
            boxes = there(found[1].decode()) if found is not None else []
            if not boxes:
                continue
            mark = True
        for link in re.findall(rb"<" + _P + rb"id>([^<]*)<", m[0]):
            ids[link.lower()] = numbers[0]
        bare = _ATTRIBUTE.sub(b"", m[0], count=1)
        rules.append(_with_sqref(own(bare, boxes) if mark else bare, boxes))
    twins: list[bytes] = []
    for m in _X14_FORMAT.finditer(extension):
        name = re.search(rb"<" + _P + rb'cfRule\b[^>]*?\sid="([^"]*)"', m[0])
        numbers, found = number(m[0]), _ELEMENT.search(m[0])
        priority, bare = ids.get(name[1].lower()) if name is not None else None, m[0]
        if _PIVOT.match(m[0]):
            priority = priority if priority is not None or not numbers else numbers[0]
            if priority is None or (held := areas.get(priority)) is None:
                continue
            boxes = list(held)
        else:
            boxes = there(found[2].decode()) if found is not None else []
            if not boxes:
                continue
            bare = own(bare, boxes)
        twins.append(_with_x14_sqref(_ELEMENT.sub(b"", bare), boxes))
    every = sorted({k for e in (*rules, *twins) for k in number(e)})
    places = {k: n for n, k in enumerate(every, 1)}

    def placed(element: bytes) -> bytes:
        return re.sub(rb"(<" + _P + rb'cfRule\b[^>]*?\spriority=")(\d+)"',
                      lambda r: r[1] + b'%d"' % places[int(r[2])], element)  # fmt: skip

    return Lifted(tuple(map(placed, rules)), tuple(map(placed, twins)), places)


def _with_sqref(element: bytes, boxes: Sequence[Rectangle]) -> bytes:
    """A ``<conditionalFormatting>`` without a range given ``boxes``, none left out."""
    if not boxes:
        return element
    head = re.match(rb"<[^>]*?(/?>)", element)
    assert head is not None
    text = " ".join(map(_clear.ref_of, boxes)).encode()
    return element[: head.start(1)] + b' sqref="%s"' % text + element[head.start(1) :]


def _with_x14_sqref(element: bytes, boxes: Sequence[Rectangle]) -> bytes:
    if not boxes:
        return element
    close = element.rindex(b"</")
    text = " ".join(map(_clear.ref_of, boxes)).encode()
    return element[:close] + b"<xm:sqref>%s</xm:sqref>" % text + element[close:]


def added(rules: Lifted, stored: int) -> Stage:
    """The hooks that write ``rules`` after a sheet's ``stored`` formats, theirs moved down."""
    count = len(rules.priorities)
    seen = [0, 0]  # its formats passed, and whether the new ones are written

    def tail() -> bytes:
        if seen[0] < stored or seen[1]:
            return b""
        seen[1] = 1
        return b"".join(rules.rules)

    def base(element: bytes, prefix: bytes) -> bytes | None:
        seen[0] += 1
        return _cf_write._bump(element, count) + tail()

    def insert(prefix: bytes) -> bytes:  # for a format that went, or for none at all
        seen[0] += 1
        return tail()

    uri = ns.EXT_CONDITIONAL_FORMATTINGS

    def extension(element: bytes, prefix: bytes) -> bytes | None:
        span = entry_span(element, uri)
        twins = b"".join(rules.twins)
        if span is None:
            if not twins:
                return None
            entry = (b'<%sext uri="%s" xmlns:x14="%s"><x14:conditionalFormattings>' % (
                         prefix, uri.encode(), _cf_write.X14.encode())
                     + twins + b"</x14:conditionalFormattings></%sext>" % prefix)  # fmt: skip
            return add_entry(element, prefix, uri, entry)
        entry = _cf_write._bump(element[span[0] : span[1]], count)
        close = entry.rfind(b"</x14:conditionalFormattings>")
        if close < 0 and twins:
            raise ValueError("the sheet's format extension is not as Excel writes it")
        if twins:
            entry = entry[:close] + twins + entry[close:]
        return element[: span[0]] + entry + element[span[1] :]

    hooks = {"conditionalFormatting": base, "extLst": extension}
    return hooks, {
        "conditionalFormatting": (_cf_write.AFTER, insert),
        "extLst": ((), lambda prefix: extension(b"", prefix) or b""),
    }


_LOOKS = re.compile(rb"<" + _P + rb'cfRule\b[^>]*?\stype="(?:colorScale|dataBar|iconSet)"')
_NUMBER = re.compile(rb"(<" + _P + rb'cfRule\b[^>]*?\spriority=")(\d+)"')


def _goes_last(element: bytes, moves: Sequence[Move]) -> bool:
    """Whether a rule under the place a table moves to, on its sheet, becomes the sheet's last.

    A color scale, data bar or icon set does, with the rules of its range, where it loses cells but
    neither spans the place's width and more of its rows, nor moves in part with the table
    (capture ``pivot_conditions_edges_order``). Not on another sheet.
    """
    held = _ATTRIBUTE.search(element)
    if held is None or _LOOKS.search(element) is None:
        return False
    boxes = [b for r in held[1].decode().split() if (b := _clear.parse_box(r)) is not None]
    for carried, leaves, comes in moves:
        to = carried.to
        if not (leaves and comes) or carried.moved(boxes):
            continue
        wider = [b[1] <= to[1] and b[3] >= to[3] and (b[1], b[3]) != (to[1], to[3]) for b in boxes]
        if any(_clear._meets(b, to) and not w for b, w in zip(boxes, wider, strict=True)):
            return True
    return False


def stage(
    areas: Mapping[int, Sequence[Rectangle] | None],
    values: Sequence[Rectangle] = (),
    moves: Sequence[Move] = (),
    last: tuple[int, int] = (0, 0),
) -> Stage:
    """The hooks that write where a sheet's rules apply after its pivot tables are laid out.

    ``areas``: a pivot table's rules by their priority, each where it applies now, ``None`` where it
    goes; one that applies nowhere stays, without its range. ``values``: where the tables' values
    are, which the sheet's other rules no longer cover. ``moves``: the tables that moved here or
    away (captures ``pivot_conditions`` and ``pivot_conditions_edges``). ``last``: how many
    ``<conditionalFormatting>`` the sheet holds, and its rules' last priority.
    """
    ids: dict[bytes, int] = {}  # the base rules' links to their twins, read as they pass
    plain, plain_x14 = _clear._cf_hook(values), _clear._ext_hook(values, ())

    seen, number, held_back = 0, last[1], list[bytes]()

    def base(element: bytes, prefix: bytes) -> bytes | None:
        nonlocal seen
        seen += 1
        out = one_base(element, prefix)
        if _PIVOT.match(element) is None and _goes_last(element, moves):
            held_back.append(element if out is None else out)
            out = b""
        if seen < last[0] or not held_back:
            return out

        def renumber(m: re.Match[bytes]) -> bytes:
            nonlocal number
            number += 1
            return m[1] + b'%d"' % number

        tail = b"".join(_NUMBER.sub(renumber, e) for e in held_back)
        return (element if out is None else out) + tail

    def one_base(element: bytes, prefix: bytes) -> bytes | None:
        head = re.match(rb"<[^>]*>", element)
        if head is None or _PIVOT.match(head[0]) is None:
            kept = _carry(element, _ATTRIBUTE, moves)
            cut = _joined(plain(kept, prefix)) if values and kept else None
            return cut if cut is not None else kept if kept != element else None
        found = re.search(rb"<" + _P + rb'cfRule\b[^>]*?\spriority="(\d+)"', element)
        if found is None or int(found[1]) not in areas:
            return None
        for link in re.findall(rb"<" + _P + rb"id>([^<]*)<", element):
            ids[link.lower()] = int(found[1])
        sqref = areas[int(found[1])]
        if sqref is None:
            return b""
        return _with_sqref(_ATTRIBUTE.sub(b"", element, count=1), sqref)

    def twin(m: re.Match[bytes]) -> bytes:
        rule = re.search(rb"<" + _P + rb"cfRule\b[^>]*>", m[0])
        if rule is None:
            return m[0]
        own = re.search(rb'\sid="([^"]*)"', rule[0])
        number = re.search(rb'\spriority="(\d+)"', rule[0])
        priority = ids.get(own[1].lower()) if own is not None else None
        if priority is None and number is not None and int(number[1]) in areas:
            priority = int(number[1])  # a rule of Excel 2010 alone
        if priority is None:
            return m[0]
        sqref = areas[priority]
        if sqref is None:
            return b""
        return _with_x14_sqref(_ELEMENT.sub(b"", m[0]), sqref)

    def extension(element: bytes, prefix: bytes) -> bytes | None:
        if b"conditionalFormattings" not in element:
            return None

        def one(m: re.Match[bytes]) -> bytes:
            if _PIVOT.match(m[0]):
                return twin(m)
            return _carry(m[0], _ELEMENT, moves)

        pivots = _X14_FORMAT.sub(one, element)
        if pivots != element:
            pivots = _EMPTIED.sub(b"", pivots)
            if not re.search(rb"<" + _P + rb"ext\b", pivots):
                return b""
        out = _joined(plain_x14(pivots, prefix)) if values else None
        return out if out is not None else pivots if pivots != element else None

    return {"conditionalFormatting": base, "extLst": extension}, {}
