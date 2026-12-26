"""A binary workbook's pivot tables and their caches as the XML an xlsx file holds.

A part is converted a record at a time: a cache's definition (:func:`cache_xml`), its records
(:func:`records_xml`), a pivot table (:func:`table_xml`). The areas that formats, sorts and
calculated items name (:class:`Areas`) also stand in a sheet's view, for what is selected.
"""

from __future__ import annotations

import datetime
import functools
import re
import struct
from collections.abc import Callable, Iterator, Sequence
from typing import ClassVar

from xlio._binary._convert import Converter, Read
from xlio._binary._filters import Filters
from xlio._binary._kinds import extension, opened, within
from xlio._binary._layout import cell_ranges
from xlio._binary._markup import HEAD, NAMESPACES, NotRead, attribute
from xlio._binary._records import Fields, stored
from xlio._binary._tokens import ERRORS, UnreadError
from xlio._package import PackageError

__all__ = [
    "Areas",
    "Part",
    "Selection",
    "Stream",
    "cache_xml",
    "field_forms",
    "records_xml",
    "table_xml",
]

Stream = Iterator[tuple[int, bytes]]
Again = Callable[[], Stream]
"""Gives a part's records once more, from the first."""
Name = Callable[[], str]
"""Writes a field or an item as a formula has it: only once the formula does name it."""
Formula = Callable[[bytes, bytes, Sequence[Name]], str]
"""A pivot formula's text, from its tokens, their data and the names they give by number."""

_NONE = 0xFFFFFFFF
_ALL_ITEMS = 0x1000FE  # a page field that shows every item, or several
_AT_ONCE = 512
_MOST_NAMES = 16_384 // 6  # a formula's most bytes, by those of a name in it
_FIRST = (datetime.datetime(1899, 12, 30), datetime.datetime(1904, 1, 1))
"""The day that serial numbers count from, by whether the workbook counts from 1904."""
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
# by the specification, not captured: the lines of a pivot table's rarer subtotals
_LINES = (
    "data", "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev",
    "stdDevP", "var", "varP", "grand", "blank",
)  # fmt: skip
"""What an item or a line of a pivot table is, by its number."""
_SUBTOTALS = (
    "defaultSubtotal", "sumSubtotal", "countASubtotal", "avgSubtotal", "maxSubtotal",
    "minSubtotal", "productSubtotal", "countSubtotal", "stdDevSubtotal", "stdDevPSubtotal",
    "varSubtotal", "varPSubtotal",
)  # fmt: skip
_FUNCTIONS = ("sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp",
              "var", "varp")  # fmt: skip
_SHOWN = (
    "normal", "difference", "percent", "percentDiff", "runTotal", "percentOfRow", "percentOfCol",
    "percentOfTotal", "index", "percentOfParentRow", "percentOfParentCol", "percentOfParent",
    "percentOfRunningTotal", "rankAscending", "rankDescending",
)  # fmt: skip
_AXES = {1: "axisRow", 2: "axisCol", 4: "axisPage", 8: "axisValues"}
_AREAS = ("none", "normal", "data", "all", "origin", "button", "topRight")
_GROUPS = ("range", "seconds", "minutes", "hours", "days", "months", "quarters", "years")
_RUNS = {1: 21, 2: 24, 16: 23, 32: 25}
"""The kind of item in a run of them -> the record that would hold one alone."""
_FILTERS = (
    "unknown", "count", "percent", "sum", "captionEqual", "captionNotEqual", "captionBeginsWith",
    "captionNotBeginsWith", "captionEndsWith", "captionNotEndsWith", "captionContains",
    "captionNotContains", "captionGreaterThan", "captionGreaterThanOrEqual", "captionLessThan",
    "captionLessThanOrEqual", "captionBetween", "captionNotBetween", "valueEqual",
    "valueNotEqual", "valueGreaterThan", "valueGreaterThanOrEqual", "valueLessThan",
    "valueLessThanOrEqual", "valueBetween", "valueNotBetween", "dateEqual", "dateOlderThan",
    "dateNewerThan", "dateBetween", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek",
    "lastWeek", "nextMonth", "thisMonth", "lastMonth", "nextQuarter", "thisQuarter",
    "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate",
    *(f"Q{k}" for k in range(1, 5)), *(f"M{k}" for k in range(1, 13)), "dateNotEqual",
    "dateOlderThanOrEqual", "dateNewerThanOrEqual", "dateNotBetween",
)  # fmt: skip


def _on(names: Sequence[tuple[bool | int, str]]) -> str:
    """Attributes that are set."""
    return "".join(f' {name}="1"' for on, name in names if on)


def _off(names: Sequence[tuple[bool | int, str]]) -> str:
    """Attributes that an xlsx file takes as set, for those that are not."""
    return "".join(f' {name}="0"' for on, name in names if not on)


def _text(name: str, text: str) -> str:
    return f' {name}="{attribute(text)}"'


def _count(f: Fields) -> str:
    return f' count="{f.u32()}"'


def _number(value: float, f: Fields) -> str:
    return stored(value, f.part, short=False)


def _moment(serial: float, part: str, first: datetime.datetime) -> str:
    """A date kept as a serial number, counted from ``first``, as the text an xlsx file has."""
    if not 0 <= serial < 2_957_004:  # to the end of 9999, from 1904 as well
        raise PackageError(f"{part}: a date outside Excel's years")
    seconds = round(serial * 86_400)
    return (first + datetime.timedelta(seconds=seconds)).isoformat()


def _date(f: Fields) -> str:
    year, month, day, hour, minute, second = struct.unpack("<HHBBBB", f.take(8))
    if day == 0:
        month, day, year = 12, 30, 1899
    try:
        return datetime.datetime(year, month, day, hour, minute, second).isoformat()
    except ValueError:
        raise PackageError(f"{f.part}: a date that does not exist") from None


def _value(kind: int, f: Fields) -> tuple[str, str]:
    """A value's element, from a record of its kind (20 to 25), and its attribute."""
    if kind == 20:
        return "m", ""
    if kind == 21:
        return "n", f' v="{_number(f.f64(), f)}"'
    if kind == 22:
        return "b", f' v="{int(bool(f.u8()))}"'
    if kind == 23:
        code = f.u8()
        if code not in ERRORS:
            raise PackageError(f"{f.part}: an item holds error {code}")
        return "e", f' v="{ERRORS[code]}"'
    if kind == 24:
        return "s", _text("v", f.text())
    return "d", f' v="{_date(f)}"'


class Areas(Converter):
    """The areas of a pivot table: what formats, sorts, calculated items and selections name."""

    PLACES: ClassVar[tuple[str, ...]] = ("",)
    """The lists an area may stand in."""
    AREA: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        249: (250, "references", ("area",)), 251: (252, "reference", ("references",)),
        382: (383, "index", ("reference",)),
    }  # fmt: skip

    def _areas(self) -> dict[int, Read]:
        """The readers of an area's records."""
        return {247: self._area, 249: self._references, 251: self._reference, 382: self._index}

    def _area(self, f: Fields) -> tuple[str, str]:
        field, kind, flags, place = f.i32(), f.u8(), f.u8(), f.u16()
        out = f' field="{field}"' if field != -1 else ""
        out += f' type="{self._one(_AREAS, kind, "area")}"' if kind != 1 else ""
        out += _off([(flags & 1, "dataOnly")])
        out += _on([(flags & 2, "labelOnly"), (flags & 4, "grandRow"), (flags & 8, "grandCol"),
                    (flags & 16, "cacheIndex")])  # fmt: skip
        out += _off([(flags & 32, "outline")])
        if flags & 64:
            out += f' offset="{cell_ranges(f, 1)[0]}"'
        out += _on([(flags & 128, "collapsedLevelsAreSubtotals")])
        axis = place & 15
        if axis:
            if axis not in _AXES:
                raise PackageError(f"{f.part}: an area on axis {axis}")
            out += f' axis="{_AXES[axis]}"'
        out += f' fieldPosition="{place >> 4 & 255}"'
        return f"<pivotArea{out}>", "</pivotArea>"

    def _references(self, f: Fields) -> tuple[str, str]:
        return f"<references{_count(f)}>", "</references>"

    def _reference(self, f: Fields) -> tuple[str, str]:
        field, count, kinds, more = f.u32(), f.u32(), f.u16(), f.u8()
        out = f' field="{field}"' if field != _NONE else ""
        out += f' count="{count}"' + _off([(more & 1, "selected")])
        out += _on([(kinds & 2 << k, name) for k, name in enumerate(_SUBTOTALS)])
        return f"<reference{out}>", "</reference>"

    def _index(self, f: Fields) -> tuple[str, str]:
        return f'<x v="{f.u32()}"/>', ""


class Selection(Areas):
    """What is selected of a pivot table, in a view of its sheet."""

    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        307: (308, "selection", ("",)), 247: (248, "area", ("selection",)), **Areas.AREA,
    }  # fmt: skip

    def __init__(self, part: str, out: NotRead) -> None:
        super().__init__(part, out)
        self._records = {307: self._selection, **self._areas()}

    # by the specification, not captured: what is selected of a pivot table
    def _selection(self, f: Fields) -> tuple[str, str]:
        pane, flags, axis = f.u32(), f.u8(), f.u8()
        level, start, least, most = f.u32(), f.u32(), f.u32(), f.u32()
        row, column, before, beside = f.u32(), f.u32(), f.u32(), f.u32()
        clicks = f.u16()
        link = f.text()
        panes = ("bottomRight", "topRight", "bottomLeft", "topLeft")
        out = f' pane="{self._one(panes, pane, "pane")}"' if pane != 3 else ""
        out += _on([(flags & 4, "showHeader"), (flags & 1, "label"), (flags & 2, "data"),
                    (flags & 8, "extendable")])  # fmt: skip
        if axis & 15:
            if axis & 15 not in _AXES:
                raise PackageError(f"{f.part}: a selection on axis {axis}")
            out += f' axis="{_AXES[axis & 15]}"'
        for name, value in (
            ("dimension", level), ("start", start), ("min", least), ("max", most),
            ("activeRow", row), ("activeCol", column), ("previousRow", before),
            ("previousCol", beside), ("click", clicks),
        ):  # fmt: skip
            out += f' {name}="{value}"' if value else ""
        out += _text("r:id", link) if link else ""
        return f"<pivotSelection{out}>", "</pivotSelection>"


class Part(Areas):
    """A part of its own: its records, and the extensions among them."""

    ROOT: ClassVar[str] = ""
    EXT: ClassVar[str] = "ext"
    """An extension's element, with the prefix the part has for its namespace."""
    IGNORED: ClassVar[frozenset[int]] = frozenset({37, 38, 3072})
    """Records nothing is said of: alternate content, and what tells one object from another."""
    LEFT: ClassVar[dict[int, tuple[str, int]]] = {}
    """What is not converted: a block's first record, the path it is listed at, its last record."""
    EXTENSIONS: ClassVar[dict[int, tuple[str, str]]] = {}
    """A later version's record that is converted: its extension's URI and namespaces."""

    def convert(self, stream: Stream) -> Iterator[str]:
        """The part's XML, its root's end included."""
        blocks = {**self.LEFT, 35: ("extLst", 36)}
        out = self._out
        inside: tuple[int, int, int] | None = None
        later = extended = listing = False
        pieces: list[str] = []
        for kind, data in stream:
            if inside is not None:
                inside = within(inside, kind)
                continue
            if kind in self.IGNORED:
                continue
            if later:
                later = False
                if kind not in self.EXTENSIONS:
                    inside = extension(kind, out)
                    continue
                uri, spaces = self.EXTENSIONS[kind]
                pieces.append("" if listing else "<extLst>")
                pieces.append(f'<{self.EXT} uri="{uri}" {spaces}>')
                listing = extended = True
            elif kind == 35 and not extended:
                pieces.append(self.settled())
                later = True
                continue
            elif kind == 36 and extended:
                pieces.append(f"</{self.EXT}>")
                extended = False
                continue
            elif listing and not extended:
                pieces.append("</extLst>")
                listing = False
            if kind in self.KINDS:
                pieces.append(self.take(kind, data))
            elif kind in blocks:
                inside = opened(blocks, kind, out)
            else:
                out.add("record")
            if len(pieces) >= _AT_ONCE:
                yield "".join(pieces)
                pieces.clear()
        if not self._ended or self._open or later or extended or inside is not None:
            raise PackageError(f"{self._part}: the part ends before what it holds does")
        yield "".join(pieces)

    _ended = False

    def settled(self) -> str:
        """What waits for its next record, before a later version's record."""
        return ""


class _Cache(Part):
    """A cache's definition."""

    ROOT = "pivotCacheDefinition"
    PLACES = ("item",)
    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        179: (180, "cache", ("",)), 185: (186, "source", ("cache",)),
        181: (182, "fields", ("cache",)), 183: (184, "field", ("fields",)),
        189: (190, "shared", ("field",)), 219: (220, "group", ("field",)),
        221: (222, "items", ("group",)), 225: (226, "discrete", ("group",)),
        253: (254, "names", ("field", "item")), 255: (256, "name", ("names",)),
        257: (258, "pairs", ("name",)), 259: (260, "pair", ("pairs",)),
        187: (188, "range", ("source",)), 191: (192, "run", ("shared", "items")),
        223: (224, "steps", ("group",)),
        207: (208, "consolidation", ("source",)), 209: (210, "pages", ("consolidation",)),
        211: (212, "page", ("pages",)), 213: (214, "page item", ("page",)),
        215: (216, "sets", ("consolidation",)), 217: (218, "set", ("sets",)),
        243: (244, "calculated", ("cache",)), 245: (246, "item", ("calculated",)),
        247: (248, "area", ("item",)), **Areas.AREA,
        1066: (1067, "x14", ("cache",)), 5111: (5112, "version", ("cache",)),
    }  # fmt: skip
    ITEMS: ClassVar[dict[int, tuple[str, ...]]] = {
        **dict.fromkeys(range(20, 26), ("shared", "items")),
        **dict.fromkeys(range(27, 33), ("shared",)), 26: ("discrete",), 5113: ("version",),
        5114: ("version",), 5153: ("cache",), 5132: ("cache",),
    }  # fmt: skip
    LEFT: ClassVar[dict[int, tuple[str, int]]] = {
        195: ("cacheHierarchies", 196), 269: ("kpis", 270), 431: ("calculatedMembers", 432),
        227: ("tupleCache", 228), 273: ("dimensions", 274),
    }  # fmt: skip
    EXTENSIONS: ClassVar[dict[int, tuple[str, str]]] = {
        1066: ("{725AE2AE-9491-48be-B2B4-4EB974FC3084}", f'xmlns:x14="{_X14}"'),
        5111: (
            "{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}",
            'xmlns:xxpvi="http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo"',
        ),
        5153: (
            "{F4336242-56EE-4DD3-A5F7-E900642BF6E9}",
            'xmlns:xlpdsc="http://schemas.microsoft.com/office/spreadsheetml/2026/'
            'pivotDataSourceClean"',
        ),
        5132: (
            "{DA1E1B2C-A1EE-400B-A0BD-712935E3C959}",
            'xmlns:xlpar="http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh"',
        ),
    }

    def __init__(
        self, part: str, out: NotRead, formula: Formula, again: Again, date1904: bool
    ) -> None:
        super().__init__(part, out)
        self._first = _FIRST[date1904]
        self._formula = formula
        self._again = again
        self._items: list[list[str]] | None = None  # each field's items, once a formula names one
        self._fields: list[str] = []  # each field's name
        self._names: list[Name] = []  # what a formula names by number
        self._tokens: tuple[bytes, bytes] | None = None  # the formula that waits for its names
        self._waiting: list[str] | None = None  # what follows a formula until its names are there
        self._records = {
            179: self._cache, 185: self._source, 181: self._field_list, 183: self._field,
            189: self._shared, 219: self._group, 221: self._group_items, 225: self._discrete,
            253: self._nothing, 255: self._name, 257: self._nothing, 259: self._pair,
            187: self._range, 191: self._run, 223: self._steps, 207: self._consolidated,
            209: self._pages, 211: self._page, 213: self._page_item, 215: self._sets,
            217: self._set, 243: self._calculated, 245: self._item,
            **{k: self._plain(k) for k in range(20, 26)},
            **{k: self._more(k) for k in range(27, 33)}, 26: self._place, 1066: self._x14,
            5111: self._version, 5113: self._required, 5114: self._last_used,
            5153: self._clean, 5132: self._refreshing, **self._areas(),
        }  # fmt: skip

    def take(self, kind: int, data: bytes) -> str:
        if self._waiting is not None:
            if kind in _NAMES:  # nothing to write: the formula they are for is not written yet
                super().take(kind, data)
                return ""
            if self.open == "field":  # a field's names come right after it
                text = self.settled() + super().take(kind, data)
                return text
            text = super().take(kind, data)
            if kind != 246:
                self._waiting.append(text)
                return ""
            return self.settled() + text
        text = super().take(kind, data)
        if kind == 180:
            self._ended = True
        return text

    def settled(self) -> str:
        """The element of the formula that waits, now that its names are there."""
        if self._waiting is None or self.open in ("names", "name", "pairs", "pair"):
            return ""
        assert self._tokens is not None
        before, after, *rest = self._waiting
        path = "cacheFields/cacheField" if self.open == "field" else "calculatedItems/item"
        try:
            formula = _text("formula", self._formula(*self._tokens, self._names))
        except UnreadError:
            self._out.add(f"{path}/formula")
            formula = ""
        self._waiting = self._tokens = None
        self._names = []
        return before + formula + after + "".join(rest)

    def _date(self, serial: float) -> str:
        return _moment(serial, self._part, self._first)

    def _nothing(self, f: Fields) -> tuple[str, str]:
        return "", ""

    # by the specification, not captured: the options of a cache of a data model or a database
    def _cache(self, f: Fields) -> tuple[str, str]:
        refreshed, least, created, flags = f.u8(), f.u8(), f.u8(), f.u8()
        ghosts, date, more, records = f.i32(), f.f64(), f.u8(), f.u32()
        who = f.text() if more & 1 else ""
        link = f.text() if more & 2 else ""
        out = _text("r:id", link) if link else ""
        out += _on([(flags & 2, "invalid")]) + _off([(flags & 1, "saveData")])
        out += _on([(flags & 4, "refreshOnLoad"), (flags & 8, "optimizeMemory")])
        out += _off([(flags & 16, "enableRefresh")])
        out += _text("refreshedBy", who) if who else ""
        out += f' refreshedDate="{stored(date, f.part)}"' if date else ""
        out += _on([(flags & 32, "backgroundQuery")])
        out += f' missingItemsLimit="{ghosts}"' if ghosts != -1 else ""
        out += f' createdVersion="{created}" refreshedVersion="{refreshed}"'
        out += f' minRefreshableVersion="{least}"' + (
            f' recordCount="{records}"' if link or records else ""
        )
        out += _on([(flags & 64, "upgradeOnRefresh"), (flags & 128, "tupleCache"),
                    (more & 4, "supportSubquery"), (more & 8, "supportAdvancedDrill")])  # fmt: skip
        return f"<{self.ROOT} {NAMESPACES}{out}>", ""

    # by the specification, not captured: a pivot cache of a connection or of scenarios
    def _source(self, f: Fields) -> tuple[str, str]:
        kind = self._one(("worksheet", "external", "consolidation", "scenario"), f.u32(), "source")
        link = f.u32()
        shown = f' connectionId="{link}"' if link else ""
        return f'<cacheSource type="{kind}"{shown}>', "</cacheSource>"

    def _range(self, f: Fields) -> tuple[str, str]:
        named, built_in, more = f.u8() & 1, f.u8() & 1, f.u8()
        sheet = _text("sheet", f.text()) if more & 2 else ""
        link = _text("r:id", f.text()) if more & 1 else ""
        return f"<worksheetSource{self._where(f, named, built_in)}{sheet}{link}/>", ""

    def _where(self, f: Fields, named: int, built_in: int) -> str:
        if not named:
            return f' ref="{cell_ranges(f, 1)[0]}"'
        return _text("name", ("_xlnm." if built_in else "") + f.text())

    def _consolidated(self, f: Fields) -> tuple[str, str]:
        return f"<consolidation{_off([(f.u16() & 1, 'autoPage')])}>", "</consolidation>"

    def _pages(self, f: Fields) -> tuple[str, str]:
        return f"<pages{_count(f)}>", "</pages>"

    def _page(self, f: Fields) -> tuple[str, str]:
        return f"<page{_count(f)}>", "</page>"

    def _page_item(self, f: Fields) -> tuple[str, str]:
        return f"<pageItem{_text('name', f.text())}/>", ""

    def _sets(self, f: Fields) -> tuple[str, str]:
        return f"<rangeSets{_count(f)}>", "</rangeSets>"

    def _set(self, f: Fields) -> tuple[str, str]:
        out = "".join(f' i{k}="{place}"' for k in range(1, 5) if (place := f.u32()) != _NONE)
        named, built_in, more = f.u8(), f.u8(), f.u8()
        sheet = _text("sheet", f.text()) if more & 2 else ""
        link = _text("r:id", f.text()) if more & 1 else ""
        return f"<rangeSet{out}{self._where(f, named, built_in)}{sheet}{link}/>", ""

    def _field_list(self, f: Fields) -> tuple[str, str]:
        return f"<cacheFields{_count(f)}>", "</cacheFields>"

    # by the specification, not captured: a cache's field in a data model or a database
    def _field(self, f: Fields) -> tuple[str, str]:
        flags, more, look, sql = f.u8(), f.u8(), f.u32(), f.i16()
        hierarchy, level, mapped = f.i32(), f.i32(), f.u32()
        name = f.text()
        caption = _text("caption", f.text()) if flags & 8 else ""
        self._fields.append(name)
        out = f"<cacheField{_text('name', name)}{caption}"
        out += _on([(flags & 1, "serverField")]) + _off([(not flags & 2, "uniqueList")])
        out += f' numFmtId="{look & 0xFFFF if look != _NONE else 0}"'
        after = f' sqlType="{sql}"' if sql else ""
        after += (f' hierarchy="{hierarchy}"' if hierarchy else "") + (
            f' level="{level}"' if level else ""
        )
        after += _off([(flags & 4, "databaseField")])
        after += f' mappingCount="{mapped}"' if mapped else ""
        after += _on([(flags & 16, "memberPropertyField")]) + ">"
        if more & 1:
            self._tokens = f.formula()
            self._waiting = [out, after]
            return "", "</cacheField>"
        return out + after, "</cacheField>"

    def _shared(self, f: Fields) -> tuple[str, str]:
        flags, count = f.u16(), f.u32()
        number, dated = flags & 0x40, flags & 0x04
        out = _off([(flags & 0x01, "containsSemiMixedTypes"), (flags & 0x02, "containsNonDate")])
        out += _on([(dated, "containsDate")]) + _off([(flags & 0x08, "containsString")])
        out += _on([(flags & 0x10, "containsBlank"), (flags & 0x20, "containsMixedTypes"),
                    (number, "containsNumber"), (flags & 0x80, "containsInteger")])  # fmt: skip
        if flags & 0x100:
            least, most = f.f64(), f.f64()
            if dated:
                out += f' minDate="{self._date(least)}" maxDate="{self._date(most)}"'
            else:
                out += f' minValue="{_number(least, f)}" maxValue="{_number(most, f)}"'
        out += f' count="{count}"' if count else ""
        out += _on([(flags & 0x200, "longText")])
        return f"<sharedItems{out}>", "</sharedItems>"

    def _plain(self, kind: int) -> Read:
        def read(f: Fields) -> tuple[str, str]:
            name, value = _value(kind, f)
            return f"<{name}{value}/>", ""

        return read

    # by the specification, not captured: a blank, a truth value or a date gone from the data
    def _more(self, kind: int) -> Read:
        """An item with more said of it: it is gone from the data, or calculated."""

        def read(f: Fields) -> tuple[str, str]:
            name, value = _value(kind - 7, f)
            flags = f.u16()
            caption = _text("c", f.text()) if flags & 4 else ""
            out = _on([(flags & 1, "u"), (flags & 2, "f")]) + caption
            return f"<{name}{value}{out}/>", ""

        return read

    def _run(self, f: Fields) -> tuple[str, str]:
        """Items of one kind, packed into one record."""
        kind, count = f.u16(), f.u32()
        if kind not in _RUNS:
            raise PackageError(f"{f.part}: items of kind {kind}")
        out = []
        for _ in range(count):  # a record that claims more than it holds ends the loop
            name, value = _value(_RUNS[kind], f)
            out.append(f"<{name}{value}/>")
        return "".join(out), ""

    def _place(self, f: Fields) -> tuple[str, str]:
        return f'<x v="{f.u32()}"/>', ""

    def _group(self, f: Fields) -> tuple[str, str]:
        parent, base = f.i32(), f.i32()
        out = f' par="{parent}"' if parent != -1 else ""
        return f"<fieldGroup{out}" + (f' base="{base}">' if base != -1 else ">"), "</fieldGroup>"

    def _group_items(self, f: Fields) -> tuple[str, str]:
        return f"<groupItems{_count(f)}>", "</groupItems>"

    def _discrete(self, f: Fields) -> tuple[str, str]:
        return f"<discretePr{_count(f)}>", "</discretePr>"

    def _steps(self, f: Fields) -> tuple[str, str]:
        by, flags = f.u8(), f.u8()
        first, last, step = f.f64(), f.f64(), f.f64()
        out = _off([(flags & 1, "autoStart"), (flags & 2, "autoEnd")])
        out += f' groupBy="{self._one(_GROUPS, by, "groups by")}"' if by else ""
        if flags & 4:
            out += f' startDate="{self._date(first)}" endDate="{self._date(last)}"'
        else:
            out += f' startNum="{_number(first, f)}" endNum="{_number(last, f)}"'
        out += f' groupInterval="{_number(step, f)}"' if step != 1 else ""
        return f"<rangePr{out}/>", ""

    def _name(self, f: Fields) -> tuple[str, str]:
        """A field a formula names, or the item its pair names."""
        if len(self._names) >= _MOST_NAMES:
            raise PackageError(f"{f.part}: a formula of more names than it can hold")
        field = f.i32()
        f.skip(1)
        flags = f.u8()
        if flags & 1:
            self._names.append(lambda: "#NAME?")
        elif field == -1:
            self._names.append(str)  # nothing: the pair that follows says it
        elif 0 <= field < len(self._fields):
            self._names.append(functools.partial(named, self._fields[field]))
        else:
            raise PackageError(f"{f.part}: a formula names field {field}, which there is not")
        return "", ""

    def _pair(self, f: Fields) -> tuple[str, str]:
        """An item a formula names: by its text, or by its place, counted from the item itself."""
        flags, field, place = f.u8(), f.i32(), f.i32()
        if not 0 <= field < len(self._fields) or not self._names:
            raise PackageError(f"{f.part}: a formula names an item of field {field}")
        if flags & 1:
            shown = f"{place:+d}" if flags & 2 else str(place + 1)
        else:  # an item of the cache's, not of a pivot table's as [MS-XLSB] 2.4.178 has it (capture
            # binary_pivots)
            if self._items is None:
                self._items = _item_names(self._again(), f.part)
            items = self._items[field] if field < len(self._items) else []
            if not 0 <= place < len(items):
                raise PackageError(f"{f.part}: a formula names item {place}, which there is not")
            shown = items[place]
        self._names[-1] = functools.partial(_item_of, self._fields[field], shown, not flags & 1)
        return "", ""

    def _calculated(self, f: Fields) -> tuple[str, str]:
        return f"<calculatedItems{_count(f)}>", "</calculatedItems>"

    def _item(self, f: Fields) -> tuple[str, str]:
        # a number before the formula, always -1, which [MS-XLSB] 2.4.124 does not have (capture
        # binary_pivots)
        f.skip(4)
        self._tokens = f.formula()
        self._waiting = ["<calculatedItem", ">"]
        return "", "</calculatedItem>"

    # by the specification, not captured: what a cache's data model supports
    def _x14(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        flags, number = f.u8(), f.i32()
        out = _on([(flags & 1, "slicerData")]) + (f' pivotCacheId="{number}"' if number else "")
        out += _on([(flags & 2, "supportSubqueryCalcMem"), (flags & 4, "supportSubqueryNonVisual"),
                    (flags & 8, "supportAddCalcMems")])  # fmt: skip
        return f"<x14:pivotCacheDefinition{out}/>", ""

    def _version(self, f: Fields) -> tuple[str, str]:
        return "<xxpvi:cacheVersionInfo>", "</xxpvi:cacheVersionInfo>"

    # by the specification, not captured: what a pivot cache needs of Excel
    def _required(self, f: Fields) -> tuple[str, str]:
        return _feature("requiredFeature", f)

    def _last_used(self, f: Fields) -> tuple[str, str]:
        return _feature("lastRefreshFeature", f)

    def _clean(self, f: Fields) -> tuple[str, str]:
        return f"<xlpdsc:dataSourceClean>{f.data[-1] & 1}</xlpdsc:dataSourceClean>", ""

    def _refreshing(self, f: Fields) -> tuple[str, str]:
        return f"<xlpar:autoRefresh>{f.data[-1] & 1}</xlpar:autoRefresh>", ""


def _item_of(field: str, item: str, quoting: bool) -> str:
    """An item as a formula names it, by its text or its place."""
    return f"{named(field)}[{named(item) if quoting else item}]"


def _item_names(stream: Stream, part: str) -> list[list[str]]:
    """The texts of the items of each of a cache's fields."""
    out: list[list[str]] = []
    shared = False

    def text(kind: int, f: Fields) -> str:
        return f.text() if kind == 24 else _value(kind, f)[1][4:-1]

    for kind, data in stream:
        f = Fields(data, part)
        if kind == 183:
            out.append([])
        elif kind in (189, 190):
            shared = kind == 189
        elif kind == 182:
            break
        elif not shared or not out:
            continue
        elif kind == 191:
            form, count = _RUNS[f.u16()], f.u32()
            for _ in range(count):
                out[-1].append(text(form, f))
        elif 20 <= kind <= 25:
            out[-1].append(text(kind, f))
        elif 27 <= kind <= 32:
            out[-1].append(text(kind - 7, f))
    return out


_NAMES = frozenset({253, 254, 255, 256, 257, 258, 259, 260})
_PLAIN = re.compile(r"[^\W\d][\w.]*")


def named(name: str) -> str:
    """A field's or an item's name as a pivot formula has it (capture ``binary_pivots``).

    In quotes unless it is made of letters, digits, underscores and periods and starts with no
    digit and no period (``a.b``, ``A1`` stand plain), and for ``TRUE`` and ``FALSE``.
    """
    if _PLAIN.fullmatch(name) and name.upper() not in ("TRUE", "FALSE"):
        return name
    return "'" + name.replace("'", "''") + "'"


def _feature(name: str, f: Fields) -> tuple[str, str]:
    f.skip(4)
    return f"<xxpvi:{name}>{attribute(f.text())}</xxpvi:{name}>", ""


def cache_xml(
    again: Again, part: str, formula: Formula, *, date1904: bool = False
) -> Iterator[str]:
    """A pivot cache's definition: its source and its fields with the values they hold."""
    out = NotRead(_Cache.ROOT)
    yield HEAD
    yield from _Cache(part, out, formula, again, date1904).convert(again())
    yield f"{out.xml()}</{_Cache.ROOT}>"


# A cache's records -----------------------------------------------------------------------------


def field_forms(stream: Stream, part: str) -> list[int]:
    """How a cache's records hold each field's value, from the cache's definition.

    By the number of the record that would hold such a value alone: 26 for the place of an item, 21
    for a number, 25 for a date, 24 for text. A field that is not of the data (calculated, or the
    groups of another) has none.
    """
    forms: list[int] = []
    for kind, data in stream:
        if kind == 183:
            of_data = Fields(data, part).u8() & 4
            if of_data:
                forms.append(24)
        elif kind == 189 and forms and of_data:
            f = Fields(data, part)
            flags, count = f.u16(), f.u32()
            if count:
                forms[-1] = 26
            elif flags & 0x40:
                forms[-1] = 21
            elif flags & 0x04 and not flags & 0x08:
                forms[-1] = 25
    return forms


def records_xml(stream: Stream, part: str, forms: Sequence[int]) -> Iterator[str]:
    """A cache's records: a value, or the place of an item, for each field of the data."""
    yield f"{HEAD}<pivotCacheRecords {NAMESPACES}"
    out: list[str] = []
    started = ended = apart = False  # apart: a record whose values each have a record
    for kind, data in stream:
        f = Fields(data, part)
        if kind in (37, 38, 3072):
            continue
        if ended or started == (kind == 193):
            raise PackageError(f"{part}: a record of type {kind} out of its place")
        if apart and not 20 <= kind <= 26:
            out.append("</r>")
            apart = False
        if kind == 193:
            started = True
            out.append(_count(f) + ">")
        elif kind == 33:
            out.append("<r>")
            for form in forms:
                if form == 26:
                    out.append(f'<x v="{f.u32()}"/>')
                else:
                    name, value = _value(form, f)
                    out.append(f"<{name}{value}/>")
            out.append("</r>")
            if f.at != len(data):
                raise PackageError(f"{part}: a record longer than its fields")
        elif kind == 34:
            out.append("<r>")
            apart = True
        elif 20 <= kind <= 26 and apart:
            name, value = ("x", f' v="{f.u32()}"') if kind == 26 else _value(kind, f)
            out.append(f"<{name}{value}/>")
        elif kind == 194:
            ended = True
        else:
            raise PackageError(f"{part}: a record of type {kind} among a cache's records")
        if len(out) >= _AT_ONCE:
            yield "".join(out)
            out.clear()
    if not ended:
        raise PackageError(f"{part}: the part ends before the records do")
    yield "".join(out) + "</pivotCacheRecords>"


# A pivot table ---------------------------------------------------------------------------------


class _Table(Part):
    """A pivot table's definition."""

    ROOT = "pivotTableDefinition"
    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        280: (315, "table", ("",)), 314: (313, "location", ("table",)),
        287: (288, "fields", ("table",)), 285: (286, "field", ("fields",)),
        283: (284, "items", ("field",)), 282: (281, "item", ("items",)),
        459: (460, "sort", ("field",)), 309: (310, "rows", ("table",)),
        311: (312, "columns", ("table",)), 299: (300, "row lines", ("table",)),
        301: (302, "column lines", ("table",)), 297: (298, "line", ("row lines", "column lines")),
        388: (389, "places", ("line",)), 291: (292, "pages", ("table",)),
        289: (290, "page", ("pages",)), 295: (296, "data", ("table",)),
        293: (294, "datum", ("data",)), 305: (306, "formats", ("table",)),
        303: (304, "format", ("formats",)), 560: (561, "conditions", ("table",)),
        558: (559, "condition", ("conditions",)), 641: (642, "areas", ("condition",)),
        483: (484, "chart formats", ("table",)), 481: (482, "chart format", ("chart formats",)),
        599: (600, "filters", ("table",)), 601: (602, "filter", ("filters",)),
        247: (248, "area", ("sort", "format", "areas", "chart format")), **Areas.AREA,
        1062: (1063, "x14", ("table",)), 5000: (5001, "x16", ("table",)),
    }  # fmt: skip
    ITEMS: ClassVar[dict[int, tuple[str, ...]]] = {
        513: ("table",), 1061: ("field",), 1044: ("datum",), 2079: ("filter",),
    }  # fmt: skip
    LEFT: ClassVar[dict[int, tuple[str, int]]] = {
        316: ("pivotHierarchies", 317), 320: ("rowHierarchiesUsage", 321),
        322: ("colHierarchiesUsage", 323),
    }  # fmt: skip
    EXTENSIONS: ClassVar[dict[int, tuple[str, str]]] = {
        1062: ("{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}", f'xmlns:x14="{_X14}"'),
        1061: ("{2946ED86-A175-432a-8AC1-64E0C546D7DE}", f'xmlns:x14="{_X14}"'),
        1044: ("{E15A36E0-9728-4e99-A89B-3F7291B0FE68}", f'xmlns:x14="{_X14}"'),
        2079: ("{0605FD5F-26C8-4aeb-8148-2DB25E43C511}", f'xmlns:x15="{_X15}"'),
        5000: (
            "{747A6164-185A-40DC-8AA5-F01512510D54}",
            'xmlns:xpdl="http://schemas.microsoft.com/office/spreadsheetml/2016/'
            'pivotdefaultlayout"',
        ),
    }

    def __init__(self, part: str, out: NotRead) -> None:
        super().__init__(part, out)
        self._filtering = Filters(part, out)
        self._lines = 0
        self._records = {
            280: self._view, 314: self._location, 287: self._listed("pivotFields"),
            285: self._field, 283: self._listed("items"), 282: self._item,
            459: self._bare("autoSortScope"), 309: self._axis("rowFields"),
            311: self._axis("colFields"), 299: self._listed("rowItems"),
            301: self._listed("colItems"), 297: self._line, 388: self._places,
            291: self._listed("pageFields"), 289: self._page, 295: self._listed("dataFields"),
            293: self._datum, 305: self._listed("formats"), 303: self._format,
            560: self._listed("conditionalFormats"), 558: self._condition,
            641: self._listed("pivotAreas"), 483: self._listed("chartFormats"),
            481: self._chart_format, 599: self._listed("filters"), 601: self._filter,
            513: self._style, 1062: self._x14, 5000: self._x16, 1061: self._labels,
            1044: self._shown_as, 2079: self._whole_days, **self._areas(),
        }  # fmt: skip

    def take(self, kind: int, data: bytes) -> str:
        if kind in _FILTERING:
            if self.open != "filter":
                raise PackageError(f"{self._part}: a filter out of its place")
            return self._filtering.take(kind, data)
        if self._filtering.open:
            raise PackageError(f"{self._part}: a record of type {kind} in a filter")
        text = super().take(kind, data)
        if kind == 315:
            self._ended = True
        return text

    def _listed(self, name: str) -> Read:
        def read(f: Fields) -> tuple[str, str]:
            return f"<{name}{_count(f)}>", f"</{name}>"

        return read

    def _bare(self, name: str) -> Read:
        return lambda f: (f"<{name}>", f"</{name}>")

    def _axis(self, name: str) -> Read:
        def read(f: Fields) -> tuple[str, str]:
            count = f.u32()
            places = struct.unpack(f"<{count}i", f.take(4 * count))
            held = "".join(f'<field x="{place}"/>' for place in places)
            return f'<{name} count="{count}">{held}', f"</{name}>"

        return read

    def _view(self, f: Fields) -> tuple[str, str]:
        created = f.u8()
        a, b, c = f.u32(), f.u32(), f.take(3)
        flags = a | b << 32 | int.from_bytes(c, "little") << 64
        axis, wrap, updated, least = f.u8(), f.u8(), f.u8(), f.u8()
        place, look, _, chart, cache = f.i32(), f.u16(), f.u16(), f.u32(), f.u32()

        def bit(k: int) -> int:  # by their places in the record, whose first byte is the version
            return flags >> (k - 8) & 1

        name = f.text()
        texts = {
            key: f.text()
            for key, on in (
                ("dataCaption", bit(51)), ("grandTotalCaption", bit(52)),
                ("errorCaption", not bit(70)), ("missingCaption", not bit(71)),
                ("pageStyle", bit(53)), ("pivotTableStyle", bit(54)), ("vacatedStyle", bit(55)),
                ("tag", bit(62)), ("colHeaderCaption", bit(75)), ("rowHeaderCaption", bit(74)),
            )
            if on
        }  # fmt: skip

        def text(key: str) -> str:
            return _text(key, texts[key]) if key in texts else ""

        out = f'{_text("name", name)} cacheId="{cache}"' + _on([(axis & 1, "dataOnRows")])
        out += f' dataPosition="{place}"' if place != -1 else ""
        out += f' autoFormatId="{look}"' if look != 1 else ""
        for k, part in ((56, "Number"), (59, "Border"), (57, "Font"), (60, "Pattern"),
                        (58, "Alignment"), (61, "WidthHeight")):  # fmt: skip
            out += f' apply{part}Formats="{bit(k)}"'
        out += text("dataCaption") + text("grandTotalCaption") + text("errorCaption")
        out += _on([(bit(41), "showError")]) + text("missingCaption")
        out += _off([(bit(42), "showMissing")])
        out += "".join(text(k) for k in ("pageStyle", "pivotTableStyle", "vacatedStyle", "tag"))
        out += f' updatedVersion="{updated}" minRefreshableVersion="{least}"'
        out += _on([(bit(33), "asteriskTotals")]) + _off([(bit(8), "showItems")])
        out += _on([(bit(9), "editData"), (bit(10), "disableFieldList")])
        out += _off([(not bit(12), "showCalcMbrs"), (not bit(13), "visualTotals"),
                     (bit(14), "showMultipleLabel"), (not bit(16), "showDataDropDown"),
                     (not bit(20), "showDrill")])  # fmt: skip
        out += _on([(bit(21), "printDrill")])
        out += _off([(bit(22), "showMemberPropertyTips"), (not bit(23), "showDataTips"),
                     (bit(36), "enableWizard"), (bit(37), "enableDrill"),
                     (bit(38), "enableFieldProperties"), (bit(39), "preserveFormatting")]
                    )  # fmt: skip
        out += _on([(bit(40), "useAutoFormatting")]) + (f' pageWrap="{wrap}"' if wrap else "")
        out += _on([(bit(43), "pageOverThenDown"), (bit(44), "subtotalHiddenItems")])
        out += _off([(bit(45), "rowGrandTotals"), (bit(46), "colGrandTotals")])
        out += _on([(bit(47), "fieldPrintTitles"), (bit(49), "itemPrintTitles"),
                    (bit(50), "mergeItem")])  # fmt: skip
        out += _off([(not bit(32), "showDropZones")])
        indent = flags >> 16 & 127
        out += f' createdVersion="{created}"' + (f' indent="{indent}"' if indent != 1 else "")
        out += _on([(bit(34), "showEmptyRow"), (bit(35), "showEmptyCol")])
        out += _off([(not bit(31), "showHeaders"), (bit(64), "compact")])
        out += _on([(bit(65), "outline"), (bit(66), "outlineData")])
        out += _off([(bit(67), "compactData")])
        out += _on([(bit(69), "published"), (not bit(68), "gridDropZones")])
        out += _off([(not bit(72), "immersive"), (not bit(73), "multipleFieldFilters")])
        out += f' chartFormat="{chart}"' if chart else ""
        out += text("rowHeaderCaption") + text("colHeaderCaption")
        out += _on([(bit(76), "fieldListSortAscending")])
        out += _off([(not bit(78), "customListSort")])
        return f"<{self.ROOT} {NAMESPACES}{out}>", ""

    def _location(self, f: Fields) -> tuple[str, str]:
        top, _, left, _ = struct.unpack_from("<4I", f.data)
        where = cell_ranges(f, 1)[0]
        head, data, column, pages, wrapped = (f.u32() for _ in range(5))
        out = f' ref="{where}" firstHeaderRow="{head - top}" firstDataRow="{data - top}"'
        out += f' firstDataCol="{column - left}"'
        out += f' rowPageCount="{pages}"' if pages else ""
        out += f' colPageCount="{wrapped}"' if wrapped else ""
        return f"<location{out}/>", ""

    # by the specification, not captured: the options of a pivot field in a data model
    def _field(self, f: Fields) -> tuple[str, str]:
        head, look, more = f.u32(), f.u32(), f.u32()
        shown, ranked = f.u32(), f.i32()
        axis = head & 0xFF

        def bit(k: int) -> int:
            return head >> k & 1 if k < 32 else more >> (k - 64) & 1

        out = _text("name", f.text()) if bit(29) else ""
        label = _text("subtotalCaption", f.text()) if bit(30) else ""
        member = _text("uniqueMemberProperty", f.text()) if bit(27) else ""
        places = axis & 7
        if places and places not in _AXES:
            raise PackageError(f"{f.part}: a pivot field on axes {places}")
        out += f' axis="{_AXES[places]}"' if places else ""
        out += _on([(axis & 8, "dataField")]) + label + _off([(not bit(25), "showDropDowns")])
        out += _on([(bit(26), "hiddenLevel")]) + member + _off([(bit(28), "compact")])
        out += _on([(bit(24), "allDrilled")])
        number = 0 if look == _NONE else look & 0xFFFF
        out += f' numFmtId="{number}"' if number else ""
        out += _off([(bit(70), "outline"), (bit(72), "subtotalTop"), (bit(64), "dragToRow"),
                     (bit(65), "dragToCol")])  # fmt: skip
        out += _on([(bit(83), "multipleItemSelectionAllowed")])
        out += _off([(bit(66), "dragToPage"), (bit(68), "dragToData"), (bit(67), "dragOff"),
                     (bit(69), "showAll")])  # fmt: skip
        out += _on([(bit(71), "insertBlankRow"), (bit(73), "serverField"),
                    (bit(75), "insertPageBreak"), (bit(78), "autoShow")])  # fmt: skip
        out += _off([(bit(79), "topAutoShow")])
        out += _on([(bit(80), "hideNewItems"), (bit(81), "measureFilter"),
                    (not bit(82), "includeNewItemsInFilter")])  # fmt: skip
        out += f' itemPageCount="{shown}"' if shown != 10 else ""
        out += f' sortType="{"ascending" if bit(77) else "descending"}"' if bit(76) else ""
        out += _on([(bit(31), "dataSourceSort"), (bit(84), "nonAutoSortDefault")])
        out += f' rankBy="{ranked}"' if ranked != -1 else ""
        subtotals = _on([(bit(9 + k), name) for k, name in enumerate(_SUBTOTALS[1:])])
        out += subtotals or _off([(bit(8), "defaultSubtotal")])
        out += _on([(bit(85), "showPropCell"), (bit(86), "showPropTip"),
                    (bit(87), "showPropAsCaption"), (bit(88), "defaultAttributeDrillState")]
                   )  # fmt: skip
        return f"<pivotField{out}>", "</pivotField>"

    def _item(self, f: Fields) -> tuple[str, str]:
        kind, flags, place = f.u8(), f.u16(), f.i32()
        out = _text("n", f.text()) if flags & 16 else ""
        out += f' t="{self._one(_LINES, kind, "item")}"' if kind else ""
        out += _on([(flags & 1, "h"), (flags & 256, "s")]) + _off([(not flags & 2, "sd")])
        out += _on([(flags & 4, "f"), (flags & 8, "m"), (flags & 64, "c")])
        out += f' x="{place}"' if place != -1 else ""
        out += _on([(flags & 32, "d")]) + _off([(not flags & 128, "e")])
        return f"<item{out}/>", ""

    def _line(self, f: Fields) -> tuple[str, str]:
        kept, kind, self._lines, data = f.u16(), f.u16(), f.u32(), f.u32()
        out = f' t="{self._one(_LINES, kind, "line")}"' if kind else ""
        out += (f' r="{kept}"' if kept else "") + (f' i="{data}"' if data else "")
        return f"<i{out}>", "</i>"

    def _places(self, f: Fields) -> tuple[str, str]:
        places = struct.unpack(f"<{self._lines}I", f.take(4 * self._lines))
        return "".join(f'<x v="{place}"/>' if place else "<x/>" for place in places), ""

    # by the specification, not captured: a page field's member in a data model
    def _page(self, f: Fields) -> tuple[str, str]:
        field, item, hierarchy, flags = f.i32(), f.u32(), f.i32(), f.u8()
        out = f' fld="{field}"' + (f' item="{item}"' if item != _ALL_ITEMS else "")
        out += f' hier="{hierarchy}"'
        out += _text("name", f.text()) if flags & 1 else ""
        out += _text("cap", f.text()) if flags & 2 else ""
        return f"<pageField{out}/>", ""

    def _datum(self, f: Fields) -> tuple[str, str]:
        field, function, shown = f.i32(), f.u32(), f.u32()
        base, item, look, named_ = f.i32(), f.u32(), f.u32(), f.u8()
        out = _text("name", f.text()) if named_ else ""
        out += f' fld="{field}"'
        out += f' subtotal="{self._one(_FUNCTIONS, function, "function")}"' if function else ""
        out += f' showDataAs="{self._one(_SHOWN, shown, "calculation")}"' if shown else ""
        out += f' baseField="{base}"' if base != -1 else ""
        out += f' baseItem="{item}"' if item != 0x100100 else ""
        out += f' numFmtId="{look & 0xFFFF}"' if look & 0xFFFF else ""
        return f"<dataField{out}>", "</dataField>"

    def _format(self, f: Fields) -> tuple[str, str]:
        set_, look = f.u16(), f.u32()
        out = "" if set_ else ' action="blank"'
        out += f' dxfId="{look}"' if look != _NONE else ""
        return f"<format{out}>", "</format>"

    def _condition(self, f: Fields) -> tuple[str, str]:
        scope, kind, priority = f.u32(), f.u32(), f.u32()
        out = (
            f' scope="{self._one(("selection", "data", "field"), scope, "scope")}"' if scope else ""
        )
        out += (
            f' type="{self._one(("none", "all", "row", "column"), kind, "rule")}"' if kind else ""
        )
        return f'<conditionalFormat{out} priority="{priority}">', "</conditionalFormat>"

    def _chart_format(self, f: Fields) -> tuple[str, str]:
        chart, look, series = f.u32(), f.u32(), f.u32()
        out = f' chart="{chart}" format="{look}"' + _on([(series, "series")])
        return f"<chartFormat{out}>", "</chartFormat>"

    # by the specification, not captured: a pivot filter by a member's property, its description
    def _filter(self, f: Fields) -> tuple[str, str]:
        field, member, kind = f.i32(), f.i32(), f.u32()
        order, number, measure, hierarchy, flags = f.i32(), f.u32(), f.i32(), f.i32(), f.u16()
        out = f' fld="{field}"' + (f' mpFld="{member}"' if member != -1 else "")
        out += f' type="{self._one(_FILTERS, kind, "filter")}" evalOrder="{order}" id="{number}"'
        out += f' iMeasureHier="{hierarchy}"' if hierarchy != -1 else ""
        out += f' iMeasureFld="{measure}"' if measure != -1 else ""
        for k, name in enumerate(("name", "description", "stringValue1", "stringValue2")):
            out += _text(name, f.text()) if flags >> k & 1 else ""
        return f"<filter{out}>", "</filter>"

    def _style(self, f: Fields) -> tuple[str, str]:
        flags = f.u16()
        name = f.text()
        out = _text("name", name) if name else ""
        for k, key in ((4, "showRowHeaders"), (5, "showColHeaders"), (2, "showRowStripes"),
                       (3, "showColStripes"), (1, "showLastColumn")):  # fmt: skip
            out += f' {key}="{flags >> k & 1}"'
        return f"<pivotTableStyleInfo{out}/>", ""

    def _x14(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        flags = f.u8()
        f.skip(4)
        title, summary = f.text(), f.text()
        out = _on([(flags & 1, "fillDownLabelsDefault"), (flags & 2, "visualTotalsForSets"),
                   (flags & 32, "calculatedMembersInFilters")])  # fmt: skip
        out += (_text("altText", title) if title else "") + (
            _text("altTextSummary", summary) if summary else ""
        )
        out += _on([(flags & 4, "enableEdit"), (flags & 8, "autoApply"),
                    (not flags & 16, "hideValuesRow")])  # fmt: skip
        return f"<x14:pivotTableDefinition{out}>", "</x14:pivotTableDefinition>"

    def _x16(self, f: Fields) -> tuple[str, str]:
        # a byte for each and no header, where [MS-XLSB] 2.4.280 has bits behind one (capture
        # binary_pivots)
        subtotals, on_top, blank = f.u8(), f.u8(), f.u8()
        out = _off([(subtotals, "EnabledSubtotalsDefault"), (on_top, "SubtotalsOnTopDefault")])
        out += _on([(blank, "InsertBlankRowDefault")])
        return f"<xpdl:pivotTableDefinition16{out}/>", ""

    def _labels(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        out = _on([(f.u32(), "fillDownLabels"), (f.u32(), "ignore")])
        return f"<x14:pivotField{out}/>", ""

    # by the specification, not captured: a measure given twice in a pivot table
    def _shown_as(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        shown, source, flags = f.u32(), f.i32(), f.u8()
        out = f' pivotShowAs="{self._one(_SHOWN, shown, "calculation")}"' if shown else ""
        out += f' sourceField="{source}"' if source != -1 else ""
        out += _text("uniqueName", f.text()) if flags & 1 else ""
        return f"<x14:dataField{out}/>", ""

    def _whole_days(self, f: Fields) -> tuple[str, str]:
        return f'<x15:pivotFilter useWholeDay="{f.data[-1] & 1}"/>', ""


_FILTERING = frozenset(range(161, 168)) | frozenset(range(170, 175))
"""A filter's records: one for each way a pivot table filters by, which no color or icon is."""
_Table.KINDS = _Table.KINDS | _FILTERING


def table_xml(stream: Stream, part: str) -> Iterator[str]:
    """A pivot table's definition: its fields, its lines, its formats and its filters."""
    out = NotRead(_Table.ROOT)
    yield HEAD
    yield from _Table(part, out).convert(stream)
    yield f"{out.xml()}</{_Table.ROOT}>"
