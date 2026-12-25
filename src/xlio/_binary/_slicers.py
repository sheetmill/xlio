"""A binary workbook's slicers and their caches as the XML an xlsx file holds.

Timelines and their caches are XML in both kinds of file.
"""

from __future__ import annotations

from collections.abc import Iterator
from typing import ClassVar

from xlio import ns
from xlio._binary._convert import Converter, Read
from xlio._binary._layout import Lists
from xlio._binary._markup import HEAD, NotRead, attribute
from xlio._binary._pivots import Part, Stream
from xlio._binary._records import Fields
from xlio._package import PackageError

__all__ = ["BookLists", "SheetLists", "slicer_cache_xml", "slicers_xml"]

_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
_SORTS = ("", "ascending", "descending")
_CROSS = ("none", "showItemsWithDataAtTop", "showItemsWithNoData")


class _SlicerCache(Part):
    """A slicer's cache: the pivot tables it filters, and the items chosen."""

    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        1075: (1076, "part", ("",)), 1077: (1078, "cache", ("part",)),
        1100: (1101, "data", ("cache",)), 2077: (2078, "table", ("cache",)),
    }  # fmt: skip
    ITEMS: ClassVar[dict[int, tuple[str, ...]]] = {
        1085: ("cache",), 1102: ("data",), 2105: ("cache",),
    }  # fmt: skip
    EXT = "x:ext"
    LEFT: ClassVar[dict[int, tuple[str, int]]] = {1086: ("data/olap", 1087)}
    EXTENSIONS: ClassVar[dict[int, tuple[str, str]]] = {
        2077: ("{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}", f'xmlns:x15="{_X15}"'),
        2105: ("{470722E0-AACD-4C17-9CDC-17EF765DBC7E}", f'xmlns:x15="{_X15}"'),
    }

    def __init__(self, part: str, out: NotRead) -> None:
        super().__init__(part, out)
        self._records = {
            1075: lambda _: ("", ""), 1077: self._cache, 1085: self._tables, 1100: self._data,
            1102: self._items, 2077: self._table, 2105: self._hides,
        }  # fmt: skip

    def _cache(self, f: Fields) -> tuple[str, str]:
        self._ended = True
        out = f' name="{attribute(f.text())}" sourceName="{attribute(f.text())}"'
        return f'<slicerCacheDefinition xmlns="{_X14}" xmlns:x="{ns.MAIN}"{out}>', ""

    def _tables(self, f: Fields) -> tuple[str, str]:
        count = f.u32()
        if not count:  # the slicer of a table has none (capture binary_pivots)
            return "", ""
        out = []
        for _ in range(count):
            sheet = f.u32()
            out.append(f'<pivotTable tabId="{sheet}" name="{attribute(f.text())}"/>')
        return f"<pivotTables>{''.join(out)}</pivotTables>", ""

    def _order(self, flags: int) -> str:
        """How the items are sorted and shown, two bits each, and whether by custom lists."""
        sort = self._one(_SORTS, flags & 3, "sort")
        cross = self._one(_CROSS, flags >> 2 & 3, "cross filter")
        out = f' sortOrder="{sort}"' if sort == "descending" else ""
        out += ' customListSort="0"' if not flags & 16 else ""
        return out + (f' crossFilter="{cross}"' if cross != _CROSS[1] else "")

    def _data(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        number, flags = f.i32(), f.u8()
        out = f' pivotCacheId="{number}"{self._order(flags)}'
        out += ' showMissing="0"' if not flags & 32 else ""
        return f"<data><tabular{out}>", "</tabular></data>"

    def _items(self, f: Fields) -> tuple[str, str]:
        count = f.u32()
        out = []
        for _ in range(count):  # a count past what the record holds ends the loop
            place, flags = f.u32(), f.u8()
            shown = (' s="1"' if flags & 1 else "") + (' nd="1"' if flags & 2 else "")
            out.append(f'<i x="{place}"{shown}/>')
        return f'<items count="{count}">{"".join(out)}</items>', ""

    def _table(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        column, table, flags = f.u32(), f.u32(), f.u8()
        out = f' tableId="{table}" column="{column}"{self._order(flags)}'
        return f"<x15:tableSlicerCache{out}>", "</x15:tableSlicerCache>"

    def _hides(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        return "<x15:slicerCacheHideItemsWithNoData/>" if f.u8() & 1 else "", ""


class _Slicers(Part):
    """A sheet's slicers."""

    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        1115: (1116, "slicers", ("",)), 1083: (1084, "slicer", ("slicers",)),
    }  # fmt: skip

    def __init__(self, part: str, out: NotRead) -> None:
        super().__init__(part, out)
        self._records = {1115: self._all, 1083: self._slicer}

    def _all(self, f: Fields) -> tuple[str, str]:
        self._ended = True
        return f'<slicers xmlns="{_X14}">', ""

    def _slicer(self, f: Fields) -> tuple[str, str]:
        flags, first, columns, level, height = f.u8(), f.u32(), f.u32(), f.u32(), f.u32()
        out = f' name="{attribute(f.text())}" cache="{attribute(f.text())}"'
        out += f' caption="{attribute(f.text())}"' if flags & 2 else ""
        style = f' style="{attribute(f.text())}"' if flags & 4 else ""
        out += f' startItem="{first}"' if first else ""
        out += f' columnCount="{columns}"' if columns != 1 else ""
        out += ' showCaption="0"' if not flags & 1 else ""
        out += (f' level="{level}"' if level else "") + style
        out += ' lockedPosition="1"' if flags & 8 else ""
        return f'<slicer{out} rowHeight="{height}">', "</slicer>"


def _linked(f: Fields) -> str:
    """The relationship a later version's record names in its header."""
    if f.u32() != 8:
        raise PackageError(f"{f.part}: a reference to a part without its relationship")
    return f.short_text()


class _Listed(Converter):
    """The lists of parts that a sheet or the workbook keeps in its extensions."""

    EXTENSIONS: ClassVar[dict[int, tuple[str, str, str]]] = {}
    """The record that opens an extension's list: its URI, its namespaces, the list's element."""

    def __init__(self, part: str, out: NotRead, lists: Lists) -> None:
        super().__init__(part, out)
        self._lists = lists

    later = False
    """The extension is of the version after the one the list's record came with."""

    def _list(self, kind: int) -> Read:
        def read(f: Fields) -> tuple[str, str]:
            uri, spaces, name = self.EXTENSIONS[kind]
            if self.later and kind == 1079:  # the slicers of tables (capture binary_pivots)
                uri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}"
            before = self._lists.enter("extLst")
            return f'{before}<ext {spaces} uri="{uri}"><{name}>', f"</{name}></ext>"

        return read

    def _reference(self, name: str) -> Read:
        return lambda f: (f'<{name} r:id="{attribute(_linked(f))}"/>', "")


_IN_X14, _IN_X15 = f'xmlns:x14="{_X14}"', f'xmlns:x15="{_X15}"'


class SheetLists(_Listed):
    """The slicers and the timelines of a sheet."""

    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        1079: (1080, "slicers", ("",)), 1081: (1082, "slicer", ("slicers",)),
        2087: (2088, "timelines", ("",)), 2089: (2090, "timeline", ("timelines",)),
    }  # fmt: skip
    EXTENSIONS: ClassVar[dict[int, tuple[str, str, str]]] = {
        1079: ("{A8765BA9-456A-4dab-B4F3-ACF838C121DE}", _IN_X14, "x14:slicerList"),
        2087: ("{7E03D99C-DC04-49d9-9315-930204A7B6E9}", _IN_X15, "x15:timelineRefs"),
    }

    def __init__(self, part: str, out: NotRead, lists: Lists) -> None:
        super().__init__(part, out, lists)
        self._records = {
            1079: self._list(1079), 1081: self._reference("x14:slicer"),
            2087: self._list(2087), 2089: self._reference("x15:timelineRef"),
        }  # fmt: skip


class BookLists(_Listed):
    """What the workbook keeps in its extensions: the caches of slicers and timelines, and more."""

    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        384: (385, "pivot caches", ("",)), 386: (387, "pivot cache", ("pivot caches",)),
        1070: (1071, "slicers", ("",)), 1072: (1073, "slicer", ("slicers",)),
        2083: (2084, "timelines", ("",)), 2085: (2086, "timeline", ("timelines",)),
        1113: (1114, "slicer pivots", ("",)), 1133: (1134, "slicer pivot", ("slicer pivots",)),
        2080: (2081, "timeline pivots", ("",)), 5095: (5096, "features", ("",)),
        2075: (36, "table slicers", ("",)),  # no record of its own closes it: the extension's does
    }  # fmt: skip
    ITEMS: ClassVar[dict[int, tuple[str, ...]]] = {
        1117: ("",), 2082: ("timeline pivots",), 5097: ("features",), 2076: ("table slicers",),
    }  # fmt: skip
    EXTENSIONS: ClassVar[dict[int, tuple[str, str, str]]] = {
        1070: ("{BBE1A952-AA13-448e-AADC-164F8A28A991}", _IN_X14, "x14:slicerCaches"),
        1113: ("{876F7934-8845-4945-9796-88D515C7AA90}", _IN_X14, "x14:pivotCaches"),
        2075: (
            "{46BE6895-7355-4a93-B00E-2C351335B9C9}",
            f"{_IN_X14} {_IN_X15}",
            "x15:slicerCaches",
        ),
        2083: ("{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}", _IN_X15, "x15:timelineCacheRefs"),
        2080: ("{A2CB5862-8E78-49c6-8D9D-AF26E26ADB89}", _IN_X15, "x15:timelineCachePivotCaches"),
        5095: (
            "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}",
            'xmlns:xcalcf="http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"',
            "xcalcf:calcFeatures",
        ),
        1117: ("{79F54976-1DA5-4618-B147-4CDE4B953A38}", _IN_X14, "x14:workbookPr"),
    }

    def __init__(self, part: str, out: NotRead, lists: Lists) -> None:
        super().__init__(part, out, lists)
        self._records = {
            **{kind: self._list(kind) for kind in (1070, 1113, 2075, 2083, 2080, 5095)},
            384: lambda _: (self._lists.leave() + "<pivotCaches>", "</pivotCaches>"),
            386: self._cache, 1072: self._reference("x14:slicerCache"),
            2076: self._reference("x14:slicerCache"),
            2085: self._reference("x15:timelineCacheRef"), 1133: self._numbered,
            2082: self._numbered, 5097: self._feature, 1117: self._properties,
        }  # fmt: skip

    def _cache(self, f: Fields) -> tuple[str, str]:
        number = f.u32()
        return f'<pivotCache cacheId="{number}" r:id="{attribute(f.text())}"/>', ""

    # by the specification, not captured: caches that only slicers or timelines use
    def _numbered(self, f: Fields) -> tuple[str, str]:
        link = _linked(f)
        return f'<pivotCache cacheId="{f.u32()}" r:id="{attribute(link)}"/>', ""

    def _feature(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        return f'<xcalcf:feature name="{attribute(f.text())}"/>', ""

    # by the specification, not captured: the workbook's settings for pictures
    def _properties(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        flags, density, version = f.u8(), f.u32(), f.u32()
        uri, spaces, name = self.EXTENSIONS[1117]
        out = f' defaultImageDpi="{density}"' if density != 220 else ""
        out += ' discardImageEditData="1"' if flags & 1 else ""
        out += f' accuracyVersion="{version}"' if version else ""
        before = self._lists.enter("extLst")
        return f'{before}<ext {spaces} uri="{uri}"><{name}{out}/></ext>', ""


def slicer_cache_xml(stream: Stream, part: str) -> Iterator[str]:
    """A slicer's cache."""
    out = NotRead("slicerCacheDefinition")
    yield HEAD
    yield from _SlicerCache(part, out).convert(stream)
    yield f"{out.xml()}</slicerCacheDefinition>"


def slicers_xml(stream: Stream, part: str) -> Iterator[str]:
    """The slicers of a sheet."""
    out = NotRead("slicers")
    yield HEAD
    yield from _Slicers(part, out).convert(stream)
    yield f"{out.xml()}</slicers>"
