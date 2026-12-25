"""A binary part's filters and sorts as the XML an xlsx file holds: a sheet's, a table's."""

from __future__ import annotations

from typing import ClassVar

from xlio._binary._convert import Converter
from xlio._binary._layout import cell_ranges
from xlio._binary._markup import NotRead, attribute
from xlio._binary._records import Fields, double
from xlio._binary._rules import ICONS
from xlio._binary._tokens import constant
from xlio._package import PackageError

__all__ = ["Filters"]

_NONE = 0xFFFFFFFF
_COMPARED = ("", "lessThan", "", "lessThanOrEqual", "greaterThan", "notEqual",
             "greaterThanOrEqual")  # fmt: skip
"""A custom filter's comparisons by their number; 2, equal, is what an xlsx file leaves out."""
# by the specification, not captured: dynamic filters beyond the captured ones
_DYNAMIC = {
    0: "null", 1: "aboveAverage", 2: "belowAverage", 8: "tomorrow", 9: "today", 10: "yesterday",
    11: "nextWeek", 12: "thisWeek", 13: "lastWeek", 14: "nextMonth", 15: "thisMonth",
    16: "lastMonth", 17: "nextQuarter", 18: "thisQuarter", 19: "lastQuarter", 20: "nextYear",
    21: "thisYear", 22: "lastYear", 23: "yearToDate",
    **{23 + k: f"Q{k}" for k in range(1, 5)}, **{27 + k: f"M{k}" for k in range(1, 13)},
}  # fmt: skip
_GROUPS = ("year", "month", "day", "hour", "minute", "second")
_SORTED = ("value", "cellColor", "fontColor", "icon")


class Filters(Converter):
    """Converts filters and sorts, one record at a time."""

    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        161: (162, "filter", ("",)), 163: (164, "column", ("filter",)),
        165: (166, "values", ("column",)), 172: (173, "compared", ("column",)),
        530: (531, "sort", ("", "filter")), 532: (533, "sorted", ("sort",)),
    }  # fmt: skip
    ITEMS: ClassVar[dict[int, tuple[str, ...]]] = {
        167: ("values",), 175: ("values",), 168: ("column",), 169: ("column",), 170: ("column",),
        171: ("column",), 174: ("compared",),
    }  # fmt: skip

    def __init__(self, part: str, out: NotRead) -> None:
        super().__init__(part, out)
        self._records = {
            161: self._filter, 163: self._column, 165: self._values, 167: self._value,
            175: self._date, 168: self._color, 169: self._icon, 170: self._top, 171: self._dynamic,
            172: self._compared, 174: self._compare, 530: self._sort, 532: self._sorted,
        }  # fmt: skip

    def _filter(self, f: Fields) -> tuple[str, str]:
        return f'<autoFilter ref="{cell_ranges(f, 1)[0]}">', "</autoFilter>"

    def _column(self, f: Fields) -> tuple[str, str]:
        number, flags = f.u32(), f.u16()
        out = ' hiddenButton="1"' if flags & 1 else ""
        out += ' showButton="0"' if flags & 2 else ""
        return f'<filterColumn colId="{number}"{out}>', "</filterColumn>"

    def _values(self, f: Fields) -> tuple[str, str]:
        return "<filters" + (' blank="1">' if f.u32() else ">"), "</filters>"

    def _value(self, f: Fields) -> tuple[str, str]:
        return f'<filter val="{attribute(f.text())}"/>', ""

    def _date(self, f: Fields) -> tuple[str, str]:
        year, month, day, hour, minute, second = (
            f.u16(), f.u16(), f.u32(), f.u16(), f.u16(), f.u16()
        )  # fmt: skip
        f.skip(6)
        depth = f.u32()
        kind = self._one(_GROUPS, depth, "date group")
        parts = zip(_GROUPS, (year, month, day, hour, minute, second), strict=True)
        out = "".join(f' {name}="{value}"' for name, value in list(parts)[: depth + 1])
        return f'<dateGroupItem{out} dateTimeGrouping="{kind}"/>', ""

    def _color(self, f: Fields) -> tuple[str, str]:
        look, cell = f.u32(), f.u32()
        shown = "" if look == _NONE else f' dxfId="{look}"'
        return f"<colorFilter{shown}{'' if cell else _FONT_COLOR}/>", ""

    def _icon(self, f: Fields) -> tuple[str, str]:
        icons, number = f.u32(), f.u32()
        # for no icon, Excel names the first set in an xlsx file (capture binary_twins)
        name = ICONS[0] if icons == _NONE else self._one(ICONS, icons, "icon set")
        shown = "" if number == _NONE else f' iconId="{number}"'
        return f'<iconFilter iconSet="{name}"{shown}/>', ""

    def _top(self, f: Fields) -> tuple[str, str]:
        flags, value, found = f.u8(), f.f64(), f.f64()
        out = "" if flags & 1 else ' top="0"'
        out += ' percent="1"' if flags & 2 else ""
        out += f' val="{double(value, f.part)}"'
        out += f' filterVal="{double(found, f.part)}"' if flags & 4 else ""
        return f"<top10{out}/>", ""

    def _dynamic(self, f: Fields) -> tuple[str, str]:
        kind, flags, value, most = f.u32(), f.u8(), f.f64(), f.f64()
        name = _DYNAMIC.get(kind)
        if name is None:
            raise PackageError(f"{f.part}: a dynamic filter of type {kind}")
        out = ""
        if flags & 1:
            out = f' val="{double(value, f.part)}"'
            out += f' maxVal="{double(most, f.part)}"' if 8 <= kind <= 23 else ""
        return f'<dynamicFilter type="{name}"{out}/>', ""

    def _compared(self, f: Fields) -> tuple[str, str]:
        return "<customFilters" + (' and="1">' if f.u32() else ">"), "</customFilters>"

    def _compare(self, f: Fields) -> tuple[str, str]:
        kind, how = f.u8(), f.u8()
        value = f.take(8)
        if kind == 4:
            number = Fields(value, f.part).f64()
            double(number, f.part)
            text = constant(number)
        elif kind == 6:
            text = f.text()
        elif kind == 8:
            text = "1" if value[0] else "0"
        elif kind in (12, 14):  # blanks, and what is none
            text = " "
        else:
            raise PackageError(f"{f.part}: a comparison with a value of type {kind}")
        name = self._one(_COMPARED, how, "comparison")
        shown = f' operator="{name}"' if name else ""
        return f'<customFilter{shown} val="{attribute(text)}"/>', ""

    def _sort(self, f: Fields) -> tuple[str, str]:
        flags = f.u16()
        out = ' columnSort="1"' if flags & 1 else ""
        out += ' caseSensitive="1"' if flags & 2 else ""
        out += ' sortMethod="stroke"' if flags & 4 else ""
        return f'<sortState{out} ref="{cell_ranges(f, 1)[0]}">', "</sortState>"

    def _sorted(self, f: Fields) -> tuple[str, str]:
        flags = f.u16()
        by = flags >> 1 & 15
        out = ' descending="1"' if flags & 1 else ""
        out += f' sortBy="{self._one(_SORTED, by, "sort")}"' if by else ""
        out += f' ref="{cell_ranges(f, 1)[0]}"'
        first, second = f.u32(), f.u32()
        words = f.text()
        out += f' customList="{attribute(words)}"' if words and not by else ""
        if by in (1, 2) and first != _NONE:
            out += f' dxfId="{first}"'
        elif by == 3:
            name = "NoIcons" if first == _NONE else self._one(ICONS, first, "icon set")
            out += f' iconSet="{name}"' + ("" if second == _NONE else f' iconId="{second}"')
        return f"<sortCondition{out}>", "</sortCondition>"


_FONT_COLOR = ' cellColor="0"'
