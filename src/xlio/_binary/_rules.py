"""A binary sheet's rules as the XML an xlsx file holds.

Conditional formats and data validation stand twice in the format, as in an xlsx file: in records of
its first version, and in ones added later (their names in [MS-XLSB] end in ``14``) for what the
first could not say, which become the extensions of the sheet's ``extLst``. Sparklines are such an
extension alone. Hyperlinks are here too, for their list has no record.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import ClassVar

from xlio import ns
from xlio._binary._convert import Converter, guid
from xlio._binary._layout import Lists, cell_ranges
from xlio._binary._markup import NotRead, attribute, escaped, preserved
from xlio._binary._records import Fields, double, stored
from xlio._binary._styles import differential, read_color
from xlio._binary._tokens import UnreadError, constant
from xlio._package import PackageError
from xlio._sparklines import EXT_SPARKLINES

__all__ = ["ICONS", "Rules"]

Text = Callable[[bytes, bytes, tuple[int, int]], str]
"""A formula's text, from its tokens, their data and the cell its references count from."""

_NONE = 0xFFFFFFFF
_VALIDATIONS = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"
_OPERATORS = ("", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan",
              "greaterThanOrEqual", "lessThanOrEqual")  # fmt: skip
_TEXTS = (("containsText", "containsText"), ("notContainsText", "notContains"),
          ("beginsWith", "beginsWith"), ("endsWith", "endsWith"))  # fmt: skip
_PERIODS = ("today", "yesterday", "last7Days", "thisWeek", "lastWeek", "lastMonth", "tomorrow",
            "nextWeek", "nextMonth", "thisMonth")  # fmt: skip
_KINDS = {0: "cellIs", 1: "expression", 2: "colorScale", 3: "dataBar", 4: "iconSet", 5: "top10",
          7: "uniqueValues", 9: "containsBlanks", 10: "notContainsBlanks", 11: "containsErrors",
          12: "notContainsErrors", 25: "aboveAverage", 26: "aboveAverage", 27: "duplicateValues",
          29: "aboveAverage", 30: "aboveAverage"}  # fmt: skip
"""The rules by their template (``CFTemp``); 8 is one about text, 15 to 24 are ones about dates."""
_VALUES = {1: "num", 2: "min", 3: "max", 4: "percent", 5: "percentile", 7: "formula",
           8: "autoMin", 9: "autoMax"}  # fmt: skip
ICONS = ("3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs",
          "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating",
          "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "3Stars",
          "3Triangles", "5Boxes")  # fmt: skip
_CHECKS = ("none", "whole", "decimal", "list", "date", "time", "textLength", "custom")
_STYLES = ("stop", "warning", "information")
_INPUT = ("noControl", "on", "off", "disabled", "hiragana", "fullKatakana", "halfKatakana",
          "fullAlpha", "halfAlpha", "fullHangul", "halfHangul")  # fmt: skip
_BAR_COLORS = ("fillColor", "borderColor", "negativeFillColor", "negativeBorderColor",
               "axisColor")  # fmt: skip


_LINE_COLORS = ("colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst",
                "colorLast", "colorHigh", "colorLow")  # fmt: skip


class Rules(Converter):
    """Converts a sheet's rules, one record at a time (:meth:`take`), as ``Layout`` does."""

    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {
        461: (462, "format", ("",)), 463: (464, "rule", ("format",)),
        465: (466, "values", ("rule",)), 467: (468, "values", ("rule",)),
        469: (470, "values", ("rule",)), 573: (574, "checks", ("",)),
        1135: (1136, "formats", ("",)), 1046: (1047, "format14", ("formats",)),
        1048: (1049, "rule14", ("format14",)), 1051: (1156, "values14", ("rule14",)),
        1052: (1155, "values14", ("rule14",)), 1157: (1158, "values14", ("rule14",)),
        1054: (1154, "checks14", ("",)), 505: (506, "looks", ("rule14",)),
        1058: (1059, "groups", ("",)), 1041: (1042, "group", ("groups",)),
        1056: (1057, "lines", ("group",)),
    }  # fmt: skip
    ITEMS: ClassVar[dict[int, tuple[str, ...]]] = {
        471: ("values",), 564: ("values",), 64: ("checks",), 1050: ("values14",),
        1055: ("values14",), 1112: ("values14",), 1053: ("checks14",), 1146: ("rule",),
        494: ("",), 507: ("looks",), 1171: ("rule14",), 1043: ("lines",),
    }  # fmt: skip
    EXTENSIONS = frozenset({1135, 1054, 1146, 1058})
    """The records of later versions that are read, each behind a record that announces it."""

    def __init__(self, part: str, out: NotRead, text_of: Text, lists: Lists) -> None:
        super().__init__(part, out)
        self._text_of = text_of
        self._lists = lists
        self._base = (0, 0)  # the cell a format's formulas are written for
        self._where = ""  # the ranges it is for
        self._own = True  # the rule is one by itself, not more of one of the first version
        self._colors: list[str] = []  # the names of a data bar's colors to come
        self._records = {
            461: self._format, 463: self._rule, 465: self._icons, 467: self._bar,
            469: lambda _: ("<colorScale>", "</colorScale>"), 471: self._value, 564: self._color,
            573: self._checks, 64: self._check, 494: self._link, 1146: self._identity,
            1135: self._formats, 1046: self._format14, 1048: self._rule14, 1052: self._icons14,
            1051: self._bar14, 1050: self._value14, 1055: self._color14, 1112: self._icon14,
            1157: lambda _: ("<x14:colorScale>", "</x14:colorScale>"),
            1058: self._groups, 1041: self._group, 1043: self._line,
            1056: lambda _: ("<x14:sparklines>", "</x14:sparklines>"),
            505: lambda _: ("", ""), 507: self._look14, 1171: self._look14,
            1054: self._checks14, 1053: self._check14,
        }  # fmt: skip

    # What the records share -------------------------------------------------------------------

    def _formula(self, tokens: bytes, extra: bytes, path: str) -> str | None:
        """A formula's text, or ``None`` for one that is not read, which is said at ``path``."""
        try:
            return self._text_of(tokens, extra, self._base)
        except UnreadError:
            self._out.add_ranges(path, self._where)
            return None

    def _wrapped(self, name: str, tokens: bytes, extra: bytes, path: str) -> str:
        text = self._formula(tokens, extra, path)
        return "" if text is None else f"<{name}{preserved(text)}>{escaped(text)}</{name}>"

    def _placed(self, f: Fields) -> str:
        """The ranges a list is for; its formulas count from their corner."""
        where, first = cell_ranges(f)
        self._base, self._where = first, where
        return where

    def _announced(self, f: Fields) -> tuple[str, list[tuple[bytes, bytes]]]:
        """What stands before a later record's own fields (``FRTHeader``): ranges, formulas."""
        flags = f.u32()
        if flags & 1:
            f.skip(20 * f.u32())
        where = ""
        if flags & 2:
            for _ in range(f.u32()):
                f.skip(4)
                where = self._placed(f)
        formulas = []
        if flags & 4:
            for _ in range(f.u32()):
                f.skip(4)
                size, extra = f.u32(), f.u32()
                formulas.append((f.take(size), f.take(extra)))
        if flags & 8:
            f.text()
        return where, formulas

    def _extension(self, uri: str, inside: str) -> tuple[str, str]:
        head = self._lists.enter("extLst") + f'<ext xmlns:x14="{ns.X14}" uri="{uri}"><{inside}'
        return head + f' xmlns:xm="{ns.XM}">', f"</{inside}></ext>"

    # Conditional formats ----------------------------------------------------------------------

    def _format(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        pivot = ' pivot="1"' if f.u32() else ""
        head = f'{self._lists.leave()}<conditionalFormatting{pivot} sqref="{self._placed(f)}">'
        return head, "</conditionalFormatting>"

    def _said(self, f: Fields, *, base: bool) -> tuple[str, list[bool], int]:
        """A rule's attributes, which formulas it has, and its template."""
        kinds, template, look, priority = f.u32(), f.u32(), f.u32(), f.i32()
        self._own = priority != -1
        if not self._own and kinds == 4:
            template = 3  # Excel writes 0 for what a data bar says more (capture binary_twins)
        value = f.u32()
        f.skip(8)
        flags = f.u16()
        given = [bool(f.u32()) for _ in range(3)]
        out = ""
        kind = _KINDS.get(template)
        if template == 8:
            kind, operator = _TEXTS[value] if value < len(_TEXTS) else ("", "")
            out = f' operator="{operator}"'
        elif 15 <= template <= 24:
            kind = "timePeriod"
            out = f' timePeriod="{self._one(_PERIODS, value, "period")}"'
        elif template == 0:
            out = f' operator="{self._one(_OPERATORS, value, "comparison")}"'
        elif template == 5:
            out = ' percent="1"' if flags >> 4 & 1 else ""
            out += ' bottom="1"' if flags >> 3 & 1 else ""
            out += f' rank="{value}"'
        elif kind == "aboveAverage":
            out = ' aboveAverage="0"' if template in (26, 30) else ""
            out += ' equalAverage="1"' if template in (29, 30) else ""
            out += f' stdDev="{value}"' if value else ""
        if not kind:
            raise PackageError(f"{f.part}: a rule of template {template}")
        head = f' type="{kind}"'
        if base and look != _NONE:
            head += f' dxfId="{look}"'
        if priority != -1:
            head += f' priority="{priority}"'
        return head + (' stopIfTrue="1"' if flags >> 1 & 1 else "") + out, given, template

    def _rule(self, f: Fields) -> tuple[str, str]:
        head, given, template = self._said(f, base=True)
        text = f.wide()
        if text is not None and template == 8:
            head += f' text="{attribute(text.decode("utf-16-le", "surrogatepass"))}"'
        formulas = [f.formula() for present in given if present]
        said = "conditionalFormatting/cfRule/formula"
        inside = "".join(self._wrapped("formula", *held, said) for held in formulas)
        return f"<cfRule{head}>{inside}", "</cfRule>"

    def _amount(self, f: Fields) -> tuple[str, float, bool, int]:
        kind, number, saved, inclusive, size = f.u32(), f.f64(), f.u32(), f.u32(), f.u32()
        name = _VALUES.get(kind)
        if name is None:
            raise PackageError(f"{f.part}: a value of kind {kind}")
        return name, number, bool(saved and not inclusive), size

    def _value(self, f: Fields) -> tuple[str, str]:
        name, number, above, size = self._amount(f)
        value: str | None = None
        if size:
            value = self._formula(*f.formula(), "conditionalFormatting/cfRule/cfvo")
        elif name not in ("min", "max"):
            value = stored(number, f.part)
        shown = "" if value is None else f' val="{attribute(value)}"'
        shown += ' gte="0"' if above else ""
        return f'<cfvo type="{name}"{shown}/>', ""

    def _color(self, f: Fields) -> tuple[str, str]:
        found = read_color(f)
        return "" if found is None else found.xml(), ""

    def _bar(self, f: Fields) -> tuple[str, str]:
        shortest, longest, shown = f.u8(), f.u8(), f.u8()
        out = f' minLength="{shortest}"' if shortest != 10 else ""
        out += f' maxLength="{longest}"' if longest != 90 else ""
        out += ' showValue="0"' if not shown else ""
        return f"<dataBar{out}>", "</dataBar>"

    def _set(self, f: Fields) -> tuple[str, int]:
        icons, flags = f.u32(), f.u16()
        name = "" if icons == _NONE else self._one(ICONS, icons, "icon set")
        out = f' iconSet="{name}"' if name and name != "3TrafficLights1" else ""
        out += ' showValue="0"' if flags >> 1 & 1 else ""
        return out + (' reverse="1"' if flags >> 2 & 1 else ""), flags

    def _icons(self, f: Fields) -> tuple[str, str]:
        return f"<iconSet{self._set(f)[0]}>", "</iconSet>"

    def _identity(self, f: Fields) -> tuple[str, str]:
        """What joins a rule to the one in the sheet's extensions that says more of it."""
        f.skip(4)
        found = guid(f.take(16))
        uri = ns.EXT_CONDITIONAL_FORMATTING_ID
        inside = f'<ext xmlns:x14="{ns.X14}" uri="{uri}"><x14:id>{found}</x14:id></ext>'
        return f"<extLst>{inside}</extLst>", ""

    # Their extension --------------------------------------------------------------------------

    def _formats(self, f: Fields) -> tuple[str, str]:
        return self._extension(ns.EXT_CONDITIONAL_FORMATTINGS, "x14:conditionalFormattings")

    def _format14(self, f: Fields) -> tuple[str, str]:
        where, _ = self._announced(f)
        f.skip(4)
        pivot = ' pivot="1"' if f.u32() else ""
        end = f"<xm:sqref>{where}</xm:sqref></x14:conditionalFormatting>"
        return f"<x14:conditionalFormatting{pivot}>", end

    def _rule14(self, f: Fields) -> tuple[str, str]:
        _, formulas = self._announced(f)
        head, _, template = self._said(f, base=False)
        f.skip(4)
        named, has = f.take(16), f.u32()
        # Excel writes no string for a rule that has none (capture binary_twins)
        # by the specification, not captured: the text of a rule only the extension has
        text = f.wide() if f.at < len(f.data) else None
        if text is not None and template == 8:
            head += f' text="{attribute(text.decode("utf-16-le", "surrogatepass"))}"'
        head += f' id="{guid(named)}"' if has else ""
        said = "extLst/ext/conditionalFormattings/conditionalFormatting/cfRule/f"
        inside = "".join(self._wrapped("xm:f", *held, said) for held in formulas)
        return f"<x14:cfRule{head}>{inside}", "</x14:cfRule>"

    # by the specification, not captured: an extension's format in a record of its own kind
    def _look14(self, f: Fields) -> tuple[str, str]:
        """Its format.

        Excel writes the older kind of record, in a list of one (capture ``binary_twins``); the
        kind of its own that [MS-XLSB] 2.4.360 describes (1171) is read as described.
        """
        return f"<x14:dxf>{differential(f.data, f.part, 6)}</x14:dxf>", ""

    def _value14(self, f: Fields) -> tuple[str, str]:
        _, formulas = self._announced(f)
        name, number, above, _ = self._amount(f)
        said = "extLst/ext/conditionalFormattings/conditionalFormatting/cfRule/cfvo"
        inside = ""
        if formulas:
            inside = self._wrapped("xm:f", *formulas[0], said)
        elif name in ("num", "percent", "percentile"):
            double(number, f.part)
            # by the specification, not captured: how an extension's rule writes a number
            inside = f"<xm:f>{constant(number)}</xm:f>"
        head = f'<x14:cfvo type="{name}"' + (' gte="0"' if above else "")
        return f"{head}>{inside}</x14:cfvo>" if inside else f"{head}/>", ""

    def _color14(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        found = read_color(f)
        name = self._colors.pop(0) if self._colors else "color"
        return "" if found is None else found.xml(f"x14:{name}"), ""

    def _bar14(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        shortest, longest, shown, way, axis = f.u8(), f.u8(), f.u8(), f.u8(), f.u8()
        flags = f.u16()
        out = f' minLength="{shortest}"' if shortest != 10 else ""
        out += f' maxLength="{longest}"' if longest != 90 else ""
        # what a rule of the first version says itself, Excel does not say again (capture
        # binary_twins)
        # by the specification, not captured: a data bar only the extension has, without its values
        out += ' showValue="0"' if self._own and not shown else ""
        out += ' border="1"' if flags & 1 else ""
        out += ' gradient="0"' if not flags & 2 else ""
        if way:
            ways = ("context", "leftToRight", "rightToLeft")
            out += f' direction="{self._one(ways, way, "direction")}"'
        out += ' negativeBarColorSameAsPositive="1"' if not flags & 4 else ""
        out += ' negativeBarBorderColorSameAsPositive="0"' if flags & 8 else ""
        if axis:
            out += f' axisPosition="{self._one(("automatic", "middle", "none"), axis, "axis")}"'
        has = (self._own, flags & 1, flags & 4, flags & 9 == 9, axis != 2)
        self._colors = [name for name, held in zip(_BAR_COLORS, has, strict=True) if held]
        return f"<x14:dataBar{out}>", "</x14:dataBar>"

    def _icons14(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        out, flags = self._set(f)
        out += ' custom="1"' if flags & 1 else ""
        return f"<x14:iconSet{out}>", "</x14:iconSet>"

    def _icon14(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        icons, number = f.u32(), f.u32()
        name = "NoIcons" if icons == _NONE else self._one(ICONS, icons, "icon set")
        return f'<x14:cfIcon iconSet="{name}" iconId="{0 if number == _NONE else number}"/>', ""

    # Data validation --------------------------------------------------------------------------

    def _settings(self, f: Fields) -> str:
        """What the list of validations says for the sheet (``DVals``)."""
        closed, left, top = f.u16(), f.u32(), f.u32()
        out = ' disablePrompts="1"' if closed & 1 else ""
        out += f' xWindow="{left}"' if left else ""
        return out + (f' yWindow="{top}"' if top else "")

    def _checks(self, f: Fields) -> tuple[str, str]:
        return f"{self._lists.leave()}<dataValidations{self._settings(f)}>", "</dataValidations>"

    def _checked(self, flags: int, f: Fields) -> str:
        """A validation's attributes, from its bits and the strings behind them."""
        kind = flags & 15
        out = f' type="{self._one(_CHECKS, kind, "validation")}"' if kind else ""
        style = flags >> 4 & 7
        out += f' errorStyle="{self._one(_STYLES, style, "alert")}"' if style else ""
        mode = flags >> 10 & 255
        out += f' imeMode="{self._one(_INPUT, mode, "input mode")}"' if mode else ""
        compared = flags >> 20 & 15
        if compared and kind not in (0, 3, 7):
            out += f' operator="{self._one(_OPERATORS, compared + 1, "comparison")}"'
        for bit, name in ((8, "allowBlank"), (9, "showDropDown"), (18, "showInputMessage"),
                          (19, "showErrorMessage")):  # fmt: skip
            out += f' {name}="1"' if flags >> bit & 1 else ""
        return out + self._strings(f)

    def _strings(self, f: Fields) -> str:
        out = ""
        for name in ("errorTitle", "error", "promptTitle", "prompt"):
            text = f.text()
            out += f' {name}="{attribute(text)}"' if text else ""
        return out

    def _check(self, f: Fields) -> tuple[str, str]:
        flags = f.u32()
        where = self._placed(f)
        head = self._checked(flags, f)
        inside = ""
        for name in ("formula1", "formula2"):
            tokens, extra = f.formula()
            if tokens:
                inside += self._wrapped(
                    name, tokens, extra, f"dataValidations/dataValidation/{name}"
                )
        return f'<dataValidation{head} sqref="{where}">{inside}</dataValidation>', ""

    def _checks14(self, f: Fields) -> tuple[str, str]:
        f.skip(4)
        settings = self._settings(f)
        head, end = self._extension(_VALIDATIONS, "x14:dataValidations")
        return head[:-1] + settings + ">", end

    def _check14(self, f: Fields) -> tuple[str, str]:
        where, formulas = self._announced(f)
        flags = f.u32()
        head = self._checked(flags, f)
        names = [n for bit, n in ((24, "formula1"), (25, "formula2")) if flags >> bit & 1]
        inside = ""
        for name, held in zip(names, formulas, strict=False):
            said = f"extLst/ext/dataValidations/dataValidation/{name}"
            text = self._wrapped("xm:f", *held, said)
            inside += f"<x14:{name}>{text}</x14:{name}>" if text else ""
        inside += f"<xm:sqref>{where}</xm:sqref>"
        return f"<x14:dataValidation{head}>{inside}</x14:dataValidation>", ""

    # Sparklines -------------------------------------------------------------------------------

    def _groups(self, f: Fields) -> tuple[str, str]:
        return self._extension(EXT_SPARKLINES, "x14:sparklineGroups")

    def _group(self, f: Fields) -> tuple[str, str]:
        _, formulas = self._announced(f)
        flags = f.u16()
        colors = [read_color(f) for _ in _LINE_COLORS]
        most, least, weight, kind = f.f64(), f.f64(), f.f64(), f.u32()
        out = ""
        # an axis ends where each sparkline's values do, where the group's do, or at a number
        for name, limit, own, shared in (("max", most, 11, 13), ("min", least, 12, 14)):
            if flags >> own & 1:
                continue
            if flags >> shared & 1:
                out += f' {name}AxisType="group"'
            else:
                number = double(limit, f.part)
                out += f' manual{name.title()}="{number}" {name}AxisType="custom"'
        out += f' lineWeight="{double(weight, f.part)}"' if weight != 0.75 else ""
        if kind:
            out += f' type="{self._one(("line", "column", "stacked"), kind, "sparkline")}"'
        empty = flags >> 1 & 3
        if empty:
            out += f' displayEmptyCellsAs="{self._one(("zero", "gap", "span"), empty, "gap")}"'
        for bit, name in ((0, "dateAxis"), (3, "markers"), (4, "high"), (5, "low"), (6, "first"),
                          (7, "last"), (8, "negative"), (9, "displayXAxis"),
                          (10, "displayHidden"), (15, "rightToLeft")):  # fmt: skip
            out += f' {name}="1"' if flags >> bit & 1 else ""
        inside = "".join(
            color.xml(f"x14:{name}")
            for name, color in zip(_LINE_COLORS, colors, strict=True)
            if color is not None
        )
        if formulas:
            self._base, self._where = (0, 0), ""
            said = "extLst/ext/sparklineGroups/sparklineGroup/f"
            inside += self._wrapped("xm:f", *formulas[0], said)
        return f"<x14:sparklineGroup{out}>{inside}", "</x14:sparklineGroup>"

    def _line(self, f: Fields) -> tuple[str, str]:
        where, formulas = self._announced(f)
        self._base = (0, 0)  # the data is where the formula says (capture binary_twins)
        said = "extLst/ext/sparklineGroups/sparklineGroup/sparklines/sparkline/f"
        text = self._wrapped("xm:f", *formulas[0], said) if formulas else ""
        return f"<x14:sparkline>{text}<xm:sqref>{where}</xm:sqref></x14:sparkline>", ""

    # Hyperlinks -------------------------------------------------------------------------------

    def _link(self, f: Fields) -> tuple[str, str]:
        where, _ = cell_ranges(f, 1)
        out = f' ref="{where}"'
        for name in ("r:id", "location", "tooltip", "display"):
            text = f.text()
            out += f' {name}="{attribute(text)}"' if text else ""
        return f"{self._lists.enter('hyperlinks')}<hyperlink{out}/>", ""
