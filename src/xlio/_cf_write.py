"""Conditional formats added to a sheet, as Excel saves them.

Behind ``xlio.edit.Sheet.add_conditional_format``, which takes the reader's :class:`xlio.Rule`.
What Excel saves (capture ``add_parts``, both platforms, its eight kinds of rule):

- each format a ``<conditionalFormatting sqref>`` holding its ``<cfRule>``, attributes in the
  schema's order (``type``, ``dxfId``, ``priority``, ``stopIfTrue``, ..., ``rank``) with their
  defaults left out, then its formulas, color scale, data bar or icon set;
- each rule with a format its own differential format, appended to ``dxfs`` (Excel gives no two
  rules one ``dxf``, identical or not), in Excel's ``dxf`` form;
- a data bar with Excel 2010's fields twice: the base rule, whose ``extLst`` holds an ``x14:id``,
  and an ``x14:cfRule`` with that id in the sheet's conditional-formatting extension, with
  ``xm:sqref``;
- priorities 1, 2, ... across the sheet, and the formats in priority order.

Priority, where a format goes and the ``dxf`` numbers follow one rule: a rule added comes first,
in priority and in place (the formats and extension entries the sheet holds after it, their
priorities moved down), and its ``dxf`` is the next one. Adding the capture's eight rules, the
last first, gives Excel's saved form, ``dxf`` numbers included. Where Excel itself puts a rule it
adds is still to be captured.

A rule's ``priority``, ``dxf_id``, ``id`` and ``source`` are not written (the writer makes
them); a rule from the extension alone (``extension``) is written in the extension, with its
formulas in ``xm:f`` and its format inline. Formulas in file form, never parsed.
"""

from __future__ import annotations

import re
import uuid
from collections.abc import Callable, Sequence
from dataclasses import dataclass, field

from xlio import ns
from xlio._clear import Box, ref_of
from xlio._conditional import Cfvo, ColorScale, DataBar, IconSet, Rule
from xlio._extlist import add_entry, entry_span
from xlio._restyle import _ALIGN_ORDER, _FONT_ORDER, color_element
from xlio._styles import (
    Alignment,
    Border,
    BorderSide,
    DifferentialFormat,
    Font,
    GradientFill,
    PatternFill,
    Protection,
)

__all__ = ["FormatStep", "dxf_record", "prepare"]

X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
# The worksheet's children after conditionalFormatting (ECMA-376 Part 1, 18.3.1.99).
AFTER = ("dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
         "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches",
         "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF",
         "picture", "oleObjects", "controls", "webPublishItems", "tableParts",
         "extLst")  # fmt: skip
_PRIORITY = re.compile(rb'(<(?:[\w.-]+:)?cfRule\b[^>]*?\bpriority=")(\d+)(")')


@dataclass
class FormatStep:
    """A rule over ``areas``; ``dxf_id`` keeps the format's index once it is made."""

    areas: list[Box]
    rule: Rule
    dxf_id: int | None = field(default=None)


def _esc(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _text(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _number(value: float) -> str:
    return str(int(value)) if value == int(value) else repr(value)


def _uid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


# Differential formats --------------------------------------------------------------------------


def _font(f: Font) -> str:
    c: dict[str, str] = {}
    for name, on in (("b", f.bold), ("i", f.italic), ("strike", f.strike),
                     ("condense", f.condense), ("extend", f.extend), ("outline", f.outline),
                     ("shadow", f.shadow)):  # fmt: skip
        if on:
            c[name] = f"<{name}/>"
    if f.underline is not None and f.underline != "none":
        c["u"] = "<u/>" if f.underline == "single" else f'<u val="{f.underline}"/>'
    if f.vert_align is not None:
        c["vertAlign"] = f'<vertAlign val="{f.vert_align}"/>'
    if f.size is not None:
        c["sz"] = f'<sz val="{_number(f.size)}"/>'
    if f.color is not None:
        c["color"] = color_element("color", f.color)
    if f.name is not None:
        c["name"] = f'<name val="{_esc(f.name)}"/>'
    if f.family is not None:
        c["family"] = f'<family val="{f.family}"/>'
    if f.charset is not None:
        c["charset"] = f'<charset val="{f.charset}"/>'
    if f.scheme is not None:
        c["scheme"] = f'<scheme val="{f.scheme}"/>'
    return "<font>" + "".join(c[n] for n in _FONT_ORDER if n in c) + "</font>"


def _fill(fill: PatternFill | GradientFill) -> str:
    if isinstance(fill, PatternFill):
        pattern = f' patternType="{fill.pattern}"' if fill.pattern is not None else ""
        colors = "".join(color_element(n, c) for n, c in (("fgColor", fill.foreground),
                                                           ("bgColor", fill.background))
                         if c is not None)  # fmt: skip
        inner = (
            f"<patternFill{pattern}>{colors}</patternFill>"
            if colors
            else (f"<patternFill{pattern}/>")
        )
        return f"<fill>{inner}</fill>"
    attrs = "" if fill.type == "linear" else f' type="{fill.type}"'
    for name, value in (("degree", fill.degree), ("left", fill.left), ("right", fill.right),
                        ("top", fill.top), ("bottom", fill.bottom)):  # fmt: skip
        if value:
            attrs += f' {name}="{_number(value)}"'
    stops = "".join(
        f'<stop position="{_number(s.position)}">'
        + (color_element("color", s.color) if s.color is not None else "")
        + "</stop>"
        for s in fill.stops
    )
    return f"<fill><gradientFill{attrs}>{stops}</gradientFill></fill>"


def _alignment(a: Alignment) -> str:
    values = {"horizontal": a.horizontal, "vertical": a.vertical,
              "textRotation": a.text_rotation or None, "wrapText": "1" if a.wrap_text else None,
              "indent": a.indent or None, "relativeIndent": a.relative_indent or None,
              "justifyLastLine": "1" if a.justify_last_line else None,
              "shrinkToFit": "1" if a.shrink_to_fit else None,
              "readingOrder": a.reading_order or None}  # fmt: skip
    return (
        "<alignment"
        + "".join(f' {k}="{values[k]}"' for k in _ALIGN_ORDER if values.get(k) is not None)
        + "/>"
    )


def _side(name: str, side: BorderSide) -> str:
    if side.style == "none" and side.color is None:
        return f"<{name}/>"
    style = f' style="{side.style}"' if side.style != "none" else ""
    color = color_element("color", side.color) if side.color is not None else ""
    return f"<{name}{style}>{color}</{name}>"


def _border(b: Border) -> str:
    attrs = ""
    if b.diagonal_up:
        attrs += ' diagonalUp="1"'
    if b.diagonal_down:
        attrs += ' diagonalDown="1"'
    if not b.outline:
        attrs += ' outline="0"'
    sides = (("left", b.left), ("right", b.right), ("top", b.top), ("bottom", b.bottom),
             ("diagonal", b.diagonal), ("vertical", b.vertical),
             ("horizontal", b.horizontal))  # fmt: skip
    return (
        f"<border{attrs}>" + "".join(_side(n, s) for n, s in sides if s is not None) + ("</border>")
    )


def _protection(p: Protection) -> str:
    attrs = ("" if p.locked else ' locked="0"') + (' hidden="1"' if p.hidden else "")
    return f"<protection{attrs}/>"


def dxf_record(d: DifferentialFormat, number_format_id: Callable[[str], int]) -> str:
    """``<dxf>`` for ``d``, children in the schema's order, each as Excel writes it in a dxf.

    A font's flags are written when set (``<b/>``): a ``dxf`` that turns bold off
    (``<b val="0"/>``) is read as one that leaves it, and written so. ``number_format_id`` gives
    a code's id when ``d`` has a code but no id.

    Raises:
        ValueError: A number format id without its code.
    """
    out = ""
    if d.font is not None:
        out += _font(d.font)
    if d.number_format is not None or d.number_format_id is not None:
        if d.number_format is None:
            raise ValueError("a differential format's number format needs its code")
        nid = (
            d.number_format_id
            if d.number_format_id is not None
            else number_format_id(d.number_format)
        )
        out += f'<numFmt numFmtId="{nid}" formatCode="{_esc(d.number_format)}"/>'
    if d.fill is not None:
        out += _fill(d.fill)
    if d.alignment is not None:
        out += _alignment(d.alignment)
    if d.protection is not None:
        out += _protection(d.protection)
    if d.border is not None:
        out += _border(d.border)
    return f"<dxf>{out}</dxf>" if out else "<dxf/>"


# Rules -----------------------------------------------------------------------------------------


def _check(rule: Rule) -> None:
    if rule.type is None:
        raise ValueError("a conditional format's rule needs a type")
    visual = {"colorScale": rule.color_scale, "dataBar": rule.data_bar,
              "iconSet": rule.icon_set}  # fmt: skip
    if rule.type in visual:
        if visual[rule.type] is None:
            raise ValueError(f"a {rule.type} rule needs its {rule.type}")
        if rule.dxf is not None:
            raise ValueError(f"a {rule.type} rule takes no format")
    if rule.x14 is not None and (rule.extension or rule.x14.type != rule.type):
        raise ValueError("a rule's extension twin must be of its type, on a base rule")


def _rule_attrs(rule: Rule, dxf_id: int | None, priority: int | None) -> str:
    assert rule.type is not None
    pairs = [("type", rule.type), ("dxfId", dxf_id), ("priority", priority),
             ("stopIfTrue", "1" if rule.stop_if_true else None),
             ("aboveAverage", "0" if not rule.above_average else None),
             ("percent", "1" if rule.percent else None),
             ("bottom", "1" if rule.bottom else None),
             ("operator", rule.operator), ("text", rule.text), ("timePeriod", rule.time_period),
             ("rank", rule.rank), ("stdDev", rule.std_dev),
             ("equalAverage", "1" if rule.equal_average else None)]  # fmt: skip
    return "".join(f' {k}="{_esc(str(v))}"' for k, v in pairs if v is not None)


def _cfvo(c: Cfvo, x14: bool) -> str:
    if c.type is None:
        raise ValueError("a threshold needs a type")
    gte = "" if c.gte else ' gte="0"'
    if not x14:
        val = f' val="{_esc(c.value)}"' if c.value is not None else ""
        return f'<cfvo type="{c.type}"{val}{gte}/>'
    if c.value is None:
        return f'<x14:cfvo type="{c.type}"{gte}/>'
    return f'<x14:cfvo type="{c.type}"{gte}><xm:f>{_text(c.value)}</xm:f></x14:cfvo>'


def _color_scale(s: ColorScale) -> str:
    return ("<colorScale>" + "".join(_cfvo(c, False) for c in s.cfvos)
            + "".join(color_element("color", c) for c in s.colors) + "</colorScale>")  # fmt: skip


def _bar_attrs(b: DataBar, x14: bool) -> str:
    pairs: list[tuple[str, object, object]] = [("minLength", b.min_length, 10),
             ("maxLength", b.max_length, 90),
             ("showValue", int(b.show_value), 1)]  # fmt: skip
    if x14:
        pairs += [("border", int(b.border), 0), ("gradient", int(b.gradient), 1),
                  ("direction", b.direction, "context"),
                  ("negativeBarColorSameAsPositive", int(b.negative_bar_color_same_as_positive), 0),
                  ("negativeBarBorderColorSameAsPositive",
                   int(b.negative_bar_border_color_same_as_positive), 1),
                  ("axisPosition", b.axis_position, "automatic")]  # fmt: skip
    return "".join(f' {k}="{v}"' for k, v, default in pairs if v != default)


def _data_bar(b: DataBar) -> str:
    color = color_element("color", b.color) if b.color is not None else ""
    cfvos = "".join(_cfvo(c, False) for c in b.cfvos)
    return f"<dataBar{_bar_attrs(b, False)}>{cfvos}{color}</dataBar>"


def _x14_data_bar(b: DataBar) -> str:
    colors = "".join(color_element(f"x14:{n}", c) for n, c in (
        ("fillColor", b.color), ("borderColor", b.border_color),
        ("negativeFillColor", b.negative_fill_color),
        ("negativeBorderColor", b.negative_border_color), ("axisColor", b.axis_color),
    ) if c is not None)  # fmt: skip
    cfvos = "".join(_cfvo(c, True) for c in b.cfvos)
    return f"<x14:dataBar{_bar_attrs(b, True)}>{cfvos}{colors}</x14:dataBar>"


def _icon_attrs(s: IconSet, x14: bool) -> str:
    attrs = f' iconSet="{_esc(s.icon_set)}"' if s.icon_set != "3TrafficLights1" else ""
    attrs += "" if s.show_value else ' showValue="0"'
    attrs += "" if s.percent else ' percent="0"'
    attrs += ' reverse="1"' if s.reverse else ""
    if s.custom:
        if not x14:
            raise ValueError("custom icons are written in the extension")
        attrs += ' custom="1"'
    return attrs


def _icon_set(s: IconSet, x14: bool) -> str:
    tag = "x14:iconSet" if x14 else "iconSet"
    body = "".join(_cfvo(c, x14) for c in s.cfvos)
    if x14:
        body += "".join(f'<x14:cfIcon iconSet="{_esc(n)}" iconId="{k}"/>' for n, k in s.icons)
    return f"<{tag}{_icon_attrs(s, x14)}>{body}</{tag}>"


def base_rule(p: str, rule: Rule, dxf_id: int | None, priority: int, twin_id: str | None) -> str:
    """The ``<cfRule>`` Excel writes for ``rule`` (``p``: the main namespace's prefix)."""
    body = "".join(f"<{p}formula>{_text(f)}</{p}formula>" for f in rule.formulas)
    if rule.color_scale is not None:
        body += _color_scale(rule.color_scale)
    if rule.data_bar is not None:
        body += _data_bar(rule.data_bar)
    if rule.icon_set is not None:
        body += _icon_set(rule.icon_set, False)
    if p:  # the visual elements in the sheet's prefix
        body = re.sub(r"<(/?)(colorScale|dataBar|iconSet|cfvo|color)\b", rf"<\1{p}\2", body)
    if twin_id is not None:
        body += (f'<{p}extLst><{p}ext uri="{ns.EXT_CONDITIONAL_FORMATTING_ID}" xmlns:x14="{X14}">'
                 f"<x14:id>{twin_id}</x14:id></{p}ext></{p}extLst>")  # fmt: skip
    attrs = _rule_attrs(rule, dxf_id, priority)
    return f"<{p}cfRule{attrs}>{body}</{p}cfRule>" if body else f"<{p}cfRule{attrs}/>"


def x14_rule(
    rule: Rule, rule_id: str, priority: int | None, dxf: str | None, main_prefix: str
) -> str:
    """The ``<x14:cfRule>`` for ``rule``: a twin (``priority`` ``None``) or a rule of its own."""
    attrs = _rule_attrs(rule, None, priority) + f' id="{rule_id}"'
    body = "".join(f"<xm:f>{_text(f)}</xm:f>" for f in rule.formulas)
    if rule.data_bar is not None:
        body += _x14_data_bar(rule.data_bar)
    if rule.icon_set is not None:
        body += _icon_set(rule.icon_set, True)
    if rule.color_scale is not None:
        body += re.sub(r"<(/?)(colorScale|color)\b", r"<\1x14:\2",
                       "<colorScale>" + "".join(_cfvo(c, True) for c in rule.color_scale.cfvos)
                       + "".join(color_element("color", c) for c in rule.color_scale.colors)
                       + "</colorScale>")  # fmt: skip
    if dxf is not None:
        inner = re.sub(r"<(/?)(?!dxf\b)(\w+)", rf"<\1{main_prefix}\2", dxf[5:-6]) if dxf != (
            "<dxf/>") else ""  # fmt: skip
        body += f"<x14:dxf>{inner}</x14:dxf>"
    return f"<x14:cfRule{attrs}>{body}</x14:cfRule>"


def _sqref(areas: Sequence[Box]) -> str:
    return " ".join(ref_of(a) for a in areas)


def _bump(element: bytes, by: int) -> bytes:
    return _PRIORITY.sub(lambda m: m[1] + str(int(m[2]) + by).encode() + m[3], element)


def prepare(
    steps: Sequence[FormatStep], add_dxf: Callable[[str], int],
    number_format_id: Callable[[str], int],
) -> tuple[
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:  # fmt: skip
    """The hooks and inserts that add ``steps``' rules, the last first.

    ``add_dxf`` appends a ``<dxf>`` to the workbook's and gives its index; a step that has its
    index already (a package read back, then saved) keeps it.
    """
    for step in steps:
        _check(step.rule)
        if not step.areas:
            raise ValueError("a conditional format needs a range")
    for step in steps:
        if step.rule.dxf is not None and not step.rule.extension and step.dxf_id is None:
            step.dxf_id = add_dxf(dxf_record(step.rule.dxf, number_format_id))
    order = list(reversed(steps))  # the last added comes first
    count = len(order)
    base = [(k + 1, s) for k, s in enumerate(order) if not s.rule.extension]
    twins = {id(s): _uid() for _, s in base if s.rule.x14 is not None}
    x14_items = [(k + 1, s) for k, s in enumerate(order) if s.rule.extension or id(s) in twins]
    done = {"base": False, "x14": False}

    def made(prefix: bytes) -> bytes:
        if done["base"]:
            return b""
        done["base"] = True
        p = prefix.decode()
        return "".join(
            f'<{p}conditionalFormatting sqref="{_sqref(s.areas)}">'
            f"{base_rule(p, s.rule, s.dxf_id, k, twins.get(id(s)))}</{p}conditionalFormatting>"
            for k, s in base
        ).encode()

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        return made(prefix) + _bump(element, count)

    hooks: dict[str, Callable[[bytes, bytes], bytes | None]] = {"conditionalFormatting": hook}
    inserts: dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]] = {
        "conditionalFormatting": (AFTER, made)
    }

    def x14_made(prefix: bytes) -> bytes:
        p = prefix.decode()
        out = ""
        for k, s in x14_items:
            if s.rule.extension:
                dxf = dxf_record(s.rule.dxf, number_format_id) if s.rule.dxf is not None else None
                rule = x14_rule(s.rule, _uid(), k, dxf, p)
            else:
                assert s.rule.x14 is not None
                rule = x14_rule(s.rule.x14, twins[id(s)], None, None, p)
            sqref = f"<xm:sqref>{_sqref(s.areas)}</xm:sqref>"
            out += (f'<x14:conditionalFormatting xmlns:xm="{XM}">{rule}{sqref}'
                    "</x14:conditionalFormatting>")  # fmt: skip
        return out.encode()

    uri = ns.EXT_CONDITIONAL_FORMATTINGS

    def ext_hook(element: bytes, prefix: bytes) -> bytes | None:
        span = entry_span(element, uri)
        if span is None:
            if not x14_items:
                return None
            entry = (f'<{prefix.decode()}ext uri="{uri}" xmlns:x14="{X14}">'
                     "<x14:conditionalFormattings>").encode() + x14_made(prefix) + (
                b"</x14:conditionalFormattings></" + prefix + b"ext>")  # fmt: skip
            return add_entry(element, prefix, uri, entry)
        start, end = span
        entry = _bump(element[start:end], count)
        if x14_items:
            if f'xmlns:x14="{X14}"'.encode() not in entry:
                raise ValueError("the sheet's format extension names its namespace otherwise")
            block = re.search(rb"<x14:conditionalFormattings\b[^>]*?(/?)>", entry)
            if block is None:
                raise ValueError("the sheet's format extension is not as Excel writes it")
            if block[1]:
                entry = (entry[: block.start()] + b"<x14:conditionalFormattings>"
                         + x14_made(prefix) + b"</x14:conditionalFormattings>"
                         + entry[block.end() :])  # fmt: skip
            else:
                entry = entry[: block.end()] + x14_made(prefix) + entry[block.end() :]
        return element[:start] + entry + element[end:]

    def ext_insert(prefix: bytes) -> bytes:
        return ext_hook(b"", prefix) or b""

    hooks["extLst"] = ext_hook
    inserts["extLst"] = ((), ext_insert)
    return hooks, inserts
