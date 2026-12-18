"""A pivot table's definition changed to another, as Excel changes one that exists.

Excel writes a setting, a value field or an item changed by the attributes and elements that say it
and leaves the others (capture ``pivot_changes``: Excel for Windows' settings and values, Excel for
Mac's items), computes the table over the records its cache holds and stamps no refresh. The items,
the lines and the cells are the refresh's (``_pivot_write.table_xml``), the table's own formats
follow their items (``_pivot_formats.remapped_xml``); this writes the rest.
"""

from __future__ import annotations

import dataclasses
import re
import xml.etree.ElementTree as ET
from collections.abc import Mapping, Sequence
from xml.sax.saxutils import unescape

from xlio import _pivot_moves
from xlio._cells import unescape as x_unescape
from xlio._pivot import (
    _NO_INDENT,
    OPTIONS,
    Axis,
    CacheValue,
    DataField,
    PivotCache,
    PivotField,
    PivotSource,
    PivotTable,
)
from xlio._pivot_write import (
    _SUBTOTAL_ATTRIBUTES,
    _WORDS,
    TableBuild,
    _esc,
    _new_data_field_xml,
    _new_field_xml,
    data_field_names,
    style_xml,
    with_auto_refresh,
    with_table_extension,
    with_values_row,
)

_VALUES = -2
_NEIGHBORS = (1048828, 1048829, 1048832)
"""``base_item``: the previous item, the next one, none."""
_EVERYWHERE = ("percentOfTotal", "percentOfRow", "percentOfCol", "index", "percentOfParentRow",
               "percentOfParentCol")  # fmt: skip
"""Values shown relative to a total, whatever ``base_field`` says."""
# The attributes of pivotTableDefinition and pivotField in the schema's order, which Excel writes.
_TABLE_ORDER = (
    "name", "cacheId", "dataOnRows", "dataPosition", "autoFormatId", "applyNumberFormats",
    "applyBorderFormats", "applyFontFormats", "applyPatternFormats", "applyAlignmentFormats",
    "applyWidthHeightFormats", "dataCaption", "grandTotalCaption", "errorCaption", "showError",
    "missingCaption", "showMissing", "pageStyle", "pivotTableStyle", "vacatedStyle", "tag",
    "updatedVersion", "minRefreshableVersion", "asteriskTotals", "showItems", "editData",
    "disableFieldList", "showCalcMbrs", "visualTotals", "showMultipleLabel", "showDataDropDown",
    "showDrill", "printDrill", "showMemberPropertyTips", "showDataTips", "enableWizard",
    "enableDrill", "enableFieldProperties", "preserveFormatting", "useAutoFormatting",
    "pageWrap", "pageOverThenDown", "subtotalHiddenItems", "rowGrandTotals", "colGrandTotals",
    "fieldPrintTitles", "itemPrintTitles", "mergeItem", "showDropZones", "createdVersion",
    "indent", "showEmptyRow", "showEmptyCol", "showHeaders", "compact", "outline",
    "outlineData", "compactData", "published", "gridDropZones", "immersive",
    "multipleFieldFilters", "chartFormat", "rowHeaderCaption", "colHeaderCaption",
    "fieldListSortAscending", "mdxSubqueries", "customListSort",
)  # fmt: skip
_FIELD_ORDER = (
    "name", "axis", "dataField", "subtotalCaption", "showDropDowns", "hiddenLevel",
    "uniqueMemberProperty", "compact", "allDrilled", "numFmtId", "outline", "subtotalTop",
    "dragToRow", "dragToCol", "multipleItemSelectionAllowed", "dragToPage", "dragToData",
    "dragOff", "showAll", "insertBlankRow", "serverField", "insertPageBreak", "autoShow",
    "topAutoShow", "hideNewItems", "measureFilter", "includeNewItemsInFilter", "itemPageCount",
    "sortType", "dataSourceSort", "nonAutoSortDefault", "rankBy", "defaultSubtotal",
    "sumSubtotal", "countASubtotal", "avgSubtotal", "maxSubtotal", "minSubtotal",
    "productSubtotal", "countSubtotal", "stdDevSubtotal", "stdDevPSubtotal", "varSubtotal",
    "varPSubtotal", "showPropCell", "showPropTip", "showPropAsCaption",
    "defaultAttributeDrillState",
)  # fmt: skip
_FIELD = re.compile(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", re.S)
_AFTER = ("pivotFields", "rowFields", "rowItems", "colFields", "colItems", "pageFields",
          "dataFields", "formats", "conditionalFormats", "chartFormats", "pivotHierarchies",
          "pivotTableStyleInfo", "filters", "rowHierarchiesUsage", "colHierarchiesUsage",
          "extLst")  # fmt: skip
"""The definition's children after its location, in the schema's order."""


def with_attributes(head: bytes, changes: Mapping[str, str | None], order: Sequence[str]) -> bytes:
    """A start tag with attributes set, or gone (``None``), a new one in its place in ``order``."""
    for name, value in changes.items():
        found = re.search(rb'\s%s="[^"]*"' % name.encode(), head)
        made = b"" if value is None else f' {name}="{_esc(value)}"'.encode()
        if found is not None:
            head = head[: found.start()] + made + head[found.end() :]
            continue
        if not made:
            continue
        before = set(order[: order.index(name)])
        at = re.match(rb"<[\w:]+", head)
        assert at is not None
        place = at.end()
        for m in re.finditer(rb'\s([\w:]+)="[^"]*"', head):
            if m[1].decode() in before or b":" in m[1] or m[1] == b"xmlns":
                place = m.end()
        head = head[:place] + made + head[place:]
    return head


def _field_changes(old: PivotField, new: PivotField) -> dict[str, str | None]:
    """The attributes of a field that say what differs, ``None`` one Excel leaves out."""
    out: dict[str, str | None] = {}

    def say(name: str, was: object, now: object, value: str | None) -> None:
        if was != now:
            out[name] = value

    say("name", old.caption, new.caption, new.caption)
    say("axis", old.axis, new.axis, new.axis)
    say("dataField", old.data_field, new.data_field, "1" if new.data_field else None)
    say("compact", old.compact, new.compact, None if new.compact else "0")
    say("numFmtId", old.number_format, new.number_format,
        str(new.number_format) if new.number_format else None)  # fmt: skip
    say("outline", old.outline, new.outline, None if new.outline else "0")
    say("subtotalTop", old.subtotal_top, new.subtotal_top, None if new.subtotal_top else "0")
    say("multipleItemSelectionAllowed", old.multiple_items, new.multiple_items,
        "1" if new.multiple_items else None)  # fmt: skip
    say("showAll", old.show_all, new.show_all, None if new.show_all else "0")
    say("insertBlankRow", old.blank_line, new.blank_line, "1" if new.blank_line else None)
    say("insertPageBreak", old.page_break, new.page_break, "1" if new.page_break else None)
    say("includeNewItemsInFilter", old.include_new_items, new.include_new_items,
        "1" if new.include_new_items else None)  # fmt: skip
    say("sortType", old.sort_type, new.sort_type,
        None if new.sort_type == "manual" else new.sort_type)  # fmt: skip
    if set(old.subtotals) != set(new.subtotals):
        out["defaultSubtotal"] = None if new.subtotals else "0"
        for s in _SUBTOTAL_ATTRIBUTES:
            say(f"{s}Subtotal", s in old.subtotals, s in new.subtotals,
                "1" if s in new.subtotals else None)  # fmt: skip
    return out


def _field(element: bytes, k: int, old: PivotField, new: PivotField) -> bytes:
    """A field's element with what differs between ``old`` and ``new``, its items aside."""
    head = re.match(rb"<pivotField\b[^>]*?(/?)>", element)
    assert head is not None
    start = head[0].removesuffix(b"/>").removesuffix(b">")
    body = element[head.end() : len(element) - len(b"</pivotField>")] if not head[1] else b""
    start = with_attributes(start, _field_changes(old, new), _FIELD_ORDER)
    build = TableBuild((), (), (), (), ())
    fresh = _new_field_xml(k, new, build).encode()
    if set(old.subtotals) != set(new.subtotals):  # the items' last ones say them
        tails = [f'<item t="{s}"/>' for s in ("default", *_SUBTOTAL_ATTRIBUTES)
                 if s in new.subtotals]  # fmt: skip
        body = re.sub(rb'<item\b[^>]*\bt="[^"]*"[^>]*/>', b"", body)
        body = body.replace(b"</items>", "".join(tails).encode() + b"</items>", 1)
    closed = {i.type for i in new.items if i.type != "data" and not i.show_details}
    if closed != {i.type for i in old.items if i.type != "data" and not i.show_details}:
        body = re.sub(  # the subtotals of a field collapsed whole (Expand or Collapse Field)
            rb'<item\b[^>]*\bt="(\w+)"[^>]*/>',
            lambda m: (b'<item sd="0" t="%s"/>' if m[1].decode() in closed else b'<item t="%s"/>')
            % m[1], body,
        )  # fmt: skip
    for tag, changed in (
        (rb"autoSortScope", old.sort_by != new.sort_by),
        (rb"extLst", old.repeat_labels != new.repeat_labels),
    ):
        if not changed:
            continue
        pattern = re.compile(rb"<%s\b.*?</%s>" % (tag, tag), re.S)
        made = pattern.search(fresh)
        if tag == b"extLst" and (held := pattern.search(body)) and held[0].count(b"<ext ") > 1:
            raise ValueError(f"field {new.name!r} has extensions beside its repeated labels")
        body = pattern.sub(b"", body, count=1)
        if made is not None:
            at = body.find(b"<extLst") if tag == b"autoSortScope" else -1
            at = len(body) if at < 0 else at
            body = body[:at] + made[0] + body[at:]
    return start + (b">" + body + b"</pivotField>" if body else b"/>")


def _block(data: bytes, tag: str, entries: Sequence[str]) -> bytes:
    """The definition with its ``tag`` list holding ``entries``, in its place; none, and none."""
    name = tag.encode()
    made = f'<{tag} count="{len(entries)}">{"".join(entries)}</{tag}>'.encode() if entries else b""
    held = re.search(rb"<%s\b[^>]*?(?:/>|>.*?</%s>)" % (name, name), data, re.S)
    if held is not None:
        return data[: held.start()] + made + data[held.end() :]
    if not made:
        return data
    start = data.index(b"</pivotFields>")
    later = "|".join(_AFTER[_AFTER.index(tag) + 1 :]).encode()
    after = re.search(rb"<(?:%s)\b|</pivotTableDefinition>" % later, data[start:])
    if after is None:
        raise ValueError("the pivot table definition is not as Excel writes it")
    at = start + after.start()
    return data[:at] + made + data[at:]


def _data_field(d: DataField, old: DataField | None, element: bytes | None) -> str:
    """A data field's element: the stored one where nothing differs, else as Excel writes it."""
    return element.decode() if element is not None and d == old else _new_data_field_xml(d)


def _placed(
    old: PivotTable, new: PivotTable, source: Mapping[str, Sequence[CacheValue]]
) -> PivotTable:
    """``new`` with what follows from the rest of it.

    Each field's ``axis`` and ``data_field`` where it keeps the old table's, the data fields'
    names left to Excel, the values field's place (last on the columns, where two data fields have
    none).
    """
    data = list(new.data_fields)
    names = [f.name for f in new.cache.fields]
    if any(not d.name and d not in old.data_fields for d in data):
        # a calculated field has no values of its own: numbers, as in a build (tests/files/
        # pivot_calc); one grouping adds, its groups
        values = {**{f.name: f.group.items if f.group is not None else ()
                     for f in new.cache.fields if f.name not in source}, **source}  # fmt: skip
        made = data_field_names([(names[d.field], d.function)
                                 for d in data if 0 <= d.field < len(names)], values)  # fmt: skip
        taken = {d.name.casefold() for d in data if d.name}
        for k, d in enumerate(data):  # one the file leaves without a name keeps none
            if d.name or d in old.data_fields or len(made) != len(data):
                continue
            base = re.sub(r"\d+$", "", made[k]) if made[k].casefold() in taken else made[k]
            name, n = made[k], 1
            while name.casefold() in taken:
                n += 1
                name = f"{base}{n}"
            taken.add(name.casefold())
            data[k] = dataclasses.replace(d, name=name)
    rows, columns = list(new.row_fields), list(new.column_fields)
    if len(data) > 1 and _VALUES not in (*rows, *columns):
        side = rows if new.data_on_rows else columns  # its old place (capture pivot_field_moves)
        at = old._data_position if new.data_on_rows == old.data_on_rows else None
        side.insert(len(side) if at is None else at, _VALUES)
    if len(data) < 2:
        rows = [k for k in rows if k != _VALUES]
        columns = [k for k in columns if k != _VALUES]
    on: dict[int, Axis] = {p.field: "axisPage" for p in new.page_fields}
    on.update(dict.fromkeys((k for k in columns if k >= 0), "axisCol"))
    on.update(dict.fromkeys((k for k in rows if k >= 0), "axisRow"))
    shown = {d.field for d in data}
    fields = []
    for k, (was, f) in enumerate(zip(old.fields, new.fields, strict=True)):
        axis = on.get(k) if f.axis == was.axis else f.axis
        used = k in shown if f.data_field == was.data_field else f.data_field
        # a field with items hidden comes to the page fields with several chosen, which stays
        several = f.multiple_items or (
            axis == "axisPage" != was.axis and any(i.hidden for i in f.items))  # fmt: skip
        fields.append(dataclasses.replace(f, axis=axis, data_field=used, multiple_items=several))
    return dataclasses.replace(
        new, data_fields=tuple(data), row_fields=tuple(rows), column_fields=tuple(columns),
        fields=tuple(fields),
    )  # fmt: skip


def _refused(old: PivotTable, new: PivotTable) -> None:
    """Refuse a definition that contradicts itself, naming where."""
    names = [f.name for f in old.cache.fields]
    count, data = len(names), new.data_fields

    def field(k: int, where: str) -> str:
        if not 0 <= k < count:
            raise ValueError(f"{where} names field {k}, and the pivot cache has {count}")
        return repr(names[k])

    placed: dict[int, str] = {}
    pages = tuple(p.field for p in new.page_fields)
    axes = (("the rows", new.row_fields), ("the columns", new.column_fields),
            ("the page fields", pages))  # fmt: skip
    for where, fields in axes:
        for k in fields:
            if k == _VALUES and where != "the page fields":
                if k in placed:
                    raise ValueError(f"the values field both on {placed[k]} and on {where}")
            else:
                name = field(k, where)
                if k in placed:
                    raise ValueError(f"field {name} both on {placed[k]} and on {where}"
                                     if placed[k] != where else f"field {name} twice on {where}"
                                     )  # fmt: skip
            placed[k] = where
    for d in data:
        name = field(d.field, f"data field {d.name!r}")
        if d.function not in _WORDS:
            raise ValueError(f"data field {d.name!r} summarized by {d.function!r}")
        if d.show_data_as not in ("normal", *_EVERYWHERE) and d.base_field != -1:
            base = field(d.base_field, f"data field {d.name!r}'s base_field")
            items = [i for i in new.fields[d.base_field].items if i.type == "data"]
            if d.base_item not in _NEIGHBORS and not 0 <= d.base_item < max(len(items), 1):
                raise ValueError(f"data field {d.name!r}'s base_item {d.base_item}, and field "
                                 f"{base} has {len(items)} items")  # fmt: skip
    held: dict[str, str] = {}
    for d in data:
        if d.name.casefold() in held:
            raise ValueError(f"two data fields named {d.name!r}")
        held[d.name.casefold()] = d.name
    captions: dict[str, str] = {}
    for k, f in enumerate(new.fields):
        at_place = placed.get(k)
        said = {"the rows": "axisRow", "the columns": "axisCol", "the page fields": "axisPage"}
        if f.axis != (said[at_place] if at_place else None):
            raise ValueError(f"field {names[k]!r} of axis {f.axis!r}, and "
                             + (f"on {at_place}" if at_place else "on no axis"))  # fmt: skip
        if f.data_field != any(d.field == k for d in data):
            raise ValueError(f"field {names[k]!r} with data_field {f.data_field}, and "
                             + ("no" if f.data_field else "a") + " data field of it")  # fmt: skip
        shown = (names[k] if f.caption is None else f.caption).casefold()
        if shown in held or shown in captions:
            other = held.get(shown) or captions[shown]
            raise ValueError(f"field {names[k]!r} under the name of {other!r}")
        captions[shown] = names[k]
        if f.sort_by is not None:
            if not 0 <= f.sort_by.data_field < len(data):
                raise ValueError(f"field {names[k]!r} sorted by data field {f.sort_by.data_field}, "
                                 f"and the table has {len(data)}")  # fmt: skip
            for at, _ in f.sort_by.line:
                field(at, f"field {names[k]!r}'s sort")
    for p in new.page_fields:
        items = [i for i in new.fields[p.field].items if i.type == "data"]
        if p.item is not None and not 0 <= p.item < len(items):
            raise ValueError(f"page field {names[p.field]!r} showing item {p.item}, and it has "
                             f"{len(items)}")  # fmt: skip
    sides = (set(new.row_fields), set(new.column_fields))
    for k, f in enumerate(new.fields):
        for at, _ in f.sort_by.line if f.sort_by is not None else ():
            if f.axis is not None and not any(
                    k in a and at in b for a, b in (sides, sides[::-1])):  # fmt: skip
                raise ValueError(f"field {names[k]!r} sorted at an item of field {names[at]!r}, "
                                 "and the two are not on the rows and on the columns"
                                 )  # fmt: skip
        if f.axis == "axisPage" and any(c.field == k for c in new.calculated_items):
            raise ValueError(f"field {names[k]!r} with calculated items on the page fields, "
                             "which Excel refuses")  # fmt: skip
    for x in new.filters:  # what else a new one may not be: _pivot_filters.checked
        if not 0 <= x.field < count:
            raise ValueError(f"a filter of field {x.field}, which the pivot cache lacks")
        if x.data_field is not None and not 0 <= x.data_field < len(data):
            raise ValueError(f"a {x.filter_type} filter of field {names[x.field]!r}, by a data "
                             "field the table lacks")  # fmt: skip


def readdressed(data: bytes, old: tuple[int, str], new: tuple[int, str]) -> bytes:
    """A slicer's or timeline's cache naming a pivot table by its sheet's number and name anew.

    As Excel writes one moved to another sheet or renamed (capture ``pivot_moved``).
    """

    def entry(m: re.Match[bytes]) -> bytes:
        attrs = {k: x_unescape(unescape(v.decode(), {"&quot;": '"'}))
                 for k, v in re.findall(rb'(\w+)="([^"]*)"', m[0])}  # fmt: skip
        if (attrs.get(b"tabId"), attrs.get(b"name", "").casefold()) != (
                str(old[0]), old[1].casefold()):  # fmt: skip
            return m[0]
        made = re.sub(rb'\btabId="\d+"', b'tabId="%d"' % new[0], m[0], count=1)
        named = b'name="' + _esc(new[1]).encode() + b'"'
        return re.sub(rb'\bname="[^"]*"', lambda _: named, made, count=1)

    return re.sub(rb"<(?:\w+:)?pivotTable\b[^>]*/>", entry, data)


def _unmodeled(old: PivotTable, new: PivotTable) -> None:
    """Refuse the changes whose writing by Excel was not captured."""
    if [f.group for f in new.cache.fields] != [f.group for f in old.cache.fields]:
        raise ValueError("a field grouped or ungrouped (not modeled yet)")
    if new.calculated_items != old.calculated_items or [f.formula for f in new.cache.fields] != [
        f.formula for f in old.cache.fields
    ]:
        raise ValueError("a calculated field or item changed: set_calculated_fields and "
                         "set_calculated_items do")  # fmt: skip
    if [dataclasses.replace(f, dxf=None) for f in new.formats] != [
        dataclasses.replace(f, dxf=None) for f in old.formats
    ]:  # as written: the differential formats they name are the styles'
        raise ValueError("a pivot table's formats changed (not modeled)")
    held, given = ([(u.path, ET.tostring(u.element)) for u in t.unparsed] for t in (old, new))
    if given != held:  # by what they say: two readings of one file hold elements of their own
        raise ValueError("what the reader does not model (PivotTable.unparsed) changed")


def checked(
    old: PivotTable, new: PivotTable, source: Mapping[str, Sequence[CacheValue]]
) -> PivotTable:
    """The definition to write: ``new`` completed (:func:`_placed`), or refused.

    Raises:
        ValueError: Fields of another cache, a definition that contradicts itself, or a change
            that was not captured.
    """
    if [f.name for f in new.fields] != [f.name for f in old.fields]:
        raise ValueError("a pivot table changed to one of other fields")
    if len(new.cache.fields) != len(old.cache.fields):
        raise ValueError("a pivot table changed to one of another pivot cache")
    new = _placed(old, new, source)
    _refused(old, new)
    _unmodeled(old, new)
    return new


def numbered(old: PivotTable, new: PivotTable) -> dict[int, int | None]:
    """Each data field of ``old``'s number in ``new``, ``None`` one that left.

    By its name; one renamed is the one of its field in its place.
    """
    names = [d.name for d in new.data_fields]
    was = {d.name for d in old.data_fields}
    out: dict[int, int | None] = {}
    for k, d in enumerate(old.data_fields):
        if d.name in names:
            out[k] = names.index(d.name)
            continue
        same = k < len(names) and names[k] not in was and new.data_fields[k].field == d.field
        out[k] = k if same else None
    return out


def with_options(data: bytes, old: PivotTable, new: PivotTable) -> bytes:
    """The definition with the options of the PivotTable Options dialog that differ.

    Each an attribute, left out where it says what a file without it does, but for the two a new
    table has on; the alternative text goes to the ``x14`` extension.

    Raises:
        ValueError: A number of page fields in a line, or of characters to indent by, out of range.
    """
    wanted: dict[str, str | None] = {}
    for name, (attribute, absent) in OPTIONS.items():
        now = getattr(new, name)
        if now != getattr(old, name):
            wanted[attribute] = None if now == absent else str(int(now))
    for name, least, most in (("pages_per_line", 0, 255), ("compact_indent", 0, 127)):
        value = getattr(new, name)
        if value != getattr(old, name) and not least <= value <= most:
            raise ValueError(f"a {name} of {value}, {least} to {most}")
    if new.pages_per_line != old.pages_per_line:
        wanted["pageWrap"] = str(new.pages_per_line) if new.pages_per_line else None
    if new.compact_indent != old.compact_indent:
        stored = new.compact_indent - 1 if new.compact_indent else _NO_INDENT
        wanted["indent"] = None if stored == 1 else str(stored)
    head = re.search(rb"<pivotTableDefinition\b[^>]*>", data)
    assert head is not None
    start = with_attributes(head[0][:-1], wanted, _TABLE_ORDER) + b">"
    data = data[: head.start()] + start + data[head.end() :]
    texts = {"altText": (old.alt_title, new.alt_title),
             "altTextSummary": (old.alt_text, new.alt_text)}  # fmt: skip
    changes = {k: now or None for k, (was, now) in texts.items() if (was or None) != (now or None)}
    return with_table_extension(data, changes) if changes else data


def changed(data: bytes, old: PivotTable, new: PivotTable) -> bytes:
    """The definition ``data`` of the table ``old`` changed to say ``new``.

    ``new`` is as :func:`checked` gives it. What it says of its items, lines, location and cache
    is not read: they are the refresh's.

    Raises:
        ValueError: A change not captured.
    """
    head = re.search(rb"<pivotTableDefinition\b[^>]*>", data)
    if head is None:
        raise ValueError("the pivot table definition is not as Excel writes it")
    wanted: dict[str, str | None] = {}

    def say(name: str, was: object, now: object, value: str | None) -> None:
        if was != now:
            wanted[name] = value

    say("rowGrandTotals", old.row_grand_totals, new.row_grand_totals,
        None if new.row_grand_totals else "0")  # fmt: skip
    say("colGrandTotals", old.column_grand_totals, new.column_grand_totals,
        None if new.column_grand_totals else "0")  # fmt: skip
    say("dataCaption", old.data_caption, new.data_caption, new.data_caption)
    say("grandTotalCaption", old.grand_total_caption, new.grand_total_caption,
        new.grand_total_caption)  # fmt: skip
    say("rowHeaderCaption", old.row_header_caption, new.row_header_caption,
        new.row_header_caption)  # fmt: skip
    say("colHeaderCaption", old.column_header_caption, new.column_header_caption,
        new.column_header_caption)  # fmt: skip
    say("missingCaption", old.empty_text, new.empty_text, new.empty_text)
    say("showMissing", old.show_empty, new.show_empty, None if new.show_empty else "0")
    if old.error_text != new.error_text:
        wanted["showError"] = None if new.error_text is None else "1"
        if new.error_text is not None:  # turned off, Excel keeps the text
            wanted["errorCaption"] = new.error_text or None
    say("mergeItem", old.merge_labels, new.merge_labels, "1" if new.merge_labels else None)
    say("compact", old.compact, new.compact, None if new.compact else "0")
    say("compactData", old.compact, new.compact, None if new.compact else "0")
    say("outline", old.outline, new.outline, "1" if new.outline else None)
    say("outlineData", old.outline, new.outline, "1" if new.outline else None)
    say("multipleFieldFilters", old.multiple_field_filters, new.multiple_field_filters,
        None if new.multiple_field_filters else "0")  # fmt: skip
    if _VALUES in (*new.row_fields, *new.column_fields) and not _values_stay(old, new):
        place = _values_place(new)
        wanted["dataOnRows"] = "1" if place[0] else None
        wanted["dataPosition"] = None if place[1] is None else str(place[1])
    start = with_attributes(head[0][:-1], wanted, _TABLE_ORDER) + b">"
    data = with_options(data[: head.start()] + start + data[head.end() :], old, new)
    out, cursor = b"", 0
    for k, m in enumerate(_FIELD.finditer(data)):
        out += data[cursor : m.start()] + _field(m[0], k, old.fields[k], new.fields[k])
        cursor = m.end()
    data = out + data[cursor:]
    for tag, was, now in (("rowFields", old.row_fields, new.row_fields),
                          ("colFields", old.column_fields, new.column_fields)):  # fmt: skip
        if tuple(was) != tuple(now):
            data = _block(data, tag, [f'<field x="{k}"/>' for k in now])
    if old.page_fields != new.page_fields:
        data = _block(data, "pageFields", [
            f'<pageField fld="{p.field}"' + ("" if p.item is None else f' item="{p.item}"')
            + ' hier="-1"/>' for p in new.page_fields
        ])  # fmt: skip
    if old.data_fields != new.data_fields:
        stored = re.findall(rb"<dataField\b[^>]*?(?:/>|>.*?</dataField>)", data, re.S)
        held = {d.name: (d, e) for d, e in zip(old.data_fields, stored, strict=True)}
        data = _block(data, "dataFields",
                      [_data_field(d, *held.get(d.name, (None, None))) for d in new.data_fields]
                      )  # fmt: skip
    formats = {d.name: d.number_format for d in old.data_fields}
    if b"<formats" in data and any(formats.get(d.name, d.number_format) != d.number_format
                                   for d in new.data_fields):  # fmt: skip
        raise ValueError("a value's number format changed in a pivot table with formats of its "
                         "own, where Excel adds one (not modeled yet)")  # fmt: skip
    data = _pivot_moves.moved(data, _pivot_moves.places(old), _pivot_moves.places(new),
                              numbered(old, new))  # fmt: skip
    if old.show_values_row != new.show_values_row:
        data = with_values_row(data, new.show_values_row)
    if old.style != new.style and new.style is not None:
        made = style_xml(new.style)
        data = re.sub(rb"<pivotTableStyleInfo\b[^>]*/>", lambda _: made.encode(), data, count=1)
    return data


_CACHE_ORDER = (
    "id", "invalid", "saveData", "refreshOnLoad", "optimizeMemory", "enableRefresh", "refreshedBy",
    "refreshedDate", "refreshedDateIso", "backgroundQuery", "missingItemsLimit", "createdVersion",
    "refreshedVersion", "minRefreshableVersion", "recordCount", "upgradeOnRefresh",
    "tupleCache", "supportSubquery", "supportAdvancedDrill",
)  # fmt: skip


def with_cache_settings(data: bytes, old: PivotCache, new: PivotCache) -> bytes:
    """The cache definition with the settings of the dialog's Data tab that differ.

    Raises:
        ValueError: A limit on the items gone from the source below 0 or above 1,048,576.
    """
    limit = new.missing_items_limit
    if limit is not None and not 0 <= limit <= 1_048_576:
        raise ValueError(f"a missing_items_limit of {limit}, 0 to 1048576")
    wanted: dict[str, str | None] = {}
    if new.save_data != old.save_data:
        wanted["saveData"] = None if new.save_data else "0"
    if new.refresh_on_load != old.refresh_on_load:
        wanted["refreshOnLoad"] = "1" if new.refresh_on_load else None
    if limit != old.missing_items_limit:
        wanted["missingItemsLimit"] = None if limit is None else str(limit)
    head = re.search(rb"<pivotCacheDefinition\b[^>]*>", data)
    if head is None:
        raise ValueError("the pivot cache definition is not as Excel writes it")
    start = with_attributes(head[0][:-1], wanted, _CACHE_ORDER) + b">"
    data = data[: head.start()] + start + data[head.end() :]
    if new.auto_refresh != old.auto_refresh:
        data = with_auto_refresh(data, new.auto_refresh)
    return data


def with_source(data: bytes, source: PivotSource | None) -> bytes:
    """The cache definition reading ``source``, as Excel's Change Data Source leaves it.

    Its records and fields are the refresh's, which follows (capture ``pivot_changes``).

    Raises:
        ValueError: A source that is no range, table or name of the workbook.
    """
    if (
        source is None
        or source.type != "worksheet"
        or (source.ref is None) == (source.name is None)
    ):
        raise ValueError("a pivot table's source changed to no range, table or name of the "
                         "workbook")  # fmt: skip
    if source.name is not None:
        made = f'<worksheetSource name="{_esc(source.name)}"/>'
    else:
        made = f'<worksheetSource ref="{source.ref}" sheet="{_esc(source.sheet or "")}"/>'
    data = re.sub(rb"<worksheetSource\b[^>]*/>", lambda _: made.encode(), data, count=1)
    return re.sub(rb'(<pivotCacheDefinition\b[^>]*?\screatedVersion=")\d+"', rb'\g<1>8"', data,
                  count=1)  # fmt: skip


def _values_stay(old: PivotTable, new: PivotTable) -> bool:
    """Whether the values field keeps its place among the fields that stay on its axis.

    ``dataPosition`` is then left as it is, though others come before it or leave; gone with the
    second data field, it stays in the file, for the values field to come back to (capture
    ``pivot_field_moves``).
    """
    if _values_place(new)[0] != old.data_on_rows:
        return False
    axes = [(t.row_fields if old.data_on_rows else t.column_fields) for t in (old, new)]
    if _VALUES not in axes[0]:  # back
        at = axes[1].index(_VALUES)
        return at == (len(axes[1]) - 1 if old._data_position is None else old._data_position)
    both = set(axes[0]) & set(axes[1])
    (a, b) = ([k for k in axis if k in both] for axis in axes)
    return a.index(_VALUES) == b.index(_VALUES)


def _values_place(table: PivotTable) -> tuple[bool, int | None]:
    """Whether the values field is on the rows, and its place there, ``None`` the last."""
    for rows, fields in ((True, table.row_fields), (False, table.column_fields)):
        if _VALUES in fields:
            at = list(fields).index(_VALUES)
            return rows, None if at == len(fields) - 1 else at
    return False, None


_CHART_FORMAT = re.compile(rb"<chartFormat\b[^>]*?(?:/>|>.*?</chartFormat>)", re.S)


def chart_format_ids(data: bytes) -> tuple[int, dict[int, list[int]]]:
    """The number the table's next chart takes, and each chart's formats, by their numbers."""
    held: dict[int, list[int]] = {}
    for m in _CHART_FORMAT.finditer(data):
        head = m[0][: m[0].index(b">") + 1]
        chart, number = (re.search(rb'\s%s="(\d+)"' % n, head) for n in (b"chart", b"format"))
        if chart is not None and number is not None:
            held.setdefault(int(chart[1]), []).append(int(number[1]))
    root = re.search(rb"<pivotTableDefinition\b[^>]*>", data)
    said = re.search(rb'\schartFormat="(\d+)"', root[0]) if root is not None else None
    return max([int(said[1]) if said else 0, *(k + 1 for k in held)]), held


def with_chart_copied(data: bytes, chart: int, copy: int, added: Mapping[int, int]) -> bytes:
    """The definition with its chart ``chart`` copied, the copy numbered ``copy``.

    As Excel writes it (capture ``pivot_chart_moved``, both platforms): the chart's formats take
    new numbers, and the copy's, of the same numbers, stand before them all. ``added``: each
    format's number to its new one.
    """
    new = b""

    def numbered(m: re.Match[bytes]) -> bytes:
        nonlocal new
        end = m[0].index(b">") + 1
        head = m[0][:end]
        number = re.search(rb'\sformat="(\d+)"', head)
        if number is None or int(number[1]) not in added:
            return m[0]
        if re.search(rb'\schart="%d"' % chart, head) is None:
            return m[0]
        head = re.sub(rb'(\sformat=")\d+', rb"\g<1>%d" % added[int(number[1])], head)
        new += re.sub(rb'(\schart=")\d+', rb"\g<1>%d" % copy, head) + m[0][end:]
        return head + m[0][end:]

    data = _CHART_FORMAT.sub(numbered, data)
    holder = re.search(rb"<chartFormats\b[^>]*>", data)
    if new and holder is not None:
        data = data[: holder.end()] + new + data[holder.end() :]
        count = len(_CHART_FORMAT.findall(data))
        head = with_attributes(holder[0], {"count": str(count)}, ("count",))
        data = data[: holder.start()] + head + data[holder.end() :]
    root = re.search(rb"<pivotTableDefinition\b[^>]*>", data)
    assert root is not None
    head = with_attributes(root[0], {"chartFormat": str(copy + 1)}, _TABLE_ORDER)
    return data[: root.start()] + head + data[root.end() :]
