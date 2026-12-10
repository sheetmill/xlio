"""A pivot table's definition changed to another, as Excel changes one that exists.

Excel writes a setting, a value field or an item changed by the attributes and elements that say it
and leaves the others (capture ``pivot_changes``: Excel for Windows' settings and values, Excel for
Mac's items), computes the table over the records its cache holds and stamps no refresh. The items,
the lines and the cells are the refresh's (``_pivot_write.table_xml``), the table's own formats
follow their items (``_pivot_formats.remapped_xml``); this writes the rest.
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence

from xlio._pivot import DataField, PivotField, PivotSource, PivotTable
from xlio._pivot_write import (
    _SUBTOTAL_ATTRIBUTES,
    TableBuild,
    _esc,
    _new_data_field_xml,
    _new_field_xml,
)

_VALUES = -2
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


def _with_attributes(head: bytes, changes: Mapping[str, str | None], order: Sequence[str]) -> bytes:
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
    start = _with_attributes(start, _field_changes(old, new), _FIELD_ORDER)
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


def changed(
    data: bytes,
    old: PivotTable,
    new: PivotTable,
    texts: Mapping[str, str | None] = {},
) -> bytes:
    """The definition ``data`` of the table ``old`` changed to say ``new``.

    What ``new`` says of its items, lines, location and cache is not read: they are the refresh's.
    ``texts``: the definition's attributes for empty and error values and merged labels, as they
    are to be, which the reader does not give.

    Raises:
        ValueError: Fields of another cache, or a change not captured.
    """
    if [f.name for f in new.fields] != [f.name for f in old.fields]:
        raise ValueError("a pivot table changed to one of other fields")
    head = re.search(rb"<pivotTableDefinition\b[^>]*>", data)
    if head is None:
        raise ValueError("the pivot table definition is not as Excel writes it")
    wanted: dict[str, str | None] = dict(texts)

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
    say("compact", old.compact, new.compact, None if new.compact else "0")
    say("compactData", old.compact, new.compact, None if new.compact else "0")
    say("outline", old.outline, new.outline, "1" if new.outline else None)
    say("outlineData", old.outline, new.outline, "1" if new.outline else None)
    say("multipleFieldFilters", old.multiple_field_filters, new.multiple_field_filters,
        None if new.multiple_field_filters else "0")  # fmt: skip
    place = _values_place(new)
    if place != _values_place(old):
        wanted["dataOnRows"] = "1" if place[0] else None
        wanted["dataPosition"] = None if place[1] is None else str(place[1])
    start = _with_attributes(head[0][:-1], wanted, _TABLE_ORDER) + b">"
    data = data[: head.start()] + start + data[head.end() :]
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
    if (old.style is None or old.style.name) and (new.style is None or not new.style.name):
        raise ValueError("a pivot table's style set to none, for which Excel draws borders in its "
                         "cells (not modeled yet)")  # fmt: skip
    if old.style != new.style and new.style is not None:
        s = new.style
        flags = (("showRowHeaders", s.show_row_headers), ("showColHeaders", s.show_column_headers),
                 ("showRowStripes", s.show_row_stripes),
                 ("showColStripes", s.show_column_stripes),
                 ("showLastColumn", s.show_last_column))  # fmt: skip
        made = "<pivotTableStyleInfo" + ("" if s.name is None else f' name="{_esc(s.name)}"')
        made += "".join(f' {n}="{int(v)}"' for n, v in flags) + "/>"
        data = re.sub(rb"<pivotTableStyleInfo\b[^>]*/>", lambda _: made.encode(), data, count=1)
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


def _values_place(table: PivotTable) -> tuple[bool, int | None]:
    """Whether the values field is on the rows, and its place there, ``None`` the last."""
    for rows, fields in ((True, table.row_fields), (False, table.column_fields)):
        if _VALUES in fields:
            at = list(fields).index(_VALUES)
            return rows, None if at == len(fields) - 1 else at
    return False, None
