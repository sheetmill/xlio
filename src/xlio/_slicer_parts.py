"""The parts a slicer or a timeline needs, made and taken away as Excel does.

A cache (a workbook part, listed in the workbook's extensions, with a defined name of its own), a
view on a sheet (a part listed in the sheet's extensions) and the view's shape in the sheet's
drawing (capture ``pivot_slicer_edits``, Excel for Windows).
"""

from __future__ import annotations

import re
from collections.abc import Collection
from dataclasses import dataclass
from typing import Any, NamedTuple
from xml.sax.saxutils import escape

from xlio._edit import PackageEdit
from xlio._extlist import add_entry, entry_span
from xlio._hooks import Stage
from xlio._pictures_write import DrawingBox, anchored, drawing_of
from xlio._pivot_change import with_attributes
from xlio._slicers import EMU_PER_POINT, Slicer, SlicerCache, Timeline, TimelineCache
from xlio._write import number_text

_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
_PIVOT_CACHE_EXT = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"
_LATER = ("{140A7094-0E35-4892-8432-C4D2E57EDEB5}", "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}",
          "{9835A34E-60A6-4A7C-AAB8-D5F71C897F49}")  # fmt: skip
"""The workbook's extensions Excel writes after a timeline's list."""


class Kind(NamedTuple):
    """What tells a slicer's parts from a timeline's."""

    prefix: str
    """The namespace prefix of the lists."""
    namespace: str
    cache_name: str
    """What a cache's name starts with."""
    cache_pattern: str
    cache_type: str
    cache_relation: str
    cache_ext: str
    """The workbook's extension listing the caches."""
    cache_list: str
    cache_entry: str
    view_pattern: str
    view_type: str
    view_relation: str
    view_ext: str
    """The sheet's extension listing the views' part."""
    view_list: str
    view_entry: str
    root: str
    """The views' part's root, whose children are named ``root`` without its ``s``."""


_MS = "application/vnd.ms-excel."
_RELATED = "http://schemas.microsoft.com/office/{}/relationships/{}"
SLICER = Kind(
    "x14", _X14, "Slicer_", "xl/slicerCaches/slicerCache{}.xml", f"{_MS}slicerCache+xml",
    _RELATED.format(2007, "slicerCache"), "{BBE1A952-AA13-448e-AADC-164F8A28A991}",
    "slicerCaches", "slicerCache", "xl/slicers/slicer{}.xml", f"{_MS}slicer+xml",
    _RELATED.format(2007, "slicer"), "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}", "slicerList",
    "slicer", "slicers",
)  # fmt: skip
TIMELINE = Kind(
    "x15", _X15, "NativeTimeline_", "xl/timelineCaches/timelineCache{}.xml",
    f"{_MS}timelineCache+xml", _RELATED.format(2011, "timelineCache"),
    "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}", "timelineCacheRefs", "timelineCacheRef",
    "xl/timelines/timeline{}.xml", f"{_MS}timeline+xml", _RELATED.format(2011, "timeline"),
    "{7E03D99C-DC04-49d9-9315-930204A7B6E9}", "timelineRefs", "timelineRef", "timelines",
)  # fmt: skip


@dataclass(frozen=True)
class AddView:
    """A view to add, with its cache."""

    kind: Kind
    view: Slicer | Timeline
    cache: SlicerCache | TimelineCache
    pivot_cache: str
    """The pivot cache's part."""
    custom_list_sort: bool
    box: DrawingBox
    id: int
    """The shape's id."""


@dataclass(frozen=True)
class RemoveView:
    """A view to take away, by its name, with its cache's part where it was the last."""

    kind: Kind
    name: str
    cache: str | None


@dataclass(frozen=True)
class SetView:
    """A view changed: ``before`` as the sheet has it, ``after``, and its new box, if any."""

    kind: Kind
    before: Slicer | Timeline
    after: Slicer | Timeline
    box: DrawingBox | None = None


def _text(text: str) -> str:
    return escape(text, {'"': "&quot;"})


def unique(name: str, taken: Collection[str], gap: str = "") -> str:
    """``name``, or with the first number from 1 that no name of ``taken`` (casefolded) has."""
    out, k = name, 0
    while out.casefold() in taken:
        k += 1
        out = f"{name}{gap}{k}"
    return out


def cache_name(kind: Kind, field: str) -> str:
    """A cache's name for a field: what no defined name takes, ``_``, but none at its end.

    ``Slicer_Months__Date`` for ``Months (Date)`` (capture ``pivot_grouped_slicers``).
    """
    return kind.cache_name + re.sub(r"[^\w.]", "_", re.sub(r"[^\w.]$", "", field))


# The cache ------------------------------------------------------------------------------------


def _cache_xml(a: AddView) -> bytes:
    """A cache's part before its items and its tables, which an edit's step writes."""
    c = a.cache
    named = f'name="{_text(c.name)}" sourceName="{_text(c.source_name)}"'
    if isinstance(c, TimelineCache):
        assert c.bounds is not None
        start, end = (b.isoformat() for b in c.bounds)
        return (
            f'{_DECLARATION}<timelineCacheDefinition xmlns="{_X15}" xmlns:x15="{_X15}" {named}>'
            '<pivotTables></pivotTables><state minimalRefreshVersion="6" lastRefreshVersion="6" '
            f'pivotCacheId="{c.pivot_cache_id}" filterType="unknown"><bounds startDate="{start}" '
            f'endDate="{end}"/></state></timelineCacheDefinition>'
        ).encode()
    attrs = f'pivotCacheId="{c.pivot_cache_id}"'
    if c.sort_order != "ascending":
        attrs += f' sortOrder="{c.sort_order}"'
    if not a.custom_list_sort:
        attrs += ' customListSort="0"'
    if not c.show_missing:
        attrs += ' showMissing="0"'
    if c.cross_filter != "showItemsWithDataAtTop":
        attrs += f' crossFilter="{c.cross_filter}"'
    return (
        f'{_DECLARATION}<slicerCacheDefinition xmlns="{_X14}" xmlns:x="{_MAIN}" {named}>'
        f"<pivotTables></pivotTables><data><tabular {attrs}/></data></slicerCacheDefinition>"
    ).encode()


def add_cache(edit: PackageEdit, workbook: str, a: AddView) -> None:
    """The cache's part, its place in the workbook's lists and the pivot cache's number."""
    edit.add(a.cache.part, _cache_xml(a), a.kind.cache_type)
    rid = edit.relate(workbook, a.cache.part, a.kind.cache_relation)
    edit.set(workbook, _listed(edit.read(workbook), a.kind, rid))
    data = edit.read(a.pivot_cache)
    edit.set(a.pivot_cache, _numbered(data, a.cache.pivot_cache_id or 0))


def _end_of_root(data: bytes) -> int:
    return data.rindex(b"</")


def _listed(book: bytes, kind: Kind, rid: str) -> bytes:
    """The workbook's part with a cache listed in its extension."""
    p = kind.prefix
    entry = f'<{p}:{kind.cache_entry} xmlns:r="{_REL}" r:id="{rid}"/>'.encode()
    close = f"</{p}:{kind.cache_list}>".encode()
    root = re.search(rb"<((?:[\w.-]+:)?)workbook\b", book)
    if root is None:
        raise ValueError("the workbook part is not as Excel writes it")
    prefix = root[1]
    start = book.rfind(b"<" + prefix + b"extLst")
    held = book[start : _end_of_root(book)] if start >= 0 else b""
    span = entry_span(held, kind.cache_ext) if held else None
    if span is not None:
        one = held[span[0] : span[1]]
        if close not in one:
            raise ValueError(f"the workbook's list of {kind.root} is not as Excel writes it")
        return (book[: start + span[0]] + one.replace(close, entry + close, 1)
                + book[start + span[1] :])  # fmt: skip
    q = prefix.decode()
    whole = (
        f'<{q}ext uri="{kind.cache_ext}" xmlns:{p}="{kind.namespace}"><{p}:{kind.cache_list}>'
        f"{entry.decode()}</{p}:{kind.cache_list}></{q}ext>"
    ).encode()
    if not held or re.match(rb"<[^>]*/>", held):
        made = b"<" + prefix + b"extLst>" + whole + b"</" + prefix + b"extLst>"
        at = start if held else _end_of_root(book)
        after = start + held.index(b">") + 1 if held else at
        return book[:at] + made + book[after:]
    places = [
        s[0] for s in (entry_span(held, uri) for uri in _LATER) if s is not None
    ]  # a slicer's list first of all, a timeline's before these
    inside = held.index(b">") + 1
    at = inside if kind is SLICER else min(places, default=held.rindex(b"</"))
    return book[: start + at] + whole + book[start + at :]


# where the workbook lists the pivot caches only its slicers read, or only its timelines: the
# extension, its prefix and namespace, the list (capture pivot_remove)
_ALONE = {
    True: ("{876F7934-8845-4945-9796-88D515C7AA90}", SLICER.prefix, SLICER.namespace,
           "pivotCaches"),
    False: ("{A2CB5862-8E78-49c6-8D9D-AF26E26ADB89}", TIMELINE.prefix, TIMELINE.namespace,
            "timelineCachePivotCaches"),
}  # fmt: skip


def views_alone(book: bytes, rid: str, slicers: bool) -> bytes:
    """The workbook's part with pivot cache ``rid``, which no pivot table reads, listed apart.

    In the extension for those only slicers read, or with ``slicers`` off only timelines.
    """
    found = re.search(rb"<(?:[\w.-]+:)?pivotCache\b[^>]*?:id=\"" + re.escape(rid.encode())
                      + rb'"[^>]*/>', book)  # fmt: skip
    if found is None:
        raise ValueError("the workbook's pivot caches are not as Excel writes them")
    number = re.search(rb'\scacheId="(\d+)"', found[0])
    if number is None:
        raise ValueError("the workbook's pivot caches are not as Excel writes them")
    root = re.search(rb"<((?:[\w.-]+:)?)workbook\b", book)
    start = book.rfind(b"<" + (root[1] if root else b"") + b"extLst")
    if root is None or start < found.start():
        raise ValueError("the workbook part is not as Excel writes it")
    uri, p, namespace, tag = _ALONE[slicers]
    main = root[1].decode()
    entry = (f'<{main}pivotCache cacheId="{number[1].decode()}" xmlns:r="{_REL}" '
             f'r:id="{rid}"/>').encode()  # fmt: skip
    held = book[start : _end_of_root(book)]
    span = entry_span(held, uri)
    if span is not None:
        close = f"</{p}:{tag}>".encode()
        new = held[: span[0]] + held[span[0] :].replace(close, entry + close, 1)
    else:
        one = (f'<{main}ext uri="{uri}" xmlns:{p}="{namespace}"><{p}:{tag}>').encode() + entry
        one += f"</{p}:{tag}></{main}ext>".encode()
        before = entry_span(held, SLICER.cache_ext if slicers else TIMELINE.cache_ext)
        at = before[0] if before is not None else held.index(b">") + 1
        new = held[:at] + one + held[at:]
    return book[: found.start()] + book[found.end() : start] + new + book[start + len(held) :]


def without_empty_caches(book: bytes) -> bytes:
    """The workbook's part without a list of pivot caches left empty."""
    return re.sub(rb"<((?:[\w.-]+:)?)pivotCaches\b[^>]*>\s*</\1pivotCaches>", b"", book)


def _numbered(data: bytes, number: int) -> bytes:
    """The pivot cache's definition with the number slicer and timeline caches name it by."""
    if re.search(rb"<(?:[\w.-]+:)?pivotCacheDefinition\b[^>]*\spivotCacheId=", data) is not None:
        return data
    bare = re.search(rb"<[\w.-]+:pivotCacheDefinition(?=\s*/?>)", data)
    if bare is not None:
        at = bare.end()
        return data[:at] + f' pivotCacheId="{number}"'.encode() + data[at:]
    root = re.search(rb"<((?:[\w.-]+:)?)pivotCacheDefinition\b", data)
    if root is None:
        raise ValueError("the pivot cache definition is not as Excel writes it")
    data = re.sub(rb"<" + root[1] + rb"extLst\s*/>", b"", data)
    q = root[1].decode()
    whole = (f'<{q}ext uri="{_PIVOT_CACHE_EXT}" xmlns:x14="{_X14}"><x14:pivotCacheDefinition '
             f'pivotCacheId="{number}"/></{q}ext>').encode()  # fmt: skip
    start = data.rfind(b"<" + root[1] + b"extLst>")
    if start >= 0:
        at = start + len(root[1]) + 8
        return data[:at] + whole + data[at:]
    at = _end_of_root(data)
    return data[:at] + f"<{q}extLst>".encode() + whole + f"</{q}extLst>".encode() + data[at:]


def _without_entry(element: bytes, uri: str) -> bytes:
    """An ``extLst`` without the entry ``uri``; nothing where it was the only one."""
    span = entry_span(element, uri)
    if span is None:
        return element
    left = element[: span[0]] + element[span[1] :]
    return b"" if re.fullmatch(rb"<[^>]*>\s*</[^>]*>\s*", left) else left


def remove_cache(edit: PackageEdit, workbook: str, kind: Kind, part: str) -> None:
    """Take a cache's part away, and it out of the workbook's list."""
    rid = next(r for r, _, t, ext in edit.relationships(workbook) if t == part and not ext)
    book = edit.read(workbook)
    entry = re.compile(rf'<{kind.prefix}:{kind.cache_entry}\b[^>]*"{rid}"[^>]*/>'.encode())
    book = entry.sub(b"", book, count=1)
    if re.search(rf"<{kind.prefix}:{kind.cache_entry}\b".encode(), book) is None:
        root = re.search(rb"<((?:[\w.-]+:)?)workbook\b", book)
        start = book.rfind(b"<" + root[1] + b"extLst") if root is not None else -1
        if start >= 0:
            end = _end_of_root(book)
            book = book[:start] + _without_entry(book[start:end], kind.cache_ext) + book[end:]
    edit.set(workbook, book)
    edit.remove(part)


# The view -------------------------------------------------------------------------------------


def _view_xml(view: Slicer | Timeline) -> str:
    named = f'name="{_text(view.name)}" cache="{_text(view.cache)}"'
    caption = f' caption="{_text(view.caption)}"' if view.caption is not None else ""
    style = f' style="{_text(view.style)}"' if view.style is not None else ""
    if isinstance(view, Timeline):
        return (f'<timeline {named}{caption} level="{view.level}" '
                f'selectionLevel="{view.selection_level}"{style}/>')  # fmt: skip
    columns = f' columnCount="{view.column_count}"' if view.column_count != 1 else ""
    height = number_text(float(round(view.row_height * EMU_PER_POINT)))
    return f'<slicer {named}{caption}{columns}{style} rowHeight="{height}"/>'


def _views_part(edit: PackageEdit, sheet: str, kind: Kind) -> str | None:
    return next((t for _, typ, t, ext in edit.relationships(sheet)
                 if typ == kind.view_relation and not ext and edit.exists(t)), None)  # fmt: skip


def add_view(edit: PackageEdit, sheet: str, a: AddView) -> Stage | None:
    """The view in its sheet's part; what lists a new part in the sheet."""
    kind = a.kind
    part = _views_part(edit, sheet, kind)
    xml = _view_xml(a.view).encode()
    if part is not None:
        data = edit.read(part)
        end = _end_of_root(data)
        edit.set(part, data[:end] + xml + data[end:])
        return None
    part = edit.free_name(kind.view_pattern)
    head = f'{_DECLARATION}<{kind.root} xmlns="{kind.namespace}">'.encode()
    edit.add(part, head + xml + f"</{kind.root}>".encode(), kind.view_type)
    rid = edit.relate(sheet, part, kind.view_relation)

    def hook(element: bytes, prefix: bytes) -> bytes:
        p, q = kind.prefix, prefix.decode()
        entry = (
            f'<{q}ext uri="{kind.view_ext}" xmlns:{p}="{kind.namespace}"><{p}:{kind.view_list}>'
            f'<{p}:{kind.view_entry} xmlns:r="{_REL}" r:id="{rid}"/></{p}:{kind.view_list}>'
            f"</{q}ext>"
        )
        return add_entry(element, prefix, kind.view_ext, entry.encode())

    return {"extLst": hook}, {"extLst": ((), lambda prefix: hook(b"", prefix))}


# The views' attributes in the order Excel writes them (capture pivot_slicer_settings).
_VIEW_ORDER = (
    "name", "cache", "caption", "startItem", "columnCount", "showCaption", "showHeader",
    "showSelectionLabel", "showTimeLevel", "showHorizontalScrollbar", "level", "selectionLevel",
    "scrollPosition", "style", "lockedPosition", "rowHeight",
)  # fmt: skip
_BOXES = {"show_selection_label": "showSelectionLabel", "show_time_level": "showTimeLevel",
          "show_scrollbar": "showHorizontalScrollbar"}  # fmt: skip


def _view_changes(before: Any, after: Any) -> dict[str, str | None]:
    """The attributes of a view that say what differs, ``None`` one Excel leaves out."""
    out: dict[str, str | None] = {}

    def say(name: str, attribute: str, value: str | None) -> None:
        if getattr(before, name) != getattr(after, name):
            out[attribute] = value

    say("name", "name", after.name)
    say("caption", "caption", after.caption)
    say("style", "style", after.style)
    if isinstance(after, Slicer):
        columns, height = after.column_count, round(after.row_height * EMU_PER_POINT)
        say("column_count", "columnCount", None if columns == 1 else str(columns))
        say("row_height", "rowHeight", number_text(float(height)))
        say("show_header", "showCaption", None if after.show_header else "0")
        return out
    say("level", "level", str(after.level))
    say("show_header", "showHeader", None if after.show_header else "0")
    for name, attribute in _BOXES.items():
        say(name, attribute, None if getattr(after, name) else "0")
    return out


_ANCHOR = re.compile(rb"<((?:[\w.-]+:)?)(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b.*?</\1\2>",
                     re.S)  # fmt: skip


def set_view(edit: PackageEdit, sheet: str, v: SetView) -> None:
    """The view's element, and its shape's name and place in the sheet's drawing, changed."""
    part = _views_part(edit, sheet, v.kind)
    child = v.kind.root[:-1].encode()
    named = re.escape(_text(v.before.name)).encode()
    data = b"" if part is None else edit.read(part)
    tag = re.search(rb"<(?:[\w.-]+:)?" + child + rb'\b[^>]*?\sname="' + named + rb'"[^>]*>', data)
    if part is None or tag is None:
        raise ValueError(f"the sheet's part of {v.kind.root} is not as Excel writes it")
    end = -2 if tag[0].endswith(b"/>") else -1
    head = with_attributes(tag[0][:end], _view_changes(v.before, v.after), _VIEW_ORDER)
    edit.set(part, data[: tag.start()] + head + tag[0][end:] + data[tag.end() :])
    if v.before.name == v.after.name and v.box is None:
        return
    drawing = drawing_of(edit, sheet)
    text = b"" if drawing is None else edit.read(drawing)
    shape = b"slicer" if v.kind is SLICER else b"timeslicer"
    wanted = re.compile(rb"<[\w.-]+:" + shape + rb'\b[^>]*?\sname="' + named + rb'"')
    mine = next((m for m in _ANCHOR.finditer(text) if wanted.search(m[0])), None)
    if drawing is None or mine is None:
        raise ValueError(f"no shape of {v.before.name!r} in the sheet's drawing")
    one = mine[0]
    if v.before.name != v.after.name:
        new = _text(v.after.name).encode()
        one = re.sub(
            rb'(<[\w.-]+:(?:cNvPr|' + shape + rb')\b[^>]*?\sname=")' + named + rb'"',
            lambda m: m[1] + new + b'"', one,
        )  # fmt: skip
    if v.box is not None:
        one = _moved(one, v.box)
    edit.set(drawing, text[: mine.start()] + one + text[mine.end() :])


def _moved(anchor: bytes, box: DrawingBox) -> bytes:
    """A shape's anchor at another box, what it holds kept, its fallback's place too."""
    inside = re.search(
        rb"<(?:[\w.-]+:)?AlternateContent\b.*</(?:[\w.-]+:)?AlternateContent>"
        rb".*?(?=</(?:[\w.-]+:)?(?:two|one|absolute)\w*Anchor>$)",
        anchor,
        re.S,
    )
    if inside is None or not anchor.startswith(b"<xdr:"):
        raise ValueError("the shape of a slicer or timeline is not as Excel writes it")
    held = re.sub(
        rb'(<mc:Fallback\b.*?<a:off )x="-?\d+" y="-?\d+"(/><a:ext )cx="\d+" cy="\d+"',
        rb'\g<1>x="%d" y="%d"\g<2>cx="%d" cy="%d"' % (box.left, box.top, box.width, box.height),
        inside[0], count=1, flags=re.S,
    )  # fmt: skip
    return anchored(box, held.decode("utf-8")).encode("utf-8")


def remove_view(edit: PackageEdit, sheet: str, kind: Kind, name: str) -> list[Stage]:
    """Take a view out of its sheet's part and drawing; what each leaves to change in the sheet."""
    stages: list[Stage] = []
    part = _views_part(edit, sheet, kind)
    child = kind.root[:-1].encode()
    named = re.escape(_text(name)).encode()
    if part is None:
        raise ValueError(f"the sheet's part of {kind.root} is not as Excel writes it")
    data = edit.read(part)
    one = re.compile(rb"<((?:[\w.-]+:)?)" + child + rb'\b[^>]*?\sname="' + named
                     + rb'"[^>]*?(?:/>|>.*?</\1' + child + rb">)", re.S)  # fmt: skip
    data, count = one.subn(b"", data, count=1)
    if not count:
        raise ValueError(f"the sheet's part of {kind.root} is not as Excel writes it")
    if re.search(rb"<(?:[\w.-]+:)?" + child + rb"\b", data):
        edit.set(part, data)
    else:
        edit.remove(part)
        stages.append(({"extLst": lambda e, _: _without_entry(e, kind.view_ext)}, {}))
    drawing = drawing_of(edit, sheet)
    if drawing is None:
        return stages
    text = edit.read(drawing)
    shape = b"slicer" if kind is SLICER else b"timeslicer"
    wanted = re.compile(rb"<[\w.-]+:" + shape + rb'\b[^>]*?\sname="' + named + rb'"')
    anchor = re.compile(rb"<((?:[\w.-]+:)?)(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b.*?"
                        rb"</\1\2>", re.S)  # fmt: skip
    found = list(anchor.finditer(text))
    mine = next((m for m in found if wanted.search(m[0])), None)
    if mine is None:
        return stages
    if len(found) > 1:
        edit.set(drawing, text[: mine.start()] + text[mine.end() :])
    else:
        edit.remove(drawing)
        stages.append(({"drawing": lambda _, __: b""}, {}))
    return stages


# The shape ------------------------------------------------------------------------------------

_SLICER_NOTE = (
    "This shape represents a slicer. Slicers are supported in Excel 2010 or later.\r\n\r\nIf the "
    "shape was modified in an earlier version of Excel, or if the workbook was saved in Excel 2003 "
    "or earlier, the slicer cannot be used."
)
_TIMELINE_NOTE = "Timeline: Works in Excel 2013 or higher. Do not move or resize."


def shape_xml(a: AddView, uid: str) -> str:
    """The view's shape, inside its anchor, ``uid`` its creation id."""
    b = a.box
    name = _text(a.view.name)
    if a.kind is SLICER:
        uri = "http://schemas.microsoft.com/office/drawing/2010/slicer"
        needs, space = "a14", "http://schemas.microsoft.com/office/drawing/2010/main"
        drawn, note = f'<sle:slicer xmlns:sle="{uri}" name="{name}"/>', _SLICER_NOTE
    else:
        uri = "http://schemas.microsoft.com/office/drawing/2012/timeslicer"
        needs, space = "tsle", uri
        drawn, note = f'<tsle:timeslicer xmlns:tsle="{uri}" name="{name}"/>', _TIMELINE_NOTE
    note = note.replace("\r", "&#13;")
    return (
        f'<mc:AlternateContent xmlns:mc="{_MC}"><mc:Choice xmlns:{needs}="{space}" '
        f'Requires="{needs}"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr '
        f'id="{a.id}" name="{name}"><a:extLst><a:ext '
        'uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId '
        'xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" '
        f'id="{uid}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvGraphicFramePr/>'
        '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
        f'<a:graphic><a:graphicData uri="{uri}">{drawn}</a:graphicData></a:graphic>'
        '</xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr>'
        '<xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr>'
        f'</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="{b.left}" y="{b.top}"/><a:ext cx="{b.width}" '
        f'cy="{b.height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill>'
        '<a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/>'
        '</a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" '
        'horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>'
        f"{note}</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>"
        "<xdr:clientData/>"
    )
