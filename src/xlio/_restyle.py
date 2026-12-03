"""Cell formats applied to cells: records added to ``styles.xml`` as Excel adds them (private).

What Excel does when a format is applied, then saved (capture ``style_apply``): a font, fill,
border or number format the workbook already holds, record for record, is reused, and so is a
cell format (``xf``) identical to one it holds; anything new is appended to its list, a custom
number format taking the next id from 164. A new font is the cell's font with the change made;
a new ``xf`` the cell's with the changed ids and their ``apply*`` flags, its attributes in
Excel's order. Excel also drops records no cell uses any more when it saves, renumbering the
rest (case ``restyle``); this writer keeps them, since renumbering would rewrite every sheet, and
Excel drops them at its next save.

Every change is a byte-level insertion into ``styles.xml``: what it does not touch, ``dxfs``,
``extLst`` and unknown elements included, stays as written.
"""

from __future__ import annotations

import os
import re
from collections.abc import Mapping
from dataclasses import dataclass

import xlio
from xlio._book import Book
from xlio._package import ReadLimits
from xlio._write import Restyle, write

__all__ = ["StyleChange", "StylesEdit", "restyle"]

# Built-in number formats that do not depend on the locale (ECMA-376 Part 1, 18.8.30). Excel
# writes no numFmt for one of these (captured for 0.00%, capture style_apply).
BUILTIN_FORMATS = {
    "General": 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10,
    "0.00E+00": 11, "# ?/?": 12, "# ??/??": 13, "#,##0 ;(#,##0)": 37,
    "#,##0 ;[Red](#,##0)": 38, "#,##0.00;(#,##0.00)": 39, "#,##0.00;[Red](#,##0.00)": 40,
    "mm:ss": 45, "[h]:mm:ss": 46, "mmss.0": 47, "##0.0E+0": 48, "@": 49,
}  # fmt: skip
_FONT_ORDER = ("b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign",
               "sz", "color", "name", "family", "charset", "scheme")  # fmt: skip
_XF_ORDER = ("numFmtId", "fontId", "fillId", "borderId", "xfId", "quotePrefix", "pivotButton",
             "applyNumberFormat", "applyFont", "applyFill", "applyBorder", "applyAlignment",
             "applyProtection")  # fmt: skip
_LISTS = {"numFmts": "numFmt", "fonts": "font", "fills": "fill", "borders": "border",
          "cellXfs": "xf"}  # fmt: skip
# Where a list Excel writes goes when the part lacks it: before the first of these.
_AFTER = {"numFmts": ("fonts", "fills", "borders", "cellStyleXfs", "cellXfs")}
_ATTR = re.compile(r'([\w:]+)="([^"]*)"')


@dataclass(frozen=True, kw_only=True)
class StyleChange:
    """What to change in a cell's format; ``None`` leaves that part as it is.

    Colors are ``RRGGBB``; ``borders`` maps a side (``left``, ``right``, ``top``, ``bottom``) to
    a line style (``thin``, ``medium``, ...).
    """

    number_format: str | None = None
    bold: bool | None = None
    italic: bool | None = None
    size: float | None = None
    color: str | None = None
    fill: str | None = None
    borders: Mapping[str, str] | None = None
    horizontal: str | None = None
    vertical: str | None = None
    wrap: bool | None = None
    locked: bool | None = None


def _children(record: str) -> list[tuple[str, str]]:
    """A flat record's children as (name, element), in order (``<b/>``, ``<sz val="11"/>``)."""
    inner = re.match(r"<\w+\b[^>]*>(.*)</\w+>$", record, re.S)
    if inner is None:
        return []
    return [(m[1], m[0]) for m in re.finditer(r"<(\w+)\b[^>]*?(?:/>|>.*?</\1>)", inner[1], re.S)]


def _number(value: float) -> str:
    return str(int(value)) if value == int(value) else repr(value)


class StylesEdit:
    """``styles.xml`` with records appended; :meth:`data` gives the part as edited."""

    def __init__(self, data: bytes) -> None:
        self._text = data.decode("utf-8")
        self.records: dict[str, list[str]] = {}
        for name, tag in _LISTS.items():
            m = re.search(rf"<{name}\b[^>]*?(?:/>|>(.*?)</{name}>)", self._text, re.S)
            body = (m[1] or "") if m else ""
            self.records[name] = re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", body,
                                            re.S)  # fmt: skip
        self._added: dict[str, list[str]] = {name: [] for name in _LISTS}

    # Finding or adding one record ------------------------------------------------------------

    def _index(self, name: str, record: str) -> int:
        """The index of ``record`` in list ``name``, appended if the list lacks it."""
        records = self.records[name]
        if record in records:
            return records.index(record)
        records.append(record)
        self._added[name].append(record)
        return len(records) - 1

    def copy_format(self, index: int) -> int:
        """A new cell format identical to ``index``, appended even though the list holds it.

        Excel does so for the cells of a range it merges (capture ``layout_apply``, case
        ``merge``).
        """
        xfs = self.records["cellXfs"]
        record = xfs[index] if index < len(xfs) else xfs[0]
        xfs.append(record)
        self._added["cellXfs"].append(record)
        return len(xfs) - 1

    def first_identical(self, index: int) -> int:
        """The first cell format identical, record for record, to ``index``."""
        xfs = self.records["cellXfs"]
        return xfs.index(xfs[index]) if index < len(xfs) else 0

    def number_format_id(self, code: str) -> int:
        """The id of ``code``: built-in, a custom one the part holds, or a new one from 164."""
        if code in BUILTIN_FORMATS:
            return BUILTIN_FORMATS[code]
        ids = []
        for record in self.records["numFmts"]:
            attrs = dict(_ATTR.findall(record))
            ids.append(int(attrs.get("numFmtId", "0")))
            if _unescape(attrs.get("formatCode", "")) == code:
                return int(attrs["numFmtId"])
        new = max([163, *ids]) + 1
        self._index("numFmts", f'<numFmt numFmtId="{new}" formatCode="{_escape(code)}"/>')
        return new

    def _font(self, font_id: int, change: StyleChange) -> int:
        children = dict(_children(self.records["fonts"][font_id]))
        for name, on in (("b", change.bold), ("i", change.italic)):
            if on is True:
                children[name] = f"<{name}/>"
            elif on is False:
                children.pop(name, None)
        if change.size is not None:
            children["sz"] = f'<sz val="{_number(change.size)}"/>'
        if change.color is not None:
            children["color"] = f'<color rgb="FF{change.color.upper()}"/>'
        body = "".join(children[n] for n in _FONT_ORDER if n in children)
        body += "".join(v for n, v in children.items() if n not in _FONT_ORDER)
        return self._index("fonts", f"<font>{body}</font>")

    def _fill(self, rgb: str) -> int:
        record = (f'<fill><patternFill patternType="solid"><fgColor rgb="FF{rgb.upper()}"/>'
                  '<bgColor indexed="64"/></patternFill></fill>')  # fmt: skip
        return self._index("fills", record)

    def _border(self, border_id: int, sides: Mapping[str, str]) -> int:
        children = _children(self.records["borders"][border_id])
        out = []
        for name, element in children:
            if name in sides:
                element = f'<{name} style="{sides[name]}"><color indexed="64"/></{name}>'
            out.append(element)
        return self._index("borders", f"<border>{''.join(out)}</border>")

    def cell_format(self, base: int, change: StyleChange) -> int:
        """The cell format (``xf`` index) of a cell in format ``base`` with ``change`` made."""
        record = self.records["cellXfs"][base] if base < len(self.records["cellXfs"]) else None
        record = record or self.records["cellXfs"][0]
        head = re.match(r"<xf\b([^>]*?)/?>", record)
        assert head is not None
        attrs = dict(_ATTR.findall(head[1]))
        inner = dict(_children(record if not record.endswith("/>") else "<xf></xf>"))
        if change.number_format is not None:
            attrs["numFmtId"] = str(self.number_format_id(change.number_format))
            attrs["applyNumberFormat"] = "1"
        if any(v is not None for v in (change.bold, change.italic, change.size, change.color)):
            attrs["fontId"] = str(self._font(int(attrs.get("fontId", "0")), change))
            attrs["applyFont"] = "1"
        if change.fill is not None:
            attrs["fillId"] = str(self._fill(change.fill))
            attrs["applyFill"] = "1"
        if change.borders:
            attrs["borderId"] = str(self._border(int(attrs.get("borderId", "0")), change.borders))
            attrs["applyBorder"] = "1"
        align = dict(_ATTR.findall(inner.get("alignment", "")))
        for key, value in (
            ("horizontal", change.horizontal),
            ("vertical", change.vertical),
            ("wrapText", None if change.wrap is None else str(int(change.wrap))),
        ):
            if value is not None:
                align[key] = value
                attrs["applyAlignment"] = "1"  # fmt: skip
        if align:
            inner["alignment"] = "<alignment" + "".join(f' {k}="{v}"' for k, v in align.items())
            inner["alignment"] += "/>"
        if change.locked is not None:
            protection = dict(_ATTR.findall(inner.get("protection", "")))
            protection["locked"] = str(int(change.locked))
            inner["protection"] = (
                "<protection" + "".join(f' {k}="{v}"' for k, v in protection.items()) + "/>"
            )
            attrs["applyProtection"] = "1"
        ordered = [k for k in _XF_ORDER if k in attrs] + [k for k in attrs if k not in _XF_ORDER]
        start = "<xf" + "".join(f' {k}="{attrs[k]}"' for k in ordered)
        body = "".join(inner[k] for k in ("alignment", "protection", "extLst") if k in inner)
        return self._index("cellXfs", start + (f">{body}</xf>" if body else "/>"))

    # The part ----------------------------------------------------------------------------------

    def data(self) -> bytes:
        """The part with the added records at the end of their lists, and the counts updated."""
        text = self._text
        for name, added in self._added.items():
            if not added:
                continue
            total = len(self.records[name])
            m = re.search(rf"<(\w+:)?{name}\b([^>]*?)(/?)>", text)
            if m is None:
                at = min(
                    (i for after in _AFTER.get(name, ()) if (i := text.find(f"<{after}")) >= 0),
                    default=text.rindex("</"),
                )
                made = f'<{name} count="{total}">{"".join(added)}</{name}>'
                text = text[:at] + made + text[at:]
                continue
            p = m[1] or ""
            attrs = re.sub(r'\bcount="\d*"', f'count="{total}"', m[2])
            if "count=" not in attrs:
                attrs += f' count="{total}"'
            if m[3]:  # <list/>
                text = (
                    text[: m.start()]
                    + f"<{p}{name}{attrs}>{''.join(added)}</{p}{name}>"
                    + text[m.end() :]
                )
                continue
            close = text.index(f"</{p}{name}>", m.end())
            head = f"<{p}{name}{attrs}>"
            text = text[: m.start()] + head + text[m.end() : close] + "".join(added) + text[close:]
        return text.encode("utf-8")


def _escape(text: str) -> str:
    return text.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;")


def _unescape(text: str) -> str:
    return (
        text.replace("&quot;", '"').replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
    )


def restyle(
    source: str | os.PathLike[str],
    target: str | os.PathLike[str],
    changes: Mapping[str, Mapping[tuple[int, int], StyleChange]],
    *,
    limits: ReadLimits | None = None,
) -> int:
    """Write ``source`` to ``target`` with cells' formats changed; returns the cells changed.

    ``changes`` maps sheet names to (row, column), 1-based, to the change. Each cell keeps its
    content; ``styles.xml`` gains the records the changes need (or reuses the ones it holds)
    and every other part, the workbook part included, is copied as stored.
    """
    with Book(source, limits) as book:
        rels = book.package.relationships(book.workbook_part)
        part = next(t for typ, t, ext in rels.values() if typ.endswith("/styles") and not ext)
        styles = StylesEdit(book.package.read(part))
    current: dict[str, dict[tuple[int, int], int]] = {}
    with xlio.open(source, limits=limits) as wb:
        for name, cells in changes.items():
            wanted = set(cells)
            found = current.setdefault(name, {})
            for cell in wb[name].cells():
                if (cell.row, cell.column) in wanted:
                    found[cell.row, cell.column] = cell.style
    edits = {
        name: {at: Restyle(styles.cell_format(current[name].get(at, 0), change))
               for at, change in cells.items()}
        for name, cells in changes.items()
    }  # fmt: skip
    return write(source, target, {}, edits=edits, full_calc_on_load=None, limits=limits,
                 replace={part: styles.data()})  # fmt: skip
