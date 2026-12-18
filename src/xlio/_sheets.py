r"""Worksheets added, moved, hidden, colored, activated and selected, and defined names.

Behind ``xlio.edit``'s ``Workbook`` and ``Sheet.set_tab_color`` (:class:`BookEdit`; and
:func:`rebook`, file to file). What Excel writes when it does these, then saves (captures
``book_apply`` and ``book_ops``, Excel for Mac, and ``book_ops``' Windows twin; ``name_comment``,
Excel for Windows):

- An added worksheet takes ``sheetId`` one past the highest and its place in ``<sheets>``; the
  ``localSheetId`` of names on later sheets and ``activeTab`` follow their sheets. Its part
  declares the revision namespaces, with a revision id of its own, and holds a dimension, one
  sheet view, ``sheetFormatPr``, an empty ``sheetData`` and ``pageMargins``. A default name is
  the first ``SheetN`` no sheet has; with no place given, it goes before the active sheet.
- A moved sheet keeps its ``sheetId``; ``localSheetId`` and ``activeTab`` follow their sheets.
- A hidden sheet is ``state="hidden"`` or ``"veryHidden"`` after ``sheetId``; hiding the active
  sheet makes the next visible one active (or the one before, past the last), and on Windows,
  when it was the first tab shown, scrolls the tabs to it (``firstSheet``). The last visible
  sheet is not hidden.
- A tab color is ``<tabColor>``, the first child of ``sheetPr``: ``rgb="FFRRGGBB"``, or a theme
  color with its tint; removing it removes ``sheetPr`` when nothing else is left in it.
- The active sheet is ``activeTab`` on the first workbook view (absent for the first sheet), and
  ``tabSelected="1"`` on its sheet view, which no other sheet keeps. Sheets selected together
  each have ``tabSelected``; when they leave the active sheet out, the first of them as given
  becomes active.
- A defined name goes in its sorted place among those written: without regard to case or
  accents, ``_xlnm.`` aside, names of the same text in the order of their sheets' names. Setting
  a name the scope holds, in any case, replaces its text and takes the new case, keeping its
  comment unless given one; a comment follows ``name``, a line break in it ``_x000a_``. Names
  Excel refuses are refused (:func:`check_name`).
- ``docProps/app.xml`` counts and lists the sheets, a very hidden one left out, and the names
  that refer to ranges (``Sheet!Name`` for a sheet's name, ``_xlnm.`` dropped).

Excel's save also renames worksheet parts by position and renumbers the workbook's
relationships and content types; this writer keeps every part, id and order as written and adds
what is new at the end. Excel makes an added or moved sheet active; here only :class:`Activate`
does. A new sheet's ``sheetFormatPr`` is the caller's (Excel writes its own platform's); given
none, it copies the first worksheet whose default height is not set by hand. Not captured, and
done the conservative way: sheet names Excel would refuse (empty, past 31 characters,
``[]:*?/\``, an apostrophe at either end, a name the workbook holds in any case, ``History``)
are refused; ``Print_Area`` or ``Print_Titles`` for the workbook is refused (Excel wrote it for
sheet One, first, active and referred to at once); characters in a name beyond those Excel was
seen to take are refused.
"""

from __future__ import annotations

import os
import re
import tempfile
import unicodedata
from collections.abc import Callable, Mapping, Sequence
from contextlib import ExitStack
from dataclasses import dataclass
from typing import BinaryIO, Literal

from xlio import _fresh
from xlio._book import Book
from xlio._edit import PackageEdit
from xlio._layout import SheetFormat, new_format
from xlio._package import ReadLimits
from xlio._restyle import ColorSpec, color_element
from xlio._write import attribute_escape, formula_escape, with_attrs
from xlio.ns import DRAWING

__all__ = [
    "Activate",
    "AddChartSheet",
    "AddSheet",
    "BookEdit",
    "DeleteName",
    "MoveSheet",
    "SelectSheets",
    "SetName",
    "SheetState",
    "TabColor",
    "check_name",
    "rebook",
]

Platform = Literal["mac", "windows"]
WORKSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
CHARTSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet"
CHARTSHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
WORKSHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
_ATTR = re.compile(r"""\s+([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""")
_SHEET_ORDER = ("name", "sheetId", "state", "r:id")
_VIEW_ORDER = (
    "visibility",
    "minimized",
    "showHorizontalScroll",
    "showVerticalScroll",
    "showSheetTabs",
    "xWindow",
    "yWindow",
    "windowWidth",
    "windowHeight",
    "tabRatio",
    "firstSheet",
    "activeTab",
    "autoFilterDateGrouping",
)
_SHEET_VIEW_ORDER = (
    "windowProtection",
    "showFormulas",
    "showGridLines",
    "showRowColHeaders",
    "showZeros",
    "rightToLeft",
    "tabSelected",
    "showRuler",
    "showOutlineSymbols",
    "defaultGridColor",
    "showWhiteSpace",
    "view",
    "topLeftCell",
    "colorId",
    "zoomScale",
    "zoomScaleNormal",
    "zoomScaleSheetLayoutView",
    "zoomScalePageLayoutView",
    "workbookViewId",
)
# The workbook's children after definedNames (ECMA-376 Part 1, 18.2.27).
_AFTER_NAMES = (
    "calcPr",
    "oleSize",
    "customWorkbookViews",
    "pivotCaches",
    "smartTagPr",
    "smartTagTypes",
    "webPublishing",
    "fileRecoveryPr",
    "webPublishObjects",
    "extLst",
)
# CT_DefinedName's attributes in the schema's order (ECMA-376 Part 1, 18.2.5).
_NAME_ORDER = ("name", "comment", "customMenu", "description", "help", "statusBar", "localSheetId",
               "hidden", "function", "vbProcedure", "xlm", "functionGroupId", "shortcutKey",
               "publishToServer", "workbookParameter")  # fmt: skip
_BUILT_IN = {"print_area": "_xlnm.Print_Area", "print_titles": "_xlnm.Print_Titles",
             "_xlnm._filterdatabase": "_xlnm._FilterDatabase"}  # fmt: skip
_COLUMN_LIMIT, _ROW_LIMIT = 16_384, 1_048_576
_CHUNK = 1 << 16
_SPOOL = 8 << 20


# The changes ------------------------------------------------------------------------------------


@dataclass(frozen=True)
class AddSheet:
    """A new, empty worksheet at ``position`` (0-based; ``None``: the end).

    ``sheet_format`` gives its ``sheetFormatPr``; ``None`` copies an existing worksheet's.
    """

    name: str | None = None
    position: int | None = None
    sheet_format: SheetFormat | None = None


@dataclass(frozen=True)
class AddChartSheet:
    """A new chart sheet ``name`` at ``position`` (0-based), showing the drawing part given."""

    name: str
    position: int
    drawing: str


@dataclass(frozen=True)
class MoveSheet:
    """Sheet ``name`` moved to ``position`` (0-based, among the sheets as they end up)."""

    name: str
    position: int


@dataclass(frozen=True)
class SheetState:
    """Sheet ``name`` shown, hidden or very hidden."""

    name: str
    state: Literal["visible", "hidden", "veryHidden"]


@dataclass(frozen=True)
class TabColor:
    """Sheet ``name``'s tab colored (``"RRGGBB"`` or an ``xlio.Color``); ``None`` uncolors it."""

    name: str
    color: ColorSpec | None


@dataclass(frozen=True)
class Activate:
    """Sheet ``name`` made the active (and only selected) sheet."""

    name: str


@dataclass(frozen=True)
class SelectSheets:
    """Sheets ``names`` selected together.

    The active sheet stays active if it is among them, else the first of them as given becomes
    active.
    """

    names: tuple[str, ...]


@dataclass(frozen=True)
class SetName:
    """Name ``name`` set to ``text`` (a formula in file form, without ``=``).

    ``sheet`` is the sheet whose name it is, ``None`` for the workbook's; ``comment`` the name's
    comment (``None`` keeps a name's own, or gives a new one none).
    """

    name: str
    text: str
    sheet: str | None = None
    comment: str | None = None
    hidden: bool = False


@dataclass(frozen=True)
class DeleteName:
    """Name ``name`` of ``sheet`` (``None``: of the workbook) removed."""

    name: str
    sheet: str | None = None


@dataclass(frozen=True)
class Protect:
    """The workbook's ``workbookProtection`` element set to ``element`` (``None`` removes it).

    ``element`` holds ``{p}`` where the workbook part's prefix goes.
    """

    element: str | None


Change = (
    AddSheet
    | AddChartSheet
    | MoveSheet
    | SheetState
    | TabColor
    | Activate
    | SelectSheets
    | SetName
    | DeleteName
    | Protect
)


# Names ------------------------------------------------------------------------------------------


def _letters_value(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def check_name(name: str) -> None:
    r"""Refuse a defined name Excel refuses (capture ``book_apply``), or one not captured.

    Raises:
        ValueError: Empty, past 255 characters, ``TRUE`` or ``FALSE``, a cell reference in A1
            (up to ``XFD1048576``) or R1C1 form, ``_xlnm.`` before it, a first character other
            than a letter, ``_`` or ``\``, or a character other than letters, digits, ``_``,
            ``.``, ``?`` and ``\``.
    """
    if not name or len(name) > 255:
        raise ValueError(f"not a name Excel takes (length): {name[:40]!r}")
    if name.upper() in ("TRUE", "FALSE") or name.lower().startswith("_xlnm."):
        raise ValueError(f"not a name Excel takes: {name!r}")
    first = name[0]
    if not (first.isalpha() or first in "_\\"):
        raise ValueError(f"not a name Excel takes (first character): {name!r}")
    if any(not (ch.isalnum() or ch in "_.?\\") for ch in name):
        raise ValueError(f"not a name Excel takes (character): {name!r}")
    a1 = re.fullmatch(r"([A-Za-z]{1,3})(\d+)", name)
    if a1 and _letters_value(a1[1]) <= _COLUMN_LIMIT and 1 <= int(a1[2]) <= _ROW_LIMIT:
        raise ValueError(f"not a name Excel takes (a cell reference): {name!r}")
    if re.fullmatch(r"[Rr]\d*(?:[Cc]\d*)?|[Cc]\d*", name):
        raise ValueError(f"not a name Excel takes (an R1C1 reference): {name!r}")


def _sort_key(text: str) -> str:
    text = text[6:] if text.lower().startswith("_xlnm.") else text
    plain = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in plain if not unicodedata.combining(ch)).casefold()


_REF = r"(?:'(?:[^']|'')+'|[^'!:\s,()]+)!\$?(?:[A-Za-z]{1,3}\$?\d+|[A-Za-z]{1,3}|\d+)"
_RANGES = re.compile(
    rf"{_REF}(?::\$?(?:[A-Za-z]{{1,3}}\$?\d+|[A-Za-z]{{1,3}}|\d+))?"
    rf"(?:,{_REF}(?::\$?(?:[A-Za-z]{{1,3}}\$?\d+|[A-Za-z]{{1,3}}|\d+))?)*"
)


# The model of the workbook part -----------------------------------------------------------------


@dataclass(eq=False)
class _Sheet:
    attrs: dict[str, str]
    raw: str | None  # the <sheet> tag as written, while unchanged
    part: str | None
    tab_color: ColorSpec | bool | None = False  # False: unchanged
    new: bool = False

    @property
    def name(self) -> str:
        return _unescape(self.attrs.get("name", ""))

    @property
    def visible(self) -> bool:
        return self.attrs.get("state", "visible") == "visible"


@dataclass(eq=False)
class _Name:
    attrs: dict[str, str]
    text: str  # as written (escaped)
    sheet: _Sheet | None
    raw: str | None  # the element as written, while unchanged
    index: int | None = None  # localSheetId as written

    @property
    def name(self) -> str:
        return self.attrs.get("name", "")


def _attrs(tag: str) -> dict[str, str]:
    head = re.match(r"<[^\s>/]+", tag)
    assert head is not None
    rest = tag[head.end() :]
    return {m[1]: (m[2] if m[2] is not None else m[3]) for m in _ATTR.finditer(rest)}


def _tag(prefix: str, name: str, attrs: dict[str, str], order: Sequence[str]) -> str:
    keys = [k for k in order if k in attrs] + [k for k in attrs if k not in order]
    return f"<{prefix}{name}" + "".join(f' {k}="{attrs[k]}"' for k in keys)


def _escape(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _attr_text(text: str) -> str:
    """``text`` as an attribute's value, as Excel writes a name's comment.

    Escaped, a line break written ``_x000a_`` (``tests/captures/windows/name_comment.tsv``), every
    control character in the same form and an underscore that would read as such an escape
    written ``_x005f_``, as Excel writes a pivot cache's text (capture ``pivot_control_text``).
    """
    return attribute_escape(text)


def _unescape(text: str) -> str:
    return (
        text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", '"')
        .replace("&apos;", "'")
        .replace("&amp;", "&")
    )


def _check_sheet_name(name: str, taken: Sequence[str]) -> None:
    if (
        not name
        or len(name) > 31
        or any(ch in name for ch in "[]:*?/\\")
        or any(ch < " " for ch in name)
    ):
        raise ValueError(f"not a sheet name Excel takes: {name!r}")
    if name[0] == "'" or name[-1] == "'" or name.casefold() == "history":
        raise ValueError(f"not a sheet name Excel takes: {name!r}")
    if name.casefold() in {t.casefold() for t in taken}:
        raise ValueError(f"the workbook holds a sheet named {name!r}")


class _Workbook:
    """The workbook part's sheets, views and names, changed in memory."""

    def __init__(
        self,
        book: Book,
        text: str,
        platform: Platform = "windows",
        parts: Mapping[str, str] | None = None,
    ) -> None:
        self.text = text
        self.platform = platform
        m = re.search(r"<([\w.-]+:)?workbook\b", text)
        self.prefix = (m[1] or "") if m else ""
        sheets = re.search(r"<(?:[\w.-]+:)?sheets\b[^>]*>(.*?)</(?:[\w.-]+:)?sheets>", text, re.S)
        if sheets is None:
            raise ValueError("the workbook part has no sheets")
        self.sheets_span = sheets.span(1)
        by_place = {info.position: info.part for info in book.sheets}
        self.sheets: list[_Sheet] = []
        for k, m in enumerate(re.finditer(r"<(?:[\w.-]+:)?sheet\b[^>]*?/>", sheets[1])):
            attrs = _attrs(m[0])
            rid = next((v for a, v in attrs.items() if a.endswith(":id")), None)
            # by relationship id when the caller resolves them (the part as edited), else by place
            part = parts.get(rid or "") if parts is not None else by_place.get(k)
            self.sheets.append(_Sheet(attrs, m[0], part))
        self.rid_attr = next((k for s in self.sheets for k in s.attrs if k.endswith(":id")), "r:id")
        view = re.search(r"<(?:[\w.-]+:)?workbookView\b[^>]*?/?>", text)
        self.view = view
        tab = _attrs(view[0]).get("activeTab", "0") if view else "0"
        at = int(tab) if tab.isdigit() else 0
        self.active: _Sheet | None = self.sheets[at] if at < len(self.sheets) else None
        self.active_changed = False
        self.group: list[_Sheet] | None = None  # the selected sheets, once changed
        first = _attrs(view[0]).get("firstSheet", "0") if view else "0"
        self.first_at = int(first) if first.isdigit() else 0  # the first tab shown, as written
        self.first_shown: _Sheet | None = None  # the first tab shown, once changed
        names = re.search(
            r"<(?:[\w.-]+:)?definedNames\b[^>]*?(?:/>|>(.*?)</(?:[\w.-]+:)?definedNames>)",
            text,
            re.S,
        )
        self.names_span = names.span() if names else None
        found = re.search(r"<(?:[\w.-]+:)?workbookProtection\b[^>]*?/>", text)
        self.protection_span = found.span() if found else None
        self.protection: Protect | None = None
        self.names: list[_Name] = []
        self.names_changed = False
        pattern = r"<(?:[\w.-]+:)?definedName\b([^>]*?)(?:/>|>(.*?)</(?:[\w.-]+:)?definedName>)"
        for m in re.finditer(pattern, (names[1] or "") if names else "", re.S):
            attrs = _attrs("<x" + m[1] + ">")
            local = attrs.get("localSheetId")
            index = int(local) if local is not None and local.isdigit() else None
            scope = self.sheets[index] if index is not None and index < len(self.sheets) else None
            self.names.append(_Name(attrs, m[2] or "", scope, m[0], index))

    # Sheets ------------------------------------------------------------------------------------

    def find(self, name: str) -> _Sheet:
        for sheet in self.sheets:
            if sheet.name == name:
                return sheet
        raise KeyError(f"no sheet named {name!r}")

    def add(self, change: AddSheet | AddChartSheet, part: str, rid: str) -> _Sheet:
        taken = [s.name for s in self.sheets]
        name = change.name
        if name is None:
            n = 1
            while f"sheet{n}" in {t.casefold() for t in taken}:
                n += 1
            name = f"Sheet{n}"
        _check_sheet_name(name, taken)
        ids = [int(s.attrs["sheetId"]) for s in self.sheets if s.attrs.get("sheetId", "").isdigit()]
        attrs = {"name": _escape(name), "sheetId": str(max([0, *ids]) + 1), self.rid_attr: rid}
        sheet = _Sheet(attrs, None, part, new=True)
        at = len(self.sheets) if change.position is None else change.position
        if not 0 <= at <= len(self.sheets):
            raise ValueError(f"no position {at} for a sheet")
        self.sheets.insert(at, sheet)
        return sheet

    def move(self, change: MoveSheet) -> None:
        sheet = self.find(change.name)
        if not 0 <= change.position < len(self.sheets):
            raise ValueError(f"no position {change.position} for a sheet")
        self.sheets.remove(sheet)
        self.sheets.insert(change.position, sheet)

    def state(self, change: SheetState) -> None:
        sheet = self.find(change.name)
        if change.state != "visible" and not any(s.visible for s in self.sheets if s is not sheet):
            raise ValueError("a workbook keeps one visible sheet")
        attrs = dict(sheet.attrs)
        if change.state == "visible":
            attrs.pop("state", None)
        else:
            attrs["state"] = change.state
        if attrs != sheet.attrs:
            sheet.attrs, sheet.raw = attrs, None
        if sheet is self.active and not sheet.visible:
            k = self.sheets.index(sheet)
            after = [s for s in self.sheets[k + 1 :] if s.visible]
            before = [s for s in self.sheets[:k] if s.visible]
            self.activate(after[0] if after else before[-1])
            shown = self.first_shown
            at = self.sheets.index(shown) if shown is not None else self.first_at
            if self.platform == "windows" and k == at:
                # Excel for Windows scrolls the tabs to the sheet it activates (capture book_ops,
                # case "hide active"); the Mac leaves firstSheet alone.
                self.first_shown = self.active

    def activate(self, sheet: _Sheet) -> None:
        if not sheet.visible:
            raise ValueError(f"{sheet.name!r} is hidden")
        if sheet is not self.active:
            self.active, self.active_changed = sheet, True
        self.group = [sheet]

    def select(self, change: SelectSheets) -> None:
        group = [self.find(n) for n in change.names]
        if not group or len({id(s) for s in group}) != len(group):
            raise ValueError("select at least one sheet, each once")
        hidden = [s.name for s in group if not s.visible]
        if hidden:
            raise ValueError(f"{hidden[0]!r} is hidden")
        if self.active not in group:
            self.active, self.active_changed = group[0], True
        group.sort(key=self.sheets.index)
        self.group = group

    # Names -------------------------------------------------------------------------------------

    def _scope(self, sheet: str | None) -> _Sheet | None:
        return None if sheet is None else self.find(sheet)

    def set_name(self, change: SetName) -> None:
        scope = self._scope(change.sheet)
        name = change.name
        if name.casefold() in _BUILT_IN:
            if scope is None:
                raise ValueError(f"{name} is a sheet's name: give its sheet")
            name = _BUILT_IN[name.casefold()]
        else:
            check_name(name)
        text = formula_escape(change.text)
        comment = {} if change.comment is None else {"comment": _attr_text(change.comment)}
        if change.hidden:
            comment["hidden"] = "1"
        for item in self.names:
            if item.sheet is scope and item.name.casefold() == _escape(name).casefold():
                item.attrs = {**item.attrs, "name": _escape(name), **comment}
                item.text, item.raw = text, None
                self.names_changed = True
                return
        attrs = {"name": _escape(name), **comment}
        made = _Name(attrs, text, scope, None)
        key = self._key(made)
        at = next(
            (k for k, item in enumerate(self.names) if self._key(item) > key), len(self.names)
        )
        self.names.insert(at, made)
        self.names_changed = True

    def _key(self, item: _Name) -> tuple[str, int, str]:
        scope = item.sheet
        return (
            _sort_key(_unescape(item.name)),
            0 if scope is None else 1,
            "" if scope is None else _sort_key(_unescape(scope.name)),
        )

    def delete_name(self, change: DeleteName) -> None:
        scope = self._scope(change.sheet)
        wanted = _BUILT_IN.get(change.name.casefold(), change.name)
        for item in self.names:
            if item.sheet is scope and _unescape(item.name).casefold() == wanted.casefold():
                self.names.remove(item)
                self.names_changed = True
                return
        raise KeyError(f"no name {change.name!r} of {change.sheet or 'the workbook'}")

    # Writing -----------------------------------------------------------------------------------

    def data(self) -> bytes:
        text = self.text
        p = self.prefix
        edits: list[tuple[int, int, str]] = []
        order = list(self.sheets)
        sheets = ""
        for sheet in order:
            sheets += (
                sheet.raw
                if sheet.raw is not None
                else _tag(p, "sheet", sheet.attrs, _SHEET_ORDER) + "/>"
            )
        edits.append((*self.sheets_span, sheets))
        position = {id(s): k for k, s in enumerate(order)}
        names_moved = any(
            item.sheet is not None and position[id(item.sheet)] != item.index for item in self.names
        )
        if self.names_changed or names_moved:
            body = ""
            for item in self.names:
                if item.sheet is not None:
                    local = str(position[id(item.sheet)])
                    if item.raw is not None and item.index != int(local):
                        item.raw = None
                        item.attrs = {**item.attrs, "localSheetId": local}
                    item.attrs = {**item.attrs, "localSheetId": local}
                if item.raw is not None:
                    body += item.raw
                else:
                    attrs = item.attrs
                    keys = [k for k in _NAME_ORDER if k in attrs]
                    keys += [k for k in attrs if k not in _NAME_ORDER]
                    body += (
                        f"<{p}definedName"
                        + "".join(f' {k}="{attrs[k]}"' for k in keys)
                        + f">{item.text}</{p}definedName>"
                    )
            element = f"<{p}definedNames>{body}</{p}definedNames>" if body else ""
            if self.names_span is not None:
                edits.append((*self.names_span, element))
            elif element:
                at = next(
                    (
                        m.start()
                        for n in _AFTER_NAMES
                        if (m := re.search(rf"<(?:[\w.-]+:)?{n}\b", text))
                    ),
                    None,
                )
                if at is None:
                    at = text.rindex("</")
                edits.append((at, at, element))
        active = position[id(self.active)] if self.active is not None else 0
        old = _attrs(self.view[0]) if self.view else {}
        changes: dict[str, str | None] = {}
        if str(active) != old.get("activeTab", "0"):
            changes["activeTab"] = str(active) if active else None
        if self.first_shown is not None:
            first = position[id(self.first_shown)]
            if str(first) != old.get("firstSheet", "0"):
                changes["firstSheet"] = str(first) if first else None
        if changes and self.view is not None:
            tag = with_attrs(self.view[0].encode(), changes, _VIEW_ORDER).decode()
            edits.append((*self.view.span(), tag))
        elif any(v is not None for v in changes.values()):
            at = text.index(f"<{p}sheets")
            body = "".join(f' {k}="{changes[k]}"' for k in _VIEW_ORDER
                           if changes.get(k) is not None)  # fmt: skip
            edits.append((at, at, f"<{p}bookViews><{p}workbookView{body}/></{p}bookViews>"))
        if self.protection is not None:
            element = (self.protection.element or "").replace("{p}", p)
            if self.protection_span is not None:
                edits.append((*self.protection_span, element))
            elif element:
                at = next(
                    (m.start() for n in ("bookViews", "sheets")
                     if (m := re.search(rf"<(?:[\w.-]+:)?{n}\b", text))),
                    None,
                )  # fmt: skip
                if at is not None:
                    edits.append((at, at, element))
        for start, end, new in sorted(edits, reverse=True):
            text = text[:start] + new + text[end:]
        return text.encode("utf-8")


# Sheet parts ------------------------------------------------------------------------------------


def _new_sheet(format_attrs: str, selected: bool) -> bytes:
    """A new worksheet's part, as Excel writes one (capture ``book_ops``): a fresh ``xr:uid``."""
    view = (
        '<sheetView tabSelected="1" workbookViewId="0"/>'
        if selected
        else ('<sheetView workbookViewId="0"/>')
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'mc:Ignorable="x14ac xr xr2 xr3" '
        'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" '
        'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
        'xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2" '
        'xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" '
        f'xr:uid="{_fresh.guid()}">'
        f'<dimension ref="A1"/><sheetViews>{view}</sheetViews>'
        f"<sheetFormatPr{format_attrs}/><sheetData/>"
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
        "</worksheet>"
    ).encode()


def _new_chart_sheet() -> bytes:
    """A new chart sheet's part, unselected, its drawing related first (``rId1``).

    As Excel writes one (capture ``chart_features``, case ``chart_sheet``). Excel also writes the
    zoom its window gave the sheet (``zoomScale``), which ``zoomToFit`` has it work out again.
    """
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'mc:Ignorable="xr xr3" '
        'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
        'xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" '
        f'xr:uid="{_fresh.guid()}">'
        '<sheetPr/><sheetViews><sheetView workbookViewId="0" zoomToFit="1"/></sheetViews>'
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
        '<drawing r:id="rId1"/></chartsheet>'
    ).encode()


def _format_attrs(head: bytes) -> str:
    """A sheet's ``sheetFormatPr``: its ``baseColWidth``, ``defaultRowHeight``, ``dyDescent``."""
    m = re.search(rb"<(?:[\w.-]+:)?sheetFormatPr\b[^>]*>", head)
    attrs = _attrs(m[0].decode()) if m else {}
    out = ""
    for key in ("baseColWidth", "defaultRowHeight", "x14ac:dyDescent"):
        if key in attrs:
            out += f' {key}="{attrs[key]}"'
    return out if "defaultRowHeight" in out else out + ' defaultRowHeight="15"'


def _head_edit(
    tab_color: ColorSpec | bool | None, selected: bool | None
) -> Callable[[bytes], bytes]:
    """An edit of a sheet part's head (what comes before ``sheetData``)."""

    def edit(head: bytes) -> bytes:
        root = re.search(rb"<([\w.-]+:)?(?:work|chart)sheet\b[^>]*>", head)
        if root is None:
            return head
        p = root[1] or b""
        if tab_color is not False:
            color = (
                b""
                if tab_color is None or tab_color is True
                else color_element(p.decode() + "tabColor", tab_color).encode()
            )
            pr = re.search(rb"<(?:[\w.-]+:)?sheetPr\b[^>]*?(/?)>", head)
            if pr is None:
                if color:
                    at = root.end()
                    head = (
                        head[:at]
                        + b"<"
                        + p
                        + b"sheetPr>"
                        + color
                        + b"</"
                        + p
                        + b"sheetPr>"
                        + head[at:]
                    )
            else:
                if pr[1] and not color:  # <sheetPr .../>, no color to remove
                    pass
                elif pr[1]:  # <sheetPr .../>
                    open_tag = pr[0][:-2].rstrip() + b">"
                    head = (
                        head[: pr.start()]
                        + open_tag
                        + color
                        + b"</"
                        + p
                        + b"sheetPr>"
                        + head[pr.end() :]
                    )
                else:
                    close = head.index(b"sheetPr>", pr.end())
                    inner = head[pr.end() : close]
                    inner = re.sub(rb"<(?:[\w.-]+:)?tabColor\b[^>]*?/>", b"", inner, count=1)
                    inner = re.sub(
                        rb"<(?:[\w.-]+:)?tabColor\b.*?</(?:[\w.-]+:)?tabColor>",
                        b"",
                        inner,
                        count=1,
                        flags=re.S,
                    )
                    end = close + len(b"sheetPr>")
                    bare = re.fullmatch(rb"<(?:[\w.-]+:)?sheetPr\s*>", pr[0]) is not None
                    if not color and bare and re.fullmatch(rb"\s*</(?:[\w.-]+:)?", inner):
                        head = head[: pr.start()] + head[end:]  # Excel drops it, emptied
                    else:
                        head = head[: pr.end()] + color + inner + head[close:]
        if selected is not None:
            view = re.search(rb"<(?:[\w.-]+:)?sheetView\b[^>]*?/?>", head)
            if view is not None:
                tag = with_attrs(
                    view[0], {"tabSelected": "1" if selected else None}, _SHEET_VIEW_ORDER
                )
                head = head[: view.start()] + tag + head[view.end() :]
        return head

    return edit


def _spool_with_head(stream: BinaryIO, edit: Callable[[bytes], bytes]) -> BinaryIO:
    """The part with its head (up to ``sheetData``) edited and the rest copied as stored."""
    spool = tempfile.SpooledTemporaryFile(max_size=_SPOOL)  # noqa: SIM115 (closed by caller)
    head = b""
    while True:
        chunk = stream.read(_CHUNK)
        head += chunk
        m = re.search(rb"<(?:[\w.-]+:)?sheetData\b", head)
        if m is not None or not chunk:
            at = m.start() if m else len(head)
            spool.write(edit(head[:at]) + head[at:])
            break
    while chunk := stream.read(_CHUNK):
        spool.write(chunk)
    return spool  # type: ignore[return-value]


# docProps/app.xml -------------------------------------------------------------------------------


def _app(
    data: bytes, sheets: Sequence[str], names: Sequence[str], charts: Sequence[str] = ()
) -> bytes:
    """``HeadingPairs`` and ``TitlesOfParts`` with the sheets and named ranges given.

    The chart sheets go under ``Charts``, after the worksheets (capture ``chart_features``).
    """
    text = data.decode("utf-8")
    pairs = re.search(
        r"<HeadingPairs>\s*<vt:vector\b[^>]*>(.*?)</vt:vector>\s*</HeadingPairs>", text, re.S
    )
    titles = re.search(
        r"<TitlesOfParts>\s*<vt:vector\b[^>]*>(.*?)</vt:vector>\s*</TitlesOfParts>", text, re.S
    )
    if pairs is None or titles is None:
        return data
    groups = re.findall(
        r"<vt:variant>\s*<vt:lpstr>(.*?)</vt:lpstr>\s*</vt:variant>\s*"
        r"<vt:variant>\s*<vt:i4>(\d+)</vt:i4>\s*</vt:variant>",
        pairs[1],
        re.S,
    )
    items = re.findall(r"<vt:lpstr>(.*?)</vt:lpstr>|<vt:lpstr/>", titles[1], re.S)
    lists: list[tuple[str, list[str]]] = []
    at = 0
    for heading, count in groups:
        lists.append((heading, items[at : at + int(count)]))
        at += int(count)
    new = {"Worksheets": [_escape(s) for s in sheets], "Charts": [_escape(c) for c in charts],
           "Named Ranges": [_escape(n) for n in names]}  # fmt: skip
    out: list[tuple[str, list[str]]] = []
    seen = set()
    for heading, entries in lists:
        if heading in new:
            seen.add(heading)
            if new[heading]:
                out.append((heading, new[heading]))
        else:
            out.append((heading, entries))
        if heading == "Worksheets":
            for later in ("Charts", "Named Ranges"):
                if later not in [h for h, _ in lists] and new[later]:
                    out.append((later, new[later]))
                    seen.add(later)
    if "Worksheets" not in seen and sheets:
        out.insert(0, ("Worksheets", new["Worksheets"]))
    variants = "".join(
        f"<vt:variant><vt:lpstr>{h}</vt:lpstr></vt:variant>"
        f"<vt:variant><vt:i4>{len(e)}</vt:i4></vt:variant>"
        for h, e in out
    )
    flat = [entry for _, entries in out for entry in entries]
    pairs_new = (
        f'<HeadingPairs><vt:vector size="{2 * len(out)}" baseType="variant">{variants}'
        "</vt:vector></HeadingPairs>"
    )
    titles_new = (
        f'<TitlesOfParts><vt:vector size="{len(flat)}" baseType="lpstr">'
        + "".join(f"<vt:lpstr>{e}</vt:lpstr>" for e in flat)
        + "</vt:vector></TitlesOfParts>"
    )
    if pairs_new == pairs[0] and titles_new == titles[0]:
        return data
    text = text[: titles.start()] + titles_new + text[titles.end() :]
    text = text[: pairs.start()] + pairs_new + text[pairs.end() :]
    return text.encode("utf-8")


# The whole --------------------------------------------------------------------------------------


class BookEdit:
    """The workbook part's sheets, views and names as an edit changes them, change by change.

    Each change is checked and made in memory at once (an added sheet's part and relationship
    go into ``edit`` then, unselected); :meth:`finish` writes the workbook part, the heads of the
    sheets whose tab color or selection changed, and ``docProps/app.xml`` into an edit.
    """

    def __init__(self, book: Book, edit: PackageEdit, platform: Platform = "windows") -> None:
        self._book = book
        self._edit = edit
        self.workbook_part = book.workbook_part
        text = edit.read(self.workbook_part).decode("utf-8")
        rels = edit.relationships(self.workbook_part)
        self._kinds = {t: kind.rsplit("/", 1)[-1] for _, kind, t, ext in rels if not ext}
        by_rid = {rid: t for rid, _, t, ext in rels if not ext}
        self.model = _Workbook(book, text, platform, by_rid)
        self._formats: str | None = None
        self.changed = False
        self.added = False
        self._app = False

    def sheets(self) -> list[tuple[str, str, str]]:
        """(name, part, kind) of every sheet with a part, in the workbook's order."""
        return [
            (s.name, s.part, self._kinds.get(s.part, "other"))
            for s in self.model.sheets
            if s.part is not None
        ]

    def _new_formats(self) -> str:
        """An added sheet's ``sheetFormatPr`` attributes.

        Those of the first worksheet whose default height is not set by hand, else the first
        worksheet's.
        """
        if self._formats is None:
            found: list[str] = []
            for info in self._book.sheets:
                if info.kind != "worksheet":
                    continue
                with self._book.package.part(info.part) as stream:
                    head = stream.read(_CHUNK * 4)
                m = re.search(rb"<(?:[\w.-]+:)?sheetFormatPr\b[^>]*>", head)
                found.append(_format_attrs(head))
                if m is None or b'customHeight="1"' not in m[0]:
                    found.insert(0, found.pop())
                    break
            self._formats = found[0] if found else ' defaultRowHeight="15"'
        return self._formats

    def apply(self, change: Change) -> str | None:
        """Make ``change``; returns an added sheet's part.

        Refusals raise ``ValueError``, a sheet the workbook lacks ``KeyError``, and leave
        everything as it was.
        """
        model = self.model
        part = None
        if isinstance(change, AddSheet):
            if change.name is not None:
                _check_sheet_name(change.name, [s.name for s in model.sheets])
            if change.position is not None and not 0 <= change.position <= len(model.sheets):
                raise ValueError(f"no position {change.position} for a sheet")
            part = self._edit.free_name("xl/worksheets/sheet{}.xml")
            formats = (
                new_format(change.sheet_format)
                if change.sheet_format is not None
                else self._new_formats()
            )
            self._edit.add(part, _new_sheet(formats, False), WORKSHEET_TYPE)
            rid = self._edit.relate(self.workbook_part, part, WORKSHEET)
            model.add(change, part, rid)
            self._kinds[part] = "worksheet"
            self.added = self._app = True
        elif isinstance(change, AddChartSheet):
            part = self._edit.free_name("xl/chartsheets/sheet{}.xml")
            self._edit.add(part, _new_chart_sheet(), CHARTSHEET_TYPE)
            self._edit.relate(part, change.drawing, DRAWING)
            rid = self._edit.relate(self.workbook_part, part, CHARTSHEET)
            model.add(change, part, rid)
            self._kinds[part] = "chartsheet"
            self._app = True
        elif isinstance(change, MoveSheet):
            model.move(change)
            self._app = True
        elif isinstance(change, SheetState):
            model.state(change)
            self._app = True
        elif isinstance(change, TabColor):
            sheet = model.find(change.name)
            if change.color is not None:
                color_element("tabColor", change.color)  # refuses what is not a color
            sheet.tab_color = change.color
        elif isinstance(change, Activate):
            model.activate(model.find(change.name))
        elif isinstance(change, SelectSheets):
            model.select(change)
        elif isinstance(change, SetName):
            model.set_name(change)
            self._app = True
        elif isinstance(change, DeleteName):
            model.delete_name(change)
            self._app = True
        elif isinstance(change, Protect):
            model.protection = change
        self.changed = True
        return part

    def refresh_app(self, edit: PackageEdit) -> None:
        """Make ``docProps/app.xml`` list the sheets and names the workbook part holds."""
        self._app = True
        self._write_app(edit)

    def finish(self, edit: PackageEdit, stack: ExitStack) -> None:
        """Write the changes into ``edit`` (this edit or a copy of it).

        ``stack`` keeps the sheets' rewritten parts open until the edit is saved.
        """
        if not self.changed:
            return
        model = self.model
        edit.set(self.workbook_part, model.data())
        wanted = None if model.group is None else {id(s) for s in model.group}
        for sheet in model.sheets:
            if sheet.part is None:
                continue
            selected = None if wanted is None else id(sheet) in wanted
            if selected is not None:
                with edit.open_part(sheet.part) as stream:
                    if _is_selected(stream) == selected:
                        selected = None
            if sheet.tab_color is False and selected is None:
                continue
            if edit.is_new(sheet.part):  # a sheet added here: small, rewritten whole
                edit.set(sheet.part, _head_edit(sheet.tab_color, selected)(edit.read(sheet.part)))
                continue
            with edit.open_part(sheet.part) as stream:
                spool = _spool_with_head(stream, _head_edit(sheet.tab_color, selected))
            stack.callback(spool.close)
            edit.set_spooled(sheet.part, spool)
        self._write_app(edit)

    def _write_app(self, edit: PackageEdit) -> None:
        model = self.model
        if self._app and edit.exists("docProps/app.xml"):
            listed = [s for s in model.sheets if s.attrs.get("state") != "veryHidden"]
            charts = [s.name for s in listed if self._kinds.get(s.part or "") == "chartsheet"]
            shown = [s.name for s in listed if s.name not in charts]
            ranges = []
            for item in model.names:
                if item.attrs.get("hidden") in ("1", "true") or not _RANGES.fullmatch(
                    _unescape(item.text)
                ):
                    continue
                label = _unescape(item.name)
                label = label[6:] if label.startswith("_xlnm.") else label
                ranges.append(
                    label if item.sheet is None else f"{_quoted(item.sheet.name)}!{label}"
                )
            app = _app(edit.read("docProps/app.xml"), shown, ranges, charts)
            if app != edit.read("docProps/app.xml"):
                edit.set("docProps/app.xml", app)


def _quoted(sheet: str) -> str:
    r"""A sheet's name as Excel titles a name scoped to it in ``docProps/app.xml``.

    Plain when it starts with a letter (any script's) or ``_`` and holds only letters, digits,
    ``_`` and ``.``, and is no cell reference in A1 or R1C1 form; otherwise quoted, a quote in it
    doubled (capture ``name_titles``, both platforms: ``'Other sheet'``, ``'O''Neil'``, ``'1st'``,
    ``'A1'``, ``'R2C3'``, ``'Tab-x'``; ``Ünïcode``, ``_under``, ``a.b`` plain). A leading ``\``
    is taken as plain, as a defined name may start with one; not captured.
    """
    plain = re.fullmatch(r"[^\W\d][\w.]*|\\[\w.]*", sheet) is not None
    a1 = re.fullmatch(r"([A-Za-z]{1,3})(\d+)", sheet)
    if a1 and _letters_value(a1[1]) <= _COLUMN_LIMIT and 1 <= int(a1[2]) <= _ROW_LIMIT:
        plain = False
    if re.fullmatch(r"[Rr]\d*(?:[Cc]\d*)?|[Cc]\d*", sheet):
        plain = False
    return sheet if plain else "'" + sheet.replace("'", "''") + "'"


def _is_selected(stream: BinaryIO) -> bool:
    """Whether a sheet part's first sheet view is selected (``tabSelected``)."""
    head = b""
    while chunk := stream.read(_CHUNK):
        head += chunk
        if re.search(rb"<(?:[\w.-]+:)?(?:sheetData|sheetFormatPr|cols)\b", head):
            break
    view = re.search(rb"<(?:[\w.-]+:)?sheetView\b[^>]*>", head)
    return view is not None and re.search(rb'\btabSelected="(?:1|true)"', view[0]) is not None


def rebook(
    source: str | os.PathLike[str],
    target: str | os.PathLike[str],
    changes: Sequence[Change],
    *,
    limits: ReadLimits | None = None,
    platform: Platform = "windows",
) -> None:
    """Write ``source`` to ``target`` with ``changes`` made in order.

    Every part they do not touch is copied as stored; a sheet part they touch (its tab color, or
    whether it is selected) has only its head rewritten.
    """
    with Book(source, limits) as book, ExitStack() as stack:
        edit = PackageEdit(book.package)
        book_edit = BookEdit(book, edit, platform)
        for change in changes:
            book_edit.apply(change)
        book_edit.finish(edit, stack)
        edit.save(target, source)
