"""A binary sheet's layout as the XML an xlsx file holds: sizes, views, printing, protection.

What Excel leaves out of an xlsx file, because it is the default, is left out here too.
"""

from __future__ import annotations

import base64
from collections.abc import Callable
from typing import ClassVar

from xlio._binary._markup import NotRead, attribute, escaped, preserved
from xlio._binary._records import Fields, double
from xlio._binary._styles import read_color
from xlio._binary._tokens import letters
from xlio._package import PackageError

__all__ = [
    "Layout",
    "Lists",
    "book_protection",
    "book_view",
    "cell_ranges",
    "file_sharing",
    "row_look",
]

_LAST_ROW = 1_048_575
_LAST_COLUMN = 16_383
_NONE = 0xFFFFFFFF
_PANES = ("bottomRight", "topRight", "bottomLeft", "topLeft")
_TOP_LEFT = 3
_VIEWS = ("normal", "pageBreakPreview", "pageLayout")
_ERRORS = ("displayed", "blank", "dash", "NA")
_FLAGS = ("objects", "scenarios", "formatCells", "formatColumns", "formatRows", "insertColumns",
          "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows", "selectLockedCells",
          "sort", "autoFilter", "pivotTables", "selectUnlockedCells")  # fmt: skip
_FREE = frozenset({"objects", "scenarios", "selectLockedCells", "selectUnlockedCells"})
"""What a protected sheet allows unless the xlsx attribute says otherwise."""


def _on(flags: int, *names: tuple[int, str]) -> str:
    """The attributes whose bit is set."""
    return "".join(f' {name}="1"' for bit, name in names if flags >> bit & 1)


def _off(flags: int, *names: tuple[int, str]) -> str:
    """The attributes, on by default, whose bit is not set."""
    return "".join(f' {name}="0"' for bit, name in names if not flags >> bit & 1)


def _cell(row: int, column: int, part: str) -> str:
    if row > _LAST_ROW or column > _LAST_COLUMN:
        raise PackageError(f"{part}: a cell off the sheet")
    return f"{letters(column)}{row + 1}"


def cell_ranges(f: Fields, count: int | None = None) -> tuple[str, tuple[int, int]]:
    """A list of ranges, behind its count (``UncheckedSqRfX``) unless ``count`` gives it.

    With them, the corner a rule's formulas count from: the topmost row and the leftmost column
    of all the ranges, 0-based (capture ``binary_twins``).
    """
    count = f.u32() if count is None else count
    top = (0, 0)
    if count == _NONE:
        return "", top
    if 16 * count > len(f.data) - f.at:
        raise f.short()
    out: list[str] = []
    for _ in range(count):
        first, last, left, right = f.u32(), f.u32(), f.u32(), f.u32()
        top = (min(top[0], first), min(top[1], left)) if out else (first, left)
        if first > last or left > right:
            raise PackageError(f"{f.part}: a range that ends before it starts")
        start, end = _cell(first, left, f.part), _cell(last, right, f.part)
        out.append(start if start == end else f"{start}:{end}")
    return " ".join(out), top


class Lists:
    """The lists of a sheet part that the binary format has no record for."""

    def __init__(self) -> None:
        self._open = ""

    def enter(self, name: str) -> str:
        """What goes before an item of the list ``name``."""
        if self._open == name:
            return ""
        before, self._open = self.leave(), name
        return f"{before}<{name}>"

    def leave(self) -> str:
        """What goes before anything that is in none of them."""
        name, self._open = self._open, ""
        return f"</{name}>" if name else ""


def _tab(f: Fields) -> str:
    """A sheet tab's color; the automatic one is none."""
    found = read_color(f)
    return "" if found is None or found.kind == "auto" else found.xml("tabColor")


def _size(value: int, unit: int) -> str:
    """``value`` counted in ``unit``-ths, as Excel writes a size."""
    whole, rest = divmod(value, unit)
    return repr(value / unit) if rest else str(whole)


def _password(f: Fields, spins: int, names: tuple[str, str, str, str]) -> str:
    """A password's hash (``IsoPasswordData``), or nothing where there is none."""
    hashed, salt = f.take(f.u32()), f.take(f.u32())
    algorithm = f.text()
    if not hashed:
        return ""
    values = (algorithm, base64.b64encode(hashed).decode(), base64.b64encode(salt).decode(),
              str(spins))  # fmt: skip
    return "".join(f' {n}="{attribute(v)}"' for n, v in zip(names, values, strict=True))


_ISO = ("algorithmName", "hashValue", "saltValue", "spinCount")


def row_look(data: bytes, usual: int) -> str:
    """The attributes of a row (``BrtRowHdr``); ``usual`` is the sheet's default height.

    A height that nobody set is written where it is not the default, as Excel writes it.
    """
    style = int.from_bytes(data[4:8], "little")
    height = int.from_bytes(data[8:10], "little")
    edges, flags, phonetic = data[10], data[11], data[12]
    out = f' s="{style}" customFormat="1"' if flags & 0x40 else ""
    if flags & 0x20 or height != usual:
        out += f' ht="{_size(height, 20)}"'
    out += _on(flags, (4, "hidden"), (5, "customHeight"))
    if flags & 7:
        out += f' outlineLevel="{flags & 7}"'
    out += _on(flags, (3, "collapsed")) + _on(edges, (0, "thickTop"), (1, "thickBot"))
    # by the specification, not captured: a row that shows phonetic guides
    return out + _on(phonetic, (0, "ph"))


def book_view(data: bytes, part: str) -> str:
    """A window of the workbook (``BrtBookView``)."""
    f = Fields(data, part)
    x, y = f.i32(), f.i32()
    width, height, ratio, first, active, flags = (
        f.u32(), f.u32(), f.u32(), f.u32(), f.u32(), f.u8()
    )  # fmt: skip
    # by the specification, not captured: hidden and minimized windows
    out = "<workbookView"
    if flags & 3:
        out += f' visibility="{"veryHidden" if flags & 2 else "hidden"}"'
    out += _on(flags, (2, "minimized"))
    out += _off(flags, (3, "showHorizontalScroll"), (4, "showVerticalScroll"),
                (5, "showSheetTabs"))  # fmt: skip
    out += f' xWindow="{x}" yWindow="{y}" windowWidth="{width}" windowHeight="{height}"'
    if ratio != 600:
        out += f' tabRatio="{ratio}"'
    if first:
        out += f' firstSheet="{first}"'
    if active:
        out += f' activeTab="{active}"'
    return out + _off(flags, (6, "autoFilterDateGrouping")) + "/>"


def book_protection(kind: int, data: bytes, part: str) -> str:
    """The workbook's protection (``BrtBookProtection``, ``BrtBookProtectionIso``), if any."""
    f = Fields(data, part)
    if kind == 677:
        # by the specification, not captured: the protection of revisions
        spins = f.u32(), f.u32()
        flags = f.u16()
        out = ""
        for prefix, count in zip(("workbook", "revisions"), spins, strict=True):
            names = tuple(prefix + n[0].upper() + n[1:] for n in _ISO)
            out += _password(f, count, (names[0], names[1], names[2], names[3]))
    else:
        book, revisions, flags = f.u16(), f.u16(), f.u16()
        out = f' workbookPassword="{book:04X}"' if book else ""
        out += f' revisionsPassword="{revisions:04X}"' if revisions else ""
    out += _on(flags, (0, "lockStructure"), (1, "lockWindows"), (2, "lockRevision"))
    return f"<workbookProtection{out}/>" if out else ""


def file_sharing(kind: int, data: bytes, part: str) -> str:
    """How the file asks to be shared (``BrtFileSharing``, ``BrtFileSharingIso``)."""
    # by the specification, not captured: a password to change the file
    f = Fields(data, part)
    spins = f.u32() if kind == 676 else 0
    out = ' readOnlyRecommended="1"' if f.u16() else ""
    legacy = f.u16() if kind == 548 else 0
    name = f.text()
    out += f' userName="{attribute(name)}"' if name else ""
    out += f' reservationPassword="{legacy:04X}"' if legacy else ""
    if kind == 676:
        out += _password(f, spins, _ISO)
    return f"<fileSharing{out}/>" if out else ""


class Layout:
    """Converts a sheet's layout records, one at a time.

    :meth:`take` gives each record's XML. A list's records are taken between the two that open
    and close it; ``open`` is the element of the list that is open, ``""`` for none.
    """

    def __init__(self, part: str, out: NotRead, lists: Lists, chart: bool) -> None:
        self._part = part
        self._out = out
        self._chart = chart
        self.open = ""
        self._lists = lists
        self._protected = False  # the record before said it all, by its newer form
        self._range_said = False
        self.usual = -1  # the default row height, in twentieths of a point
        self._records: dict[int, Callable[[Fields], str]] = {
            147: self._properties, 651: self._chart_properties, 485: self._format,
            60: self._columns, 137: self._view, 141: self._chart_view, 151: self._pane,
            152: self._selection, 477: self._options, 476: self._margins, 478: self._setup,
            652: self._chart_setup, 479: self._header, 396: self._break, 535: self._protection,
            678: self._protection_iso, 669: self._chart_protection,
            679: self._chart_protection_iso, 536: self._range, 680: self._range_iso,
            663: self._recalculation, 537: self._phonetic, 607: self._watch, 649: self._ignored,
            550: self._linked("drawing"), 551: self._linked("legacyDrawing"),
            552: self._linked("legacyDrawingHF"), 562: self._linked("picture"),
            661: self._linked("tablePart"),
        }  # fmt: skip

    HEAD = frozenset({133, 134, 137, 138, 139, 140, 141, 142, 147, 151, 152, 390, 391, 60, 485,
                      651})  # fmt: skip
    """The records that come before the cells."""

    _LISTS: ClassVar[dict[int, tuple[str, int, str]]] = {
        133: ("sheetViews", 134, ""), 139: ("sheetViews", 140, ""), 390: ("cols", 391, ""),
        137: ("sheetView", 138, "sheetViews"), 141: ("sheetView", 142, "sheetViews"),
        392: ("rowBreaks", 393, ""), 394: ("colBreaks", 395, ""), 479: ("headerFooter", 480, ""),
        605: ("cellWatches", 606, ""), 648: ("ignoredErrors", 650, ""),
        660: ("tableParts", 662, ""),
    }  # fmt: skip
    """The records that open a list: its element, the record that closes it, the list it is in."""
    _ENDS: ClassVar[dict[int, tuple[str, str]]] = {
        end: (name, around) for name, end, around in _LISTS.values()
    }
    _INSIDE: ClassVar[dict[int, tuple[str, ...]]] = {
        60: ("cols",), 151: ("sheetView",), 152: ("sheetView",), 396: ("rowBreaks", "colBreaks"),
        607: ("cellWatches",), 649: ("ignoredErrors",), 661: ("tableParts",),
    }  # fmt: skip
    KINDS = frozenset(_LISTS) | frozenset(_ENDS) | frozenset(
        {60, 147, 151, 152, 396, 476, 477, 478, 485, 535, 536, 651, 652, 669, 678, 679, 680,
         663, 537, 607, 649, 550, 551, 552, 562, 661}
    )  # fmt: skip

    def take(self, kind: int, data: bytes) -> str:
        """The XML of a record of :attr:`KINDS`."""
        if kind in self._ENDS:
            name, around = self._ENDS[kind]
            if self.open != name:
                raise PackageError(f"{self._part}: a list ends that is not open ({name})")
            self.open = around
            return f"</{name}>"
        before = ""
        if kind not in (536, 680):
            before = self._lists.leave()
            self._range_said = False
        needed = self._INSIDE.get(kind, ("",))
        if kind in self._LISTS:
            name, _, around = self._LISTS[kind]
            needed = (around,)
        if self.open not in needed:
            raise PackageError(f"{self._part}: a record of type {kind} out of its place")
        read = self._records.get(kind)
        text = read(Fields(data, self._part)) if read is not None else ""
        if kind in self._LISTS:
            self.open = name
            text = text or f"<{name}>"
        if kind not in (678, 679):
            self._protected = False
        return before + text

    # The head ---------------------------------------------------------------------------------

    def _properties(self, f: Fields) -> str:
        flags = f.u16() | f.u8() << 16
        tab = _tab(f)
        row, column = f.u32(), f.u32()
        name = f.text()
        out = "<sheetPr" + _on(flags, (12, "syncHorizontal"), (13, "syncVertical"))
        if row != _NONE and column != _NONE:
            out += f' syncRef="{_cell(row, column, f.part)}"'
        # by the specification, not captured: sheet properties beyond the captured ones
        out += _on(flags, (14, "transitionEvaluation"), (15, "transitionEntry"))
        out += _off(flags, (3, "published"))
        out += f' codeName="{attribute(name)}"' if name else ""
        out += _on(flags, (16, "filterMode"))
        out += _off(flags, (17, "enableFormatConditionsCalculation")) + ">"
        out += tab
        outline = _on(flags, (5, "applyStyles"))
        outline += _off(flags, (6, "summaryBelow"), (7, "summaryRight"),
                        (10, "showOutlineSymbols"))  # fmt: skip
        out += f"<outlinePr{outline}/>" if outline else ""
        setup = _off(flags, (0, "autoPageBreaks")) + _on(flags, (8, "fitToPage"))
        return out + (f"<pageSetUpPr{setup}/>" if setup else "") + "</sheetPr>"

    def _chart_properties(self, f: Fields) -> str:
        flags = f.u16()
        tab = _tab(f)
        name = f.text()
        out = "<sheetPr" + _off(flags, (0, "published"))
        out += f' codeName="{attribute(name)}"' if name else ""
        return f"{out}>{tab}</sheetPr>"

    def _format(self, f: Fields) -> str:
        width, base, height, flags = f.u32(), f.u16(), f.u16(), f.u16()
        rows, columns = f.u8(), f.u8()
        self.usual = height
        out = "<sheetFormatPr"
        if base != 8:
            out += f' baseColWidth="{base}"'
        if width != _NONE:
            out += f' defaultColWidth="{_size(width, 256)}"'
        out += f' defaultRowHeight="{_size(height, 20)}"'
        out += _on(flags, (0, "customHeight"), (1, "zeroHeight"), (2, "thickTop"),
                   (3, "thickBottom"))  # fmt: skip
        out += f' outlineLevelRow="{rows}"' if rows else ""
        return out + (f' outlineLevelCol="{columns}"' if columns else "") + "/>"

    def _columns(self, f: Fields) -> str:
        first, last, width, style, flags = f.u32(), f.u32(), f.u32(), f.u32(), f.u16()
        if not first <= last <= _LAST_COLUMN:
            raise PackageError(f"{f.part}: columns off the sheet")
        out = f'<col min="{first + 1}" max="{last + 1}" width="{_size(width, 256)}"'
        out += f' style="{style}"' if style else ""
        out += _on(flags, (0, "hidden"), (2, "bestFit"), (1, "customWidth"), (3, "phonetic"))
        level = flags >> 8 & 7
        out += f' outlineLevel="{level}"' if level else ""
        return out + _on(flags, (12, "collapsed")) + "/>"

    def _view(self, f: Fields) -> str:
        flags, view, row, column = f.u16(), f.u32(), f.u32(), f.u32()
        grid = f.u8()
        f.skip(3)
        zoom, normal, breaks, layout, window = f.u16(), f.u16(), f.u16(), f.u16(), f.u32()
        out = "<sheetView" + _on(flags, (0, "windowProtection"), (1, "showFormulas"))
        out += _off(flags, (2, "showGridLines"), (3, "showRowColHeaders"), (4, "showZeros"))
        out += _on(flags, (5, "rightToLeft"), (6, "tabSelected"))
        out += _off(flags, (7, "showRuler"), (8, "showOutlineSymbols"), (9, "defaultGridColor"))
        out += ' showWhiteSpace="0"' if flags >> 10 & 1 else ""
        if view:
            out += f' view="{self._one(_VIEWS, view, "view")}"'
        if row or column:
            out += f' topLeftCell="{_cell(row, column, f.part)}"'
        out += f' colorId="{grid}"' if grid != 64 else ""
        for name, scale, usual in (
            ("zoomScale", zoom, 100), ("zoomScaleNormal", normal, 0),
            ("zoomScaleSheetLayoutView", breaks, 60), ("zoomScalePageLayoutView", layout, 100),
        ):  # fmt: skip
            out += f' {name}="{scale}"' if scale not in (0, usual) else ""
        return f'{out} workbookViewId="{window}">'

    def _chart_view(self, f: Fields) -> str:
        flags, zoom, window = f.u16(), f.u32(), f.u32()
        out = "<sheetView" + _on(flags, (0, "tabSelected"))
        out += f' zoomScale="{zoom}"' if zoom not in (0, 100) else ""
        return f'{out} workbookViewId="{window}">'

    def _one(self, names: tuple[str, ...], code: int, what: str) -> str:
        if code >= len(names):
            raise PackageError(f"{self._part}: {what} {code}, which there is not")
        return names[code]

    def _pane(self, f: Fields) -> str:
        across, down = f.f64(), f.f64()
        row, column, active, flags = f.u32(), f.u32(), f.u32(), f.u8()
        out = "<pane"
        for name, value in (("xSplit", across), ("ySplit", down)):
            out += f' {name}="{double(value, f.part)}"' if value else ""
        out += f' topLeftCell="{_cell(row, column, f.part)}"'
        out += f' activePane="{self._one(_PANES, active, "pane")}"'
        if flags & 3:
            # Excel sets both bits for panes frozen without a split (capture binary_twins), which
            # [MS-XLSB] 2.4.723 says no file does
            out += f' state="{"frozen" if flags & 2 else "frozenSplit"}"'
        return out + "/>"

    def _selection(self, f: Fields) -> str:
        pane, row, column, which = f.u32(), f.u32(), f.u32(), f.u32()
        out = f'<selection pane="{self._one(_PANES, pane, "pane")}"'
        out += f' activeCell="{_cell(row, column, f.part)}"' if row or column else ""
        out += f' activeCellId="{which}"' if which else ""
        selected, _ = cell_ranges(f)
        if (pane, row, column, which, selected) == (_TOP_LEFT, 0, 0, 0, "A1"):
            return ""  # the selection of a sheet nobody has selected anything on
        out += f' sqref="{selected}"' if selected != "A1" else ""
        return f"{out}/>"

    # Printing ---------------------------------------------------------------------------------

    def _options(self, f: Fields) -> str:
        names = ((0, "horizontalCentered"), (1, "verticalCentered"), (2, "headings"),
                 (3, "gridLines"))  # fmt: skip
        out = _on(f.u16(), *names)
        return f"<printOptions{out}/>" if out else ""

    def _margins(self, f: Fields) -> str:
        names = ("left", "right", "top", "bottom", "header", "footer")
        out = "".join(f' {name}="{double(f.f64(), f.part)}"' for name in names)
        return f"<pageMargins{out}/>"

    def _paper(self, sizes: tuple[tuple[str, int, int], ...], more: str, f: Fields) -> str:
        """A ``pageSetup``; ``sizes`` are its numbers, each with its default."""
        out = "".join(f' {name}="{value}"' for name, value, usual in sizes if value != usual)
        rid = f.text()
        more += f' r:id="{attribute(rid)}"' if rid else ""
        return f"<pageSetup{out}{more}/>"

    def _setup(self, f: Fields) -> str:
        paper, scale, across, down, copies = (f.u32() for _ in range(5))
        first, wide, tall, flags = f.i32(), f.u32(), f.u32(), f.u16()
        more = ' pageOrder="overThenDown"' if flags & 1 else ""
        if not flags >> 6 & 1:
            more += f' orientation="{"landscape" if flags & 2 else "portrait"}"'
        more += _on(flags, (3, "blackAndWhite"), (4, "draft"), (7, "useFirstPageNumber"))
        if flags >> 5 & 1:
            more += f' cellComments="{"atEnd" if flags >> 8 & 1 else "asDisplayed"}"'
        errors = flags >> 9 & 3
        more += f' errors="{_ERRORS[errors]}"' if errors else ""
        sizes = (("paperSize", paper, 1), ("scale", scale, 100), ("firstPageNumber", first, 1),
                 ("fitToWidth", wide, 1), ("fitToHeight", tall, 1), ("horizontalDpi", across, 600),
                 ("verticalDpi", down, 600), ("copies", copies, 1))  # fmt: skip
        return self._paper(sizes, more, f)

    def _chart_setup(self, f: Fields) -> str:
        paper, across, down, copies = (f.u32() for _ in range(4))
        first, flags = f.i16(), f.u16()
        more = ""
        if not flags >> 3 & 1:
            more = f' orientation="{"landscape" if flags & 1 else "portrait"}"'
        more += _on(flags, (2, "blackAndWhite"), (5, "draft"), (4, "useFirstPageNumber"))
        sizes = (("paperSize", paper, 1), ("firstPageNumber", first, 1),
                 ("horizontalDpi", across, 600), ("verticalDpi", down, 600),
                 ("copies", copies, 1))  # fmt: skip
        return self._paper(sizes, more, f)

    def _header(self, f: Fields) -> str:
        flags = f.u16()
        out = "<headerFooter" + _on(flags, (0, "differentOddEven"), (1, "differentFirst"))
        out += _off(flags, (2, "scaleWithDoc"), (3, "alignWithMargins")) + ">"
        for name in ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader",
                     "firstFooter"):  # fmt: skip
            text = f.text()
            out += f"<{name}{preserved(text)}>{escaped(text)}</{name}>" if text else ""
        return out

    def _break(self, f: Fields) -> str:
        # by the specification, not captured: page breaks a pivot table makes
        at, first, last, manual, pivot = (f.u32() for _ in range(5))
        out = f'<brk id="{at}"'
        out += f' min="{first}"' if first else ""
        out += f' max="{last}"' if last else ""
        return out + (' man="1"' if manual else "") + (' pt="1"' if pivot else "") + "/>"

    # What stands alone ------------------------------------------------------------------------

    def _linked(self, name: str) -> Callable[[Fields], str]:
        """An element that names a part."""
        return lambda f: f'<{name} r:id="{attribute(f.text())}"/>'

    def _recalculation(self, f: Fields) -> str:
        return '<sheetCalcPr fullCalcOnLoad="1"/>' if f.u8() & 1 else ""

    def _phonetic(self, f: Fields) -> str:
        font, kind, place = f.u16(), f.u32(), f.u32()
        out = f' fontId="{font}"'
        # by the specification, not captured: how a sheet shows phonetic guides
        kinds = ("halfwidthKatakana", "fullwidthKatakana", "Hiragana", "noConversion")
        places = ("noControl", "left", "center", "distributed")
        out += f' type="{self._one(kinds, kind, "alphabet")}"' if kind != 1 else ""
        out += f' alignment="{self._one(places, place, "place")}"' if place != 1 else ""
        return f"<phoneticPr{out}/>"

    def _watch(self, f: Fields) -> str:
        # by the specification, not captured: watched cells
        return f'<cellWatch r="{_cell(f.u32(), f.u32(), f.part)}"/>'

    def _ignored(self, f: Fields) -> str:
        flags = f.u32()
        where, _ = cell_ranges(f)
        names = ("evalError", "emptyCellReference", "numberStoredAsText", "formulaRange",
                 "formula", "twoDigitTextYear", "unlockedFormula", "listDataValidation",
                 "calculatedColumn")  # fmt: skip
        return f'<ignoredError sqref="{where}"{_on(flags, *enumerate(names))}/>'

    # Protection -------------------------------------------------------------------------------

    def _locks(self, f: Fields, names: tuple[str, ...], password: bool) -> tuple[bool, str]:
        """What a protected sheet forbids. After ``fLocked``, 1 in a sheet's record allows."""
        locked = bool(f.u32())
        said = locked or password
        out = ' sheet="1"' if locked and not self._chart else ""
        out += ' content="1"' if locked and self._chart else ""
        for name in names:
            forbidden = not f.u32() if not self._chart else bool(f.u32())
            if said and forbidden == (name in _FREE):
                out += f' {name}="{int(forbidden)}"'
        return locked, out

    def _guard(self, f: Fields, names: tuple[str, ...]) -> str:
        password = f.u16()
        if self._protected:
            return ""
        locked, flags = self._locks(f, names, bool(password))
        legacy = f' password="{password:04X}"' if password else ""
        return f"<sheetProtection{legacy}{flags}/>" if locked or legacy else ""

    def _guard_iso(self, f: Fields, names: tuple[str, ...]) -> str:
        spins = f.u32()
        _, flags = self._locks(f, names, True)
        self._protected = True
        out = _password(f, spins, _ISO) + flags
        return f"<sheetProtection{out}/>" if out else ""

    def _protection(self, f: Fields) -> str:
        return self._guard(f, _FLAGS)

    def _protection_iso(self, f: Fields) -> str:
        return self._guard_iso(f, _FLAGS)

    def _chart_protection(self, f: Fields) -> str:
        return self._guard(f, ("objects",))

    def _chart_protection_iso(self, f: Fields) -> str:
        return self._guard_iso(f, ("objects",))

    def _named_range(self, f: Fields) -> str:
        out = f' sqref="{cell_ranges(f)[0]}" name="{attribute(f.text())}"'
        # by the specification, not captured: who may change a protected range without its password
        if f.take(f.u32()):  # who may change the range without its password, in Windows's form
            self._out.add("protectedRanges/protectedRange/securityDescriptor")
        return out

    def _range(self, f: Fields) -> str:
        if self._range_said:
            self._range_said = False
            return ""
        password = f.u16()
        legacy = f' password="{password:04X}"' if password else ""
        return self._ranged(legacy + self._named_range(f))

    def _range_iso(self, f: Fields) -> str:
        spins = f.u32()
        where = self._named_range(f)
        self._range_said = True
        return self._ranged(_password(f, spins, _ISO) + where)

    def _ranged(self, attributes: str) -> str:
        return f"{self._lists.enter('protectedRanges')}<protectedRange{attributes}/>"
