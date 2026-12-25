"""The XML an xlsx part holds, from what the binary formats' records say."""

from __future__ import annotations

import re
from dataclasses import dataclass

from xlio import ns
from xlio._binary._tokens import letters
from xlio._package import PackageError
from xlio._types import NOT_READ

__all__ = [
    "HEAD",
    "NAMESPACES",
    "CellFormat",
    "Color",
    "Font",
    "NotRead",
    "alignment_xml",
    "attribute",
    "border_xml",
    "escaped",
    "gradient_xml",
    "pattern_xml",
    "preserved",
    "protection_xml",
]

HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NAMESPACES = f'xmlns="{ns.MAIN}" xmlns:r="{ns.RELATIONSHIPS}"'

# what XML cannot hold, a surrogate without its other half (a pair is one character in a str), and
# an underscore that would read as such an escape
_HIDDEN = re.compile("_x[0-9A-Fa-f]{4}_|[\x00-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]")
_SPECIAL = re.compile('[&<>"]')
_ENTITY = {"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;"}


def _hidden(match: re.Match[str]) -> str:
    found = match[0]
    return f"_x{ord(found):04X}_" if len(found) == 1 else "_x005F_" + found[1:]


def escaped(text: str) -> str:
    """Text for an element, in OOXML's ``_xHHHH_`` form where XML cannot hold it.

    A carriage return is written so too: XML would read it as a line feed.
    """
    if _HIDDEN.search(text) is not None:
        text = _HIDDEN.sub(_hidden, text)
    if _SPECIAL.search(text) is not None:
        text = _SPECIAL.sub(lambda m: _ENTITY[m[0]], text)
    return text


def attribute(text: str) -> str:
    """Text for an attribute, where a tab and a line feed would turn into spaces."""
    return escaped(text).replace("\t", "&#9;").replace("\n", "&#10;")


def preserved(text: str) -> str:
    """The attribute that keeps the spaces around a text, for a text that has any."""
    return ' xml:space="preserve"' if text != text.strip(" \t\n\r") else ""


@dataclass(frozen=True, slots=True)
class Color:
    """A color, named by an attribute: ``kind`` is ``rgb``, ``theme``, ``indexed`` or ``auto``."""

    kind: str
    value: str
    tint: float = 0.0

    def xml(self, name: str = "color") -> str:
        """The element, ``color`` or another by ``name``."""
        tint = f' tint="{self.tint!r}"' if self.tint else ""
        return f'<{name} {self.kind}="{self.value}"{tint}/>'


_UNDERLINES = {1: "single", 2: "double", 0x21: "singleAccounting", 0x22: "doubleAccounting"}
_ALIGNED = {1: "superscript", 2: "subscript"}
_SCHEMES = {1: "major", 2: "minor"}


@dataclass(frozen=True, slots=True)
class Font:
    """A font. ``underline``, ``raised`` and ``scheme`` are the formats' codes, 0 for none."""

    name: str
    size: float
    bold: bool = False
    italic: bool = False
    strike: bool = False
    outline: bool = False
    shadow: bool = False
    # by the specification, not captured: fonts condensed, extended or of a character set
    condense: bool = False
    extend: bool = False
    underline: int = 0
    raised: int = 0
    family: int = 0
    charset: int = 0
    scheme: int = 0
    color: Color | None = None

    def xml(self, name: str = "name") -> str:
        """The font's elements; ``name`` is ``rFont`` in a string's run."""
        out = [
            f"<{tag}/>"
            for tag, on in (
                ("b", self.bold), ("i", self.italic), ("strike", self.strike),
                ("condense", self.condense), ("extend", self.extend),
                ("outline", self.outline), ("shadow", self.shadow),
            )
            if on
        ]  # fmt: skip
        if self.underline in _UNDERLINES:
            out.append(f'<u val="{_UNDERLINES[self.underline]}"/>')
        if self.raised in _ALIGNED:
            out.append(f'<vertAlign val="{_ALIGNED[self.raised]}"/>')
        out.append(f'<sz val="{self.size:g}"/>')
        if self.color is not None:
            out.append(self.color.xml())
        out.append(f'<{name} val="{attribute(self.name)}"/>')
        if self.family:
            out.append(f'<family val="{self.family}"/>')
        if self.charset:
            out.append(f'<charset val="{self.charset}"/>')
        if self.scheme in _SCHEMES:
            out.append(f'<scheme val="{_SCHEMES[self.scheme]}"/>')
        return "".join(out)


@dataclass(frozen=True, slots=True)
class CellFormat:
    """A cell format (``xf``): the number format, the font, the fill and the border by number.

    ``applied`` holds the attributes that say which parts of the format apply, in the file's order.
    ``parent`` is the format of the cell's style, ``None`` for a style's own format.
    """

    number_format: int
    font: int
    parent: int | None
    applied: tuple[tuple[str, bool], ...] = ()
    quote_prefix: bool = False
    pivot_button: bool = False
    fill: int = 0
    border: int = 0
    inner: str = ""
    """The elements inside: an alignment, a protection."""

    def xml(self) -> str:
        """The ``xf`` element."""
        parent = "" if self.parent is None else f' xfId="{self.parent}"'
        flags = "".join(f' {name}="{int(on)}"' for name, on in self.applied)
        quote = ' quotePrefix="1"' if self.quote_prefix else ""
        button = ' pivotButton="1"' if self.pivot_button else ""
        end = f">{self.inner}</xf>" if self.inner else "/>"
        return (
            f'<xf numFmtId="{self.number_format}" fontId="{self.font}" fillId="{self.fill}" '
            f'borderId="{self.border}"{parent}{quote}{button}{flags}{end}'
        )


_PATTERNS = (
    "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical",
    "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical",
    "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625",
)  # fmt: skip
_LINES = (
    "none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed",
    "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot",
)  # fmt: skip
_SIDES = ("left", "right", "top", "bottom", "diagonal", "vertical", "horizontal")
_HORIZONTAL = ("general", "left", "center", "right", "fill", "justify", "centerContinuous",
               "distributed")  # fmt: skip
_VERTICAL = ("top", "center", "bottom", "justify", "distributed")
_PLACES = ("horizontal", "vertical", "textRotation", "wrapText", "indent", "relativeIndent",
           "justifyLastLine", "shrinkToFit", "readingOrder")  # fmt: skip


def _named(names: tuple[str, ...], code: int, what: str, part: str) -> str:
    if not 0 <= code < len(names):
        raise PackageError(f"{part}: {what} {code}, which there is not")
    return names[code]


def pattern_xml(pattern: int | None, front: Color | None, back: Color | None, part: str) -> str:
    """A pattern fill: its pattern's number (``None`` for none given) and its colors."""
    kind = "" if pattern is None else f' patternType="{_named(_PATTERNS, pattern, "fill", part)}"'
    inner = "" if front is None else front.xml("fgColor")
    inner += "" if back is None else back.xml("bgColor")
    return f"<patternFill{kind}>{inner}</patternFill>" if inner else f"<patternFill{kind}/>"


def gradient_xml(
    path: bool,
    angle: float,
    box: tuple[float, float, float, float],
    stops: list[tuple[float, Color | None]],
) -> str:
    """A gradient fill: along an angle, or (``path``) out of a box (left, right, top, bottom)."""
    out = ' type="path"' if path else ""
    if angle:
        out += f' degree="{angle!r}"'
    for name, value in zip(("left", "right", "top", "bottom"), box, strict=True):
        if value:
            out += f' {name}="{value!r}"'
    inner = "".join(
        f'<stop position="{at!r}">{"<color/>" if color is None else color.xml()}</stop>'
        for at, color in stops
    )
    return f"<gradientFill{out}>{inner}</gradientFill>"


def border_xml(
    sides: dict[str, tuple[int, Color | None]], *, up: bool, down: bool, part: str
) -> str:
    """A border: each side it has, its line's number and its color."""
    out = "<border" + (' diagonalUp="1"' if up else "") + (' diagonalDown="1"' if down else "")
    out += ">"
    for name in _SIDES:
        if name not in sides:
            continue
        line, color = sides[name]
        style = _named(_LINES, line, "line", part)
        if not line:
            out += f"<{name}/>"
        else:
            out += f'<{name} style="{style}">{"" if color is None else color.xml()}</{name}>'
    return out + "</border>"


def alignment_xml(place: dict[str, int], part: str) -> str:
    """An alignment, from the parts of it that are set."""
    out = "<alignment"
    for name in _PLACES:
        if name in place:
            value: int | str = place[name]
            if name == "horizontal":
                value = _named(_HORIZONTAL, place[name], "alignment", part)
            elif name == "vertical":
                value = _named(_VERTICAL, place[name], "alignment", part)
            out += f' {name}="{value}"'
    return out + "/>"


def protection_xml(locked: int | None, hidden: int | None) -> str:
    """A protection, or nothing where neither part of it is set."""
    if locked is None and hidden is None:
        return ""
    out = "" if locked is None else f' locked="{int(bool(locked))}"'
    out += "" if hidden is None else f' hidden="{int(bool(hidden))}"'
    return f"<protection{out}/>"


class NotRead:
    """What a part holds that is not converted, by the path an xlsx file would have it at.

    Written into the part as elements of xlio's own namespace, which the reader lists as
    :class:`~xlio._types.Unparsed` under that path: nothing goes missing unsaid.
    """

    MOST_RANGES = 10_000
    """The most ranges of cells listed at one path; what is past them is only counted."""

    def __init__(self, root: str) -> None:
        self.root = root
        self.found: dict[str, int] = {}
        self._extensions: dict[tuple[str, int, str | None], int] = {}
        self._cells: dict[str, list[list[int]]] = {}  # runs down a column: it, first, last row
        self._last: dict[tuple[str, int], list[int]] = {}  # a column's last run
        self._ranges: dict[str, dict[str, None]] = {}

    def add(self, path: str, count: int = 1) -> None:
        """``path`` below the part's root: ``conditionalFormatting``, ``sheetData/row``."""
        self.found[path] = self.found.get(path, 0) + count

    def add_extension(self, path: str, record: int, uri: str | None) -> None:
        """An extension, by the type of its first record and its URI in an xlsx file, if known."""
        key = path, record, uri
        self._extensions[key] = self._extensions.get(key, 0) + 1

    def add_cell(self, path: str, row: int, column: int) -> None:
        """What a cell holds, 0-based; the cells of a column come from the top down."""
        self.add(path)
        run = self._last.get((path, column))
        if run is not None and run[2] == row - 1:
            run[2] = row
            return
        runs = self._cells.setdefault(path, [])
        if len(runs) < self.MOST_RANGES:
            runs.append([column, row, row])
            self._last[path, column] = runs[-1]

    def add_ranges(self, path: str, ranges: str) -> None:
        """What a rule for ``ranges`` holds."""
        self.add(path)
        held = self._ranges.setdefault(path, {})
        if len(held) < self.MOST_RANGES:
            held.update(dict.fromkeys(ranges.split()[: self.MOST_RANGES - len(held)]))

    def include(self, other: NotRead) -> None:
        """List what ``other``, of the same root, lists."""
        for path, count in other.found.items():
            self.add(path, count)
        for key, count in other._extensions.items():
            self._extensions[key] = self._extensions.get(key, 0) + count

    def _where(self, path: str) -> str:
        out = [
            f"{letters(column)}{first + 1}"
            + (f":{letters(column)}{last + 1}" if last > first else "")
            for column, first, last in self._cells.get(path, ())
        ]
        out += self._ranges.get(path, ())
        return f' sqref="{" ".join(out)}"' if out else ""

    def xml(self) -> str:
        """The elements."""
        out = [(path, count, self._where(path)) for path, count in self.found.items()]
        for (path, record, uri), count in self._extensions.items():
            known = "" if uri is None else f' uri="{uri}"'
            out.append((path, count, f'{known} record="{record}"'))
        return "".join(
            f'<n:{path.rpartition("/")[2]} xmlns:n="{NOT_READ}" path="{self.root}/{path}" '
            f'count="{count}"{more}/>'
            for path, count, more in out
        )
