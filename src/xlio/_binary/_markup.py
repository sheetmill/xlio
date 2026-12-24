"""The XML an xlsx part holds, from what the binary formats' records say."""

from __future__ import annotations

import re
from dataclasses import dataclass

from xlio import ns
from xlio._types import NOT_READ

__all__ = [
    "HEAD",
    "NAMESPACES",
    "CellFormat",
    "Color",
    "Font",
    "NotRead",
    "attribute",
    "escaped",
    "preserved",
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
    """A color: ``kind`` is the attribute that names it (``rgb``, ``theme``, ``indexed``)."""

    kind: str
    value: str
    tint: float = 0.0

    def xml(self) -> str:
        """The ``color`` element."""
        tint = f' tint="{self.tint!r}"' if self.tint else ""
        return f'<color {self.kind}="{self.value}"{tint}/>'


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
    """A cell format (``xf``): the number format and the font, and what goes with them.

    ``applied`` holds the attributes that say which parts of the format apply, in the file's order.
    ``parent`` is the format of the cell's style, ``None`` for a style's own format.
    """

    number_format: int
    font: int
    parent: int | None
    applied: tuple[tuple[str, bool], ...] = ()
    quote_prefix: bool = False
    pivot_button: bool = False

    def xml(self) -> str:
        """The ``xf`` element."""
        parent = "" if self.parent is None else f' xfId="{self.parent}"'
        flags = "".join(f' {name}="{int(on)}"' for name, on in self.applied)
        quote = ' quotePrefix="1"' if self.quote_prefix else ""
        button = ' pivotButton="1"' if self.pivot_button else ""
        return (
            f'<xf numFmtId="{self.number_format}" fontId="{self.font}" fillId="0" borderId="0"'
            f"{parent}{quote}{button}{flags}/>"
        )


class NotRead:
    """What a part holds that is not converted, by the path an xlsx file would have it at.

    Written into the part as elements of xlio's own namespace, which the reader lists as
    :class:`~xlio._types.Unparsed` under that path: nothing goes missing unsaid.
    """

    def __init__(self, root: str) -> None:
        self.root = root
        self.found: dict[str, int] = {}

    def add(self, path: str, count: int = 1) -> None:
        """``path`` below the part's root: ``conditionalFormatting``, ``sheetData/row``."""
        self.found[path] = self.found.get(path, 0) + count

    def xml(self) -> str:
        """The elements."""
        return "".join(
            f'<n:{path.rpartition("/")[2]} xmlns:n="{NOT_READ}" path="{self.root}/{path}" '
            f'count="{count}"/>'
            for path, count in self.found.items()
        )
