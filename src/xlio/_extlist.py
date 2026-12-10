"""A worksheet's ``extLst``: an entry added in its place, or one grown in place.

Entries are placed in the order [MS-XLSX] gives a worksheet's extensions: conditional formats
(:data:`xlio.ns.EXT_CONDITIONAL_FORMATTINGS`), then data validation, sparklines, slicers and
timelines; an entry under any other URI keeps its place, and a new entry goes before the first
entry that comes after it in that order, or at the end.
"""

from __future__ import annotations

import re

from xlio import ns

__all__ = ["ORDER", "add_entry", "entry_span"]

ORDER = (
    ns.EXT_CONDITIONAL_FORMATTINGS,
    "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}",  # data validation
    "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}",  # sparklines
    "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}",  # slicers
    "{7E03D99C-DC04-49d9-9315-930204A7B6E9}",  # timelines
)
_ENTRY = re.compile(rb'<((?:[\w.-]+:)?)ext\b[^>]*?\buri="([^"]*)"[^>]*?(/>|>)')


def entry_span(element: bytes, uri: str) -> tuple[int, int] | None:
    """Where the entry under ``uri`` (compared exactly) starts and ends in ``element``."""
    for m in _ENTRY.finditer(element):
        if m[2].decode() != uri:
            continue
        if m[3] == b"/>":
            return m.start(), m.end()
        close = element.find(b"</" + m[1] + b"ext>", m.end())
        if close < 0:
            return None
        return m.start(), close + len(m[1]) + 6
    return None


def add_entry(element: bytes, prefix: bytes, uri: str, entry: bytes) -> bytes:
    """``element`` (an ``extLst``, or ``b""`` for none) with ``entry`` added in its place."""
    rank = ORDER.index(uri)
    if not element or re.fullmatch(rb"<[^>]*/>\s*", element):
        return b"<" + prefix + b"extLst>" + entry + b"</" + prefix + b"extLst>"
    for m in _ENTRY.finditer(element):
        other = m[2].decode()
        if other in ORDER and ORDER.index(other) > rank:
            return element[: m.start()] + entry + element[m.start() :]
    close = element.rindex(b"</")
    return element[:close] + entry + element[close:]
