"""The calculation chain after the writer's edits, as Excel's save leaves it (private).

What Excel's save does to ``calcChain.xml`` (``tests/captures/windows/calc_chain.tsv``): the entry
of a cell that no longer holds a formula goes, every other entry stays as written, and when no
entry is left the part goes with its relationship and content type. An entry that goes passes
its ``l`` (a new dependency level) to the next entry, as Excel's does; and its ``i`` (the sheet)
when the next entry does not state its own, since an entry without one is on the sheet before it.
A formula rewritten as another formula keeps its entry where it was: Excel moves it to the front
when it recalculates, which this writer does not (``QUIRKS.md``, "A formula rewritten as another
formula keeps its place in the calculation chain").
"""

from __future__ import annotations

import re
from collections.abc import Collection, Mapping

__all__ = ["prune", "sheet_ids"]

_ENTRY = re.compile(rb"<(?:[\w.-]+:)?c\b[^>]*?/>")
_ATTR = re.compile(rb"""\s+([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')""")
_SHEET = re.compile(rb"<(?:[\w.-]+:)?sheet\b[^>]*>")
# CT_CalcCell's attributes in the schema's order (ECMA-376 Part 1, 18.6.1).
_ORDER = (b"r", b"ref", b"i", b"s", b"l", b"t", b"a")


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def sheet_ids(workbook: bytes, rels: Mapping[str, str]) -> dict[str, bytes]:
    """Each sheet's part to its ``sheetId``; ``rels`` maps relationship ids to parts."""
    out: dict[str, bytes] = {}
    for m in _SHEET.finditer(workbook):
        attrs = {k: v[1:-1] for k, v in _ATTR.findall(m[0])}
        rid = next((v for k, v in attrs.items() if k.endswith(b":id")), None)
        sheet_id = attrs.get(b"sheetId")
        if rid is not None and sheet_id is not None and rid.decode() in rels:
            out[rels[rid.decode()]] = sheet_id
    return out


def _with(element: bytes, extra: Mapping[bytes, bytes]) -> bytes:
    """``element`` with ``extra`` attributes, every attribute in the schema's order."""
    head = re.match(rb"<([\w.:-]+)", element)
    assert head is not None
    attrs = dict(_ATTR.findall(element))
    attrs.update({k: b'"' + v + b'"' for k, v in extra.items()})
    keys = [k for k in _ORDER if k in attrs] + [k for k in attrs if k not in _ORDER]
    return b"<" + head[1] + b"".join(b" " + k + b"=" + attrs[k] for k in keys) + b"/>"


def prune(data: bytes, gone: Mapping[bytes, Collection[tuple[int, int]]]) -> bytes | None:
    """The chain without the entries of the cells in ``gone`` (``sheetId`` to (row, column)).

    Returns ``None`` when no entry is left, so that the part goes.
    """
    refs = {
        (sheet, f"{_letters(c)}{r}".encode()) for sheet, cells in gone.items() for r, c in cells
    }
    out, last, sheet, kept = [], 0, b"", 0
    carry: dict[bytes, bytes] = {}
    for m in _ENTRY.finditer(data):
        attrs = {k: v[1:-1] for k, v in _ATTR.findall(m[0])}
        sheet = attrs.get(b"i", sheet)
        out.append(data[last : m.start()])
        last = m.end()
        if (sheet, attrs.get(b"r", b"").upper()) in refs:
            if b"i" in attrs:
                carry.setdefault(b"i", attrs[b"i"])
            if attrs.get(b"l") in (b"1", b"true"):
                carry[b"l"] = b"1"
            continue
        extra = {k: v for k, v in carry.items() if k not in attrs}
        out.append(_with(m[0], extra) if extra else m[0])
        carry = {}
        kept += 1
    if kept == 0:
        return None
    out.append(data[last:])
    return b"".join(out)
