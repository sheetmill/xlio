"""Frozen panes, written into a sheet's first view as View > Freeze Panes writes them.

From the sheet scrolled to A1 with the first cell below and right of the frozen part selected,
Excel writes (capture ``freeze_ui``): the view without its own ``topLeftCell``; a ``pane`` with
``xSplit`` (columns) and ``ySplit`` (rows) where not 0, ``topLeftCell`` that cell,
``activePane`` (``bottomRight``, or ``bottomLeft`` for rows alone, ``topRight`` for columns
alone) and ``state="frozen"``; then a selection per pane past the first, in the order
``topRight``, ``bottomLeft``, ``bottomRight``, each on its pane's first cell. Unfreezing removes
the pane and its selections but the active pane's, kept without its ``pane`` (Excel for Windows'
Unfreeze Panes, the same capture), unless it is A1. Any pane or split the view held is replaced,
as the arguments ask.
"""

from __future__ import annotations

import re

from xlio._clear import ref_of
from xlio._hooks import Hook, Insert, Stage

_P = rb"(?:[\w.-]+:)?"
_VIEW = re.compile(rb"<(" + _P + rb")sheetView\b([^>]*?)(/>|>(.*?)</\1sheetView>)", re.S)
_DROP = re.compile(
    rb"<(" + _P + rb")(?:pane|selection)\b[^>]*?(?:/>|>.*?</\1(?:pane|selection)>)", re.S
)


def _ref(row: int, column: int) -> str:
    return ref_of((row, column, row, column))


def _pane(p: str, rows: int, columns: int) -> str:
    if rows == columns == 0:
        return ""
    corner = _ref(rows + 1, columns + 1)
    split = (f' xSplit="{columns}"' if columns else "") + (f' ySplit="{rows}"' if rows else "")
    active = "bottomRight" if rows and columns else "bottomLeft" if rows else "topRight"
    out = (f'<{p}pane{split} topLeftCell="{corner}" activePane="{active}" '
           'state="frozen"/>')  # fmt: skip
    panes = []
    if columns:
        panes.append(("topRight", _ref(1, columns + 1)))
    if rows:
        panes.append(("bottomLeft", _ref(rows + 1, 1)))
    if rows and columns:
        panes.append(("bottomRight", corner))
    for name, cell in panes:
        out += f'<{p}selection pane="{name}" activeCell="{cell}" sqref="{cell}"/>'
    return out


def view(element: bytes, prefix: bytes, rows: int, columns: int) -> bytes | None:
    """A ``sheetViews`` element with its first view frozen (or unfrozen, at 0 and 0)."""
    m = _VIEW.search(element)
    if m is None:
        return None
    p = m[1].decode()
    attrs = re.sub(rb"""\s+topLeftCell=(?:"[^"]*"|'[^']*')""", b"", m[2]).rstrip()
    inner = m[4] or b""
    kept = b""
    if rows == columns == 0:
        active = re.search(rb'<(?:[\w.-]+:)?pane\b[^>]*?\bactivePane="(\w+)"', inner)
        name = active[1] if active else b"topLeft"
        for sel in re.finditer(rb"<(" + _P + rb")selection\b([^>]*?)/>", inner):
            pane = re.search(rb'\bpane="(\w+)"', sel[2])
            if (pane[1] if pane else b"topLeft") == name:
                own = re.sub(rb'\s+pane="\w+"', b"", sel[2])
                cell = re.search(rb'\bactiveCell="([^"]*)"', own)
                if cell is not None and cell[1] != b"A1":
                    kept = b"<" + sel[1] + b"selection" + own + b"/>"
    inner = _DROP.sub(b"", inner)
    body = _pane(p, rows, columns).encode() + kept + inner
    tag = (b"<" + m[1] + b"sheetView" + attrs + (b">" + body + b"</" + m[1] + b"sheetView>"
           if body else b"/>"))  # fmt: skip
    return element[: m.start()] + tag + element[m.end() :]


Selection = tuple[tuple[tuple[int, int, int, int], ...], tuple[int, int]]
"""The areas selected and the active cell."""


def _sqref(areas: tuple[tuple[int, int, int, int], ...]) -> str:
    return " ".join(ref_of(a) for a in areas)


def selected(element: bytes, chosen: Selection) -> bytes | None:
    """A ``sheetViews`` element with its first view's active pane selecting ``chosen``.

    Written as Excel writes a selection (capture ``views``, ``freeze_ui``): ``activeCell`` and
    ``sqref`` on the active pane's selection (``pane`` named where the view has panes), and
    ``activeCellId``, the area holding the active cell, where it is not the first (not
    captured); A1 alone on a view without panes leaves no selection.
    """
    m = _VIEW.search(element)
    if m is None:
        return None
    p = m[1].decode()
    inner = m[4] or b""
    areas, (row, column) = chosen
    active = re.search(rb'<(?:[\w.-]+:)?pane\b[^>]*?\bactivePane="(\w+)"', inner)
    pane = active[1].decode() if active else None
    k = next(i for i, a in enumerate(areas) if a[0] <= row <= a[2] and a[1] <= column <= a[3])
    attrs = (f' pane="{pane}"' if pane else "") + f' activeCell="{_ref(row, column)}"'
    attrs += (f' activeCellId="{k}"' if k else "") + f' sqref="{_sqref(areas)}"'
    tag = f"<{p}selection{attrs}/>".encode()
    if pane is None and areas == ((1, 1, 1, 1),):
        tag = b""  # Excel's default selection, left out
    found = None
    for sel in re.finditer(rb"<(" + _P + rb")selection\b([^>]*?)/>", inner):
        named = re.search(rb'\bpane="(\w+)"', sel[2])
        if (named[1].decode() if named else None) == pane:
            found = sel
    if found is not None:
        inner = inner[: found.start()] + tag + inner[found.end() :]
    else:
        last = list(re.finditer(rb"<(?:" + _P + rb")(?:pane|selection)\b[^>]*?/>", inner))
        at = last[-1].end() if last else 0
        inner = inner[:at] + tag + inner[at:]
    head = b"<" + m[1] + b"sheetView" + m[2]
    body = head + (b">" + inner + b"</" + m[1] + b"sheetView>" if inner else b"/>")
    return element[: m.start()] + body + element[m.end() :]


def stage(rows: int | None, columns: int | None, chosen: Selection | None = None) -> Stage:
    """The hook (and, for a sheet without views, the insert) for the first view.

    It freezes the view where ``rows`` and ``columns`` are given, and sets its selection where
    ``chosen`` is.
    """

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        out: bytes | None = element
        if rows is not None and columns is not None:
            out = view(element, prefix, rows, columns)
        if out is not None and chosen is not None:
            out = selected(out, chosen)
        return out

    def made(prefix: bytes) -> bytes:
        p = prefix.decode()
        body = _pane(p, rows or 0, columns or 0)
        inner = f">{body}</{p}sheetView>" if body else "/>"
        views = f'<{p}sheetViews><{p}sheetView workbookViewId="0"{inner}</{p}sheetViews>'
        if chosen is not None:
            return selected(views.encode(), chosen) or views.encode()
        return views.encode()

    hooks: dict[str, Hook] = {"sheetViews": hook}
    inserts: dict[str, Insert] = {"sheetViews": (("sheetFormatPr", "cols", "sheetData"), made)}
    return hooks, inserts
