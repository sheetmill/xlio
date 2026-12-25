"""A worksheet's ``<dimension>`` after the writer's edits, as Excel writes it (private).

What Excel's save writes (``tests/captures/windows/sheet_extent.tsv``): the smallest range holding
every cell the sheet keeps, a cell with only a format included, and a row with only a height of
its own (its columns those of the cells); ``A1`` for a sheet with none. xlio counts a row with
any attribute of its own as it counts one with a height. Cells and rows the edits add widen the
range the part states; an edit that may take a cell or a row away (a cell emptied, a row's
attribute removed) needs the part read once more, since only the part says what else is left.
"""

from __future__ import annotations

import re
import xml.parsers.expat
from collections.abc import Callable, Mapping, Sequence
from contextlib import AbstractContextManager, nullcontext
from typing import TYPE_CHECKING, BinaryIO

from xlio._cells import SheetData, _column

if TYPE_CHECKING:
    from xlio._write import Cell, Fill

Span = tuple[int, int] | None
"""The first and last row (or column), or ``None`` for none."""

_HEAD = 1 << 16
_DIMENSION = re.compile(rb"""<(?:[\w.-]+:)?dimension\b[^>]*?\bref\s*=\s*["']([^"']*)["']""")
_REF = re.compile(r"([A-Z]{1,3}[0-9]{1,7})(?::([A-Z]{1,3}[0-9]{1,7}))?")


def _widen(span: Span, lo: int, hi: int) -> Span:
    return (lo, hi) if span is None else (min(span[0], lo), max(span[1], hi))


def _join(a: Span, b: Span) -> Span:
    return a if b is None else _widen(a, *b)


def row_counts(attrs: Mapping[str, str]) -> bool:
    """Whether a row without cells is kept for its attributes.

    ``spans`` and the font's descent are written on every row, so they do not count.
    """
    return any(k not in ("r", "spans") and not k.endswith("dyDescent") for k in attrs)


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def ref_text(rows: Span, cols: Span) -> str:
    """The ``ref`` of a range (``A1`` for none)."""
    if rows is None:
        return "A1"
    c1, c2 = cols if cols is not None else (1, 1)
    first, last = f"{_letters(c1)}{rows[0]}", f"{_letters(c2)}{rows[1]}"
    return first if first == last else f"{first}:{last}"


def _parse(ref: str) -> tuple[Span, Span] | None:
    m = _REF.fullmatch(ref.strip().upper())
    if m is None:
        return None
    r1, c1 = _column(m[1])
    r2, c2 = _column(m[2] or m[1])
    return (min(r1, r2), max(r1, r2)), (min(c1, c2), max(c1, c2))


class Extent:
    """What the edits do to a sheet's range.

    What they add for certain, and whether they may take anything away.
    """

    def __init__(
        self,
        edits: Mapping[tuple[int, int], Cell],
        fills: Sequence[Fill],
        rows: Mapping[int, Mapping[str, str | None]],
    ) -> None:
        from xlio._write import Blank, Edit, Restyle

        self.edits = edits
        self.rows = rows
        self.add_rows: Span = None
        self.add_cols: Span = None
        self.removes = False
        added: set[int] = set()  # rows given a cell or an attribute of their own
        for (r, c), e in edits.items():
            if isinstance(e, Edit):
                kept = e.formula is not None or e.value is not None or bool(e.style)
            elif isinstance(e, (Blank, Restyle)):
                kept = bool(e.style)
            if kept:
                added.add(r)
                self.add_rows, self.add_cols = (
                    _widen(self.add_rows, r, r),
                    _widen(self.add_cols, c, c),
                )
            elif not isinstance(e, Restyle):
                self.removes = True
        for f in fills:
            self.add_rows = _widen(self.add_rows, f.r1, f.r2)
            added.update(range(f.r1, f.r2 + 1))
            self.add_cols = _widen(self.add_cols, f.c1, f.c2)
        for r, attrs in rows.items():
            if row_counts({k: v for k, v in attrs.items() if v is not None}):
                added.add(r)
                self.add_rows = _widen(self.add_rows, r, r)
            if any(v is None for v in attrs.values()):
                self.removes = True
        self._added = added
        self.emptied: set[int] = set()
        """Rows the edits leave with no cell and no attribute of their own: Excel drops them."""
        self.scanned: tuple[Span, Span] | None = None
        self.stated: tuple[Span, Span] | None = None

    def prepare(
        self, source: BinaryIO, reopen: Callable[[], AbstractContextManager[BinaryIO]] | None
    ) -> None:
        """Read what the part needs read before it is written.

        ``source`` is read and put back where it was if it can seek; else ``reopen`` gives the
        part again (without it, a range an edit may narrow is left as it is).
        """
        if source.seekable():
            at = source.tell()
            try:
                self._prepare(source, lambda: nullcontext(source), at)
            finally:
                source.seek(at)
        elif reopen is not None:
            with reopen() as head:
                self._prepare(head, reopen, None)

    def _prepare(
        self,
        head: BinaryIO,
        reopen: Callable[[], AbstractContextManager[BinaryIO]],
        at: int | None,
    ) -> None:
        m = _DIMENSION.search(head.read(_HEAD))
        if m is None:
            return
        self.stated = _parse(m[1].decode("ascii", "replace"))
        # "A1" is also an empty sheet's range: only the part says which
        if self.removes or self.stated is None or self.stated == ((1, 1), (1, 1)):
            if at is not None:
                head.seek(at)
                self.scanned = self._scan(head)
            else:
                with reopen() as whole:
                    self.scanned = self._scan(whole)

    def ref(self, stated: str) -> str | None:
        """The new ``ref`` for a dimension stating ``stated``, or ``None`` to leave it."""
        if self.scanned is not None:
            rows, cols = self.scanned
        elif self.removes:
            return None  # what is left is not known
        else:
            parsed = _parse(stated)
            if parsed is None:
                return None
            rows, cols = parsed
        rows, cols = _join(rows, self.add_rows), _join(cols, self.add_cols)
        new = ref_text(rows, cols)
        return None if new == stated else new

    def _scan(self, source: BinaryIO) -> tuple[Span, Span] | None:
        """The range of what the part keeps after the edits, before the cells they add."""
        from xlio._write import Blank, Edit

        rows: Span = None
        cols: Span = None
        row = col = 0
        has_cells = removed = False
        emptied: set[int] = set()
        row_attrs: dict[str, str] = {}

        def start(qname: str, attrs: dict[str, str]) -> None:
            nonlocal cols, row, col, has_cells, removed, row_attrs
            n = qname.rpartition(":")[2]
            if n == "row":
                r = attrs.get("r")
                row = int(r) if r and r.isdigit() else row + 1
                col, has_cells, removed = 0, False, False
                row_attrs = dict(attrs)
                for k, v in self.rows.get(row, {}).items():
                    if v is None:
                        row_attrs.pop(k, None)
                    else:
                        row_attrs[k] = v
            elif n == "c":
                ref = attrs.get("r")
                col = _column(ref)[1] if ref else col + 1
                e = self.edits.get((row, col))
                if (isinstance(e, Blank) and not e.style) or (
                    isinstance(e, Edit)
                    and e.formula is None
                    and e.value is None
                    and (e.style == 0 or (e.style is None and attrs.get("s", "0") == "0"))
                ):
                    removed = True
                    return
                has_cells = True
                cols = _widen(cols, col, col)
            elif n == "extLst":
                has_cells = True  # the row holds something: it is not dropped
                data.skip()

        def end(qname: str) -> None:
            nonlocal rows
            n = qname.rpartition(":")[2]
            if n == "sheetData":
                data.leave()
            if n != "row":
                return
            if has_cells or row_counts(row_attrs):
                rows = _widen(rows, row, row)
            elif (removed or row in self.rows) and row not in self._added:
                emptied.add(row)  # its cells taken, or its attributes cleared, by the edit

        p = xml.parsers.expat.ParserCreate()
        data = SheetData(p, start, end)
        try:
            while chunk := source.read(_HEAD):
                p.Parse(chunk, False)
            p.Parse(b"", True)
        except (xml.parsers.expat.ExpatError, ValueError):
            return None  # the writer's own pass reports it
        self.emptied = emptied
        return rows, cols
