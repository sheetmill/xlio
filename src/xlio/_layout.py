"""Row and column formats, widths, heights, hiding and merges, written as Excel writes them.

Behind ``xlio.edit``'s ``Sheet.set_columns``, ``set_rows``, ``merge`` and ``unmerge``
(:func:`plan`). What Excel writes when it applies these, then saves (capture ``layout_apply``,
Excel for Mac, and its Windows twin; capture ``col_spans``, both platforms):

- A column format is a ``<col>`` with ``style``; a column without one gets the sheet's default
  width (``defaultColWidth``) written as its width, without ``customWidth``. Every cell the
  column holds takes the format, each from its own; a column's empty cells get none.
- A row format is ``s`` with ``customFormat="1"`` on the ``<row>``; a row the sheet lacks is
  added, empty. Every cell the row holds takes the format, each from its own.
- A width is the stored width (characters plus the font's padding: the caller converts it), with
  ``customWidth="1"``; columns given as one range share one ``<col>``. A width of 0 or a hidden
  column is ``width="0" hidden="1" customWidth="1"``.
- A height is ``ht`` with ``customHeight="1"``; a height of 0 or a hidden row is ``hidden="1"``,
  with no ``ht``. A height Excel fits to the row's contents is ``ht`` without ``customHeight``:
  the caller computes it (``RowChange(height=..., custom_height=False)``).
- A merge is a ``<mergeCell>`` in ``<mergeCells>``; the top-left cell keeps its content, the
  others are emptied, and every cell of the range takes a new cell format identical to the
  top-left cell's, appended even though the list holds it. Undoing a merge removes its
  ``<mergeCell>`` (and ``<mergeCells>`` when it empties), gives the top-left cell the first
  cell format identical to its own, and removes the other cells, empty and in a format
  identical to the default one.

- A change to part of a ``<col>`` splits it; columns left alike in all but their numbers share
  one again, a changed one with an unchanged neighbor included. A hidden column keeps a width
  of its own; a fitted width carries ``bestFit``.

Not captured, and done here the conservative way: a merge over cells the sheet lacks adds them,
styled; a covered cell with content or a
format of its own is kept when a merge is undone; a cell at a formatted row and a formatted
column is not added. Excel drops a cell format no cell uses any more at its save (and the
duplicate of an undone merge); this writer keeps them, as ``_restyle`` does.
"""

from __future__ import annotations

import os
import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field, replace

import xlio
from xlio._book import Book
from xlio._package import ReadLimits
from xlio._restyle import StyleChange, StylesEdit, _number
from xlio._write import Blank, Cell, Layout, Restyle, write

__all__ = ["ColumnChange", "RowChange", "SheetChange", "SheetFormat", "plan", "relayout"]

# A column's attributes in the schema's order (ECMA-376 Part 1, 18.3.1.13), as Excel writes them.
_COL_ORDER = ("min", "max", "width", "style", "hidden", "bestFit", "customWidth", "phonetic",
              "outlineLevel", "collapsed")  # fmt: skip
_COL = re.compile(rb"<(?:[\w.-]+:)?col\b[^>]*?(?:/>|>.*?</(?:[\w.-]+:)?col>)", re.S)
_ATTR = re.compile(rb"""([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""")
_REF = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d{1,7})")


@dataclass(frozen=True, kw_only=True)
class ColumnChange:
    """A change to columns; ``None`` leaves that part of each column as it is.

    A change to columns inside a ``<col>`` that covers more splits it, and columns left alike in
    all but their numbers share one again, as Excel writes them (captures ``layout_apply`` and
    ``col_spans``).

    Attributes:
        width: The width as the file stores it (characters plus the font's padding: the caller
            converts it); 0 hides the column.
        custom_width: Whether the width was set rather than the default (``customWidth``);
            ``None`` with a width is true, as Excel writes one set.
        best_fit: The width was fitted to the column's contents (``bestFit``), as Excel marks a
            width it fits, with ``customWidth``.
        hidden: Hidden; a hidden column keeps a width of its own.
        format: The columns' format, merged into each one's and into each cell the columns
            hold, each from its own; a column's empty cells get none.
    """

    width: float | None = None
    custom_width: bool | None = None
    best_fit: bool | None = None
    hidden: bool | None = None
    format: StyleChange | None = None


@dataclass(frozen=True, kw_only=True)
class RowChange:
    """A change to rows; ``None`` leaves that part of each row as it is.

    Attributes:
        height: The height in points; 0 hides the row.
        custom_height: Whether the height was set rather than fitted (``customHeight``); false
            writes it as Excel writes a height it fits to the row's contents, which the caller
            computes. ``None`` with a height is true.
        hidden: Hidden.
        format: The rows' format (``s`` with ``customFormat``), merged into each cell the rows
            hold, each from its own; a row the sheet lacks is added, empty.
        descent: The descent of the row's largest font (``x14ac:dyDescent``), which Excel
            writes with a height it fits: the caller computes it, as the height (capture
            ``col_spans``: 0.5 on Windows, 0.35 on the Mac, for Calibri 24). ``None`` keeps the
            row's, or gives a row added the sheet's. Not written in a sheet that does not
            declare the namespace.
    """

    height: float | None = None
    custom_height: bool | None = None
    hidden: bool | None = None
    format: StyleChange | None = None
    descent: float | None = None


@dataclass(frozen=True, kw_only=True)
class SheetFormat:
    """A sheet's defaults (``<sheetFormatPr>``); ``None`` leaves each as it is.

    Attributes:
        default_column_width: The width of columns without one of their own, as the file
            stores it (the caller converts characters, as for ``ColumnChange.width``): what
            Format > Default Width sets, the only attribute Excel changes for it (capture
            ``sheet_format``).
        base_column_width: The base width in characters (``baseColWidth``).
        default_row_height: The height of rows without one of their own, in points; a sheet
            that has no ``<sheetFormatPr>`` needs it, as the schema does.
        custom_height: Whether the default height was set rather than fitted (``customHeight``).
    """

    default_column_width: float | None = None
    base_column_width: int | None = None
    default_row_height: float | None = None
    custom_height: bool | None = None


# CT_SheetFormatPr's attributes in the schema's order (ECMA-376 Part 1, 18.3.1.81).
_FORMAT_ORDER = ("baseColWidth", "defaultColWidth", "defaultRowHeight", "customHeight",
                 "zeroHeight", "thickTop", "thickBottom", "outlineLevelRow",
                 "outlineLevelCol")  # fmt: skip


def _sheet_format(change: SheetFormat) -> Callable[[bytes | None, bytes], bytes | None]:
    def hook(element: bytes | None, prefix: bytes) -> bytes | None:
        attrs: dict[str, str] = {}
        if element is not None:
            attrs = {a[1].decode(): (a[2] if a[2] is not None else a[3]).decode()
                     for a in _ATTR.finditer(element[: element.index(b">")])}  # fmt: skip
        for key, value in (
            ("defaultColWidth", change.default_column_width),
            ("baseColWidth", change.base_column_width),
            ("defaultRowHeight", change.default_row_height),
        ):
            if value is not None:
                attrs[key] = _number(value)
        if change.custom_height is True:
            attrs["customHeight"] = "1"
        elif change.custom_height is False:
            attrs.pop("customHeight", None)
        if "defaultRowHeight" not in attrs:
            raise ValueError("the sheet has no default row height: give default_row_height")
        keys = [k for k in _FORMAT_ORDER if k in attrs] + [
            k for k in attrs if k not in _FORMAT_ORDER
        ]
        body = b"".join(b' %s="%s"' % (k.encode(), attrs[k].encode()) for k in keys)
        new = b"<" + prefix + b"sheetFormatPr" + body + b"/>"
        return None if element is not None and new == element else new

    return hook


@dataclass(frozen=True, kw_only=True)
class SheetChange:
    """A sheet's layout changes.

    ``columns`` maps (first, last) columns, 1-based and inclusive, to their change; ``cells``
    maps (row, column) to a cell's format change. ``merge`` and ``unmerge`` are ranges
    (``"B2:C3"``); ``default_width`` is the stored width a column without a ``<col>`` gets
    when only its format changes, needed when the sheet writes no ``defaultColWidth``.
    """

    cells: Mapping[tuple[int, int], StyleChange] = field(default_factory=dict)
    columns: Mapping[tuple[int, int], ColumnChange] = field(default_factory=dict)
    rows: Mapping[int, RowChange] = field(default_factory=dict)
    merge: Sequence[str] = ()
    unmerge: Sequence[str] = ()
    sheet_format: SheetFormat | None = None
    default_width: float | None = None


def _combine(*changes: StyleChange | None) -> StyleChange | None:
    """One change doing what ``changes`` do in turn (a later part wins)."""
    out: StyleChange | None = None
    for change in changes:
        if change is None:
            continue
        if out is None:
            out = change
            continue
        borders = {**(out.borders or {}), **(change.borders or {})} or None
        values = {k: v for k, v in vars(change).items() if v is not None and k != "borders"}
        out = replace(out, **values, borders=borders)
    return out


def _column_number(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def parse_range(ref: str) -> tuple[int, int, int, int]:
    """``"B2:C3"`` as (first row, first column, last row, last column), 1-based."""
    parts = ref.split(":")
    ends = [_REF.fullmatch(part) for part in parts]
    if len(parts) != 2 or None in ends:
        raise ValueError(f"not a range of cells: {ref!r}")
    (r1, c1), (r2, c2) = [(int(m[2]), _column_number(m[1])) for m in ends if m is not None]
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def _overlap(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


@dataclass
class _Segment:
    """Columns ``first`` to ``last`` of one ``<col>``.

    ``raw`` is the element as written, while it is unchanged.
    """

    first: int
    last: int
    attrs: dict[str, str]
    raw: bytes | None = None

    def same_format(self, other: _Segment) -> bool:
        def plain(attrs: dict[str, str]) -> dict[str, str]:
            return {k: v for k, v in attrs.items() if k not in ("min", "max")}

        return plain(self.attrs) == plain(other.attrs)


class _Columns:
    """The ``<cols>`` element rewritten: ranges split where a change covers part of one."""

    def __init__(self, changes: Mapping[tuple[int, int], ColumnChange], styles: StylesEdit,
                 default_width: str | None) -> None:  # fmt: skip
        self.changes, self.styles, self.default_width = changes, styles, default_width

    def __call__(self, element: bytes | None, prefix: bytes) -> bytes | None:
        segments: list[_Segment] = []
        for m in _COL.finditer(element or b""):
            attrs = {a[1].decode(): (a[2] if a[2] is not None else a[3]).decode()
                     for a in _ATTR.finditer(m[0][: m[0].index(b">")])}  # fmt: skip
            segments.append(
                _Segment(int(attrs.get("min", "0")), int(attrs.get("max", "0")), attrs, m[0])
            )
        for (lo, hi), change in sorted(self.changes.items()):
            segments = self._split(segments, lo, hi)
            for seg in segments:
                if lo <= seg.first <= hi:
                    self._apply(seg.attrs, change)
                    seg.raw = None
        out: list[_Segment] = []
        for seg in segments:  # neighbors alike in all but their columns share a <col> once one of
            last = out[-1] if out else None  # them changes (capture col_spans, Windows)
            if (last is not None and (seg.raw is None or last.raw is None)
                    and last.last + 1 == seg.first and last.same_format(seg)):  # fmt: skip
                last.last = seg.last
                last.raw = None
            else:
                out.append(seg)
        body = b""
        for seg in out:
            if seg.raw is not None:
                body += seg.raw
                continue
            attrs = {**seg.attrs, "min": str(seg.first), "max": str(seg.last)}
            ordered = [k for k in _COL_ORDER if k in attrs]
            ordered += [k for k in attrs if k not in _COL_ORDER]
            written = b"".join(b' %s="%s"' % (k.encode(), attrs[k].encode()) for k in ordered)
            body += b"<" + prefix + b"col" + written + b"/>"
        if element is not None:
            head = re.match(rb"<[^>]*?(/?)>", element)
            assert head is not None
            start = head[0][:-2] + b">" if head[1] else head[0]
            return start + body + b"</" + prefix + b"cols>"
        return b"<" + prefix + b"cols>" + body + b"</" + prefix + b"cols>"

    @staticmethod
    def _split(segments: list[_Segment], lo: int, hi: int) -> list[_Segment]:
        """Segments cut at ``lo`` and after ``hi``, with new ones where none covers a column."""
        out: list[_Segment] = []
        for seg in segments:
            cuts = sorted({seg.first, *(c for c in (lo, hi + 1) if seg.first < c <= seg.last)})
            ends = [*cuts[1:], seg.last + 1]
            whole = len(cuts) == 1
            for a, b in zip(cuts, ends, strict=True):
                out.append(_Segment(a, b - 1, dict(seg.attrs), seg.raw if whole else None))
        covered = {c for seg in out for c in range(max(seg.first, lo), min(seg.last, hi) + 1)}
        run: list[int] = []
        for c in range(lo, hi + 2):
            if c <= hi and c not in covered:
                run.append(c)
            elif run:
                out.append(_Segment(run[0], run[-1], {}))
                run = []
        return sorted(out, key=lambda seg: seg.first)

    def _apply(self, attrs: dict[str, str], change: ColumnChange) -> None:
        new = not attrs
        if change.format is not None:
            style = self.styles.cell_format(int(attrs.get("style", "0")), change.format)
            attrs["style"] = str(style)
        if change.width is not None:
            if change.width == 0:
                attrs.update(width="0", hidden="1", customWidth="1")
            else:
                attrs.update(width=_number(change.width), customWidth="1")
        if change.custom_width is False:
            attrs.pop("customWidth", None)
        elif change.custom_width:
            attrs["customWidth"] = "1"
        if change.best_fit:
            attrs["bestFit"] = "1"
        elif change.best_fit is False:
            attrs.pop("bestFit", None)
        if change.hidden:
            attrs["hidden"] = "1"
            if attrs.get("customWidth") not in ("1", "true"):
                attrs.update(width="0", customWidth="1")
        elif change.hidden is False:
            attrs.pop("hidden", None)
            if attrs.get("width") == "0":
                attrs.pop("width")
                attrs.pop("customWidth", None)
        if "width" not in attrs and (new or change.hidden is False):
            if self.default_width is None:
                raise ValueError("the sheet writes no default column width: give default_width")
            attrs["width"] = self.default_width


def _merges(
    add: Sequence[str], remove: Sequence[str]
) -> Callable[[bytes | None, bytes], bytes | None]:
    def hook(element: bytes | None, prefix: bytes) -> bytes | None:
        refs = [m[1].decode() for m in re.finditer(rb'<(?:[\w.-]+:)?mergeCell\b[^>]*?ref="([^"]*)"',
                                                    element or b"")]  # fmt: skip
        gone = {parse_range(r) for r in remove}
        refs = [r for r in refs if parse_range(r) not in gone] + list(add)
        if not refs:
            return b""
        cells = b"".join(b"<" + prefix + b'mergeCell ref="' + r.encode() + b'"/>' for r in refs)
        start = b"<" + prefix + b'mergeCells count="%d">' % len(refs)
        return start + cells + b"</" + prefix + b"mergeCells>"

    return hook


def plan(
    sheet: xlio.Sheet, change: SheetChange, styles: StylesEdit
) -> tuple[dict[tuple[int, int], Cell], Layout, bool]:
    """A sheet's layout change as the writer takes it.

    Returns its cells' edits, its ``Layout``, and whether a merge covers a formula (``relayout``
    then drops the calculation chain). ``sheet`` is the sheet as stored; ``styles`` gains the
    formats the change needs.
    """
    name = sheet.name
    drop_chain = False
    merged = [parse_range(r) for r in sheet.merges]
    gone = [parse_range(r) for r in change.unmerge]
    for g in gone:
        if g not in merged:
            raise ValueError(f"{name}: {g} is not a merged range")
    kept = [m for m in merged if m not in gone]
    adding = [parse_range(r) for r in change.merge]
    for k, a in enumerate(adding):
        if a[0] == a[2] and a[1] == a[3]:
            raise ValueError(f"{name}: a merge needs more than one cell")
        if any(_overlap(a, b) for b in kept + adding[:k]):
            raise ValueError(f"{name}: merged ranges overlap")
    wanted_cols = sorted(change.columns.items())
    row_styles = {r: c.format for r, c in change.rows.items() if c.format is not None}
    cells: dict[tuple[int, int], Cell] = {}
    current: dict[tuple[int, int], int] = {}
    for cell in sheet.cells():
        at = (cell.row, cell.column)
        current[at] = cell.style
        in_range = any(_overlap((*at, *at), (*m[:2], *m[2:])) for m in adding)
        if in_range and cell.formula is not None:
            if cell.formula.kind == "array" or (
                cell.formula.kind == "shared" and cell.formula.ref is not None
            ):
                raise ValueError(f"{name}: a merge over an array or shared formula")
            drop_chain = True
        col_change = _combine(*(c.format for (lo, hi), c in wanted_cols
                                if lo <= cell.column <= hi))  # fmt: skip
        style = _combine(col_change, row_styles.get(cell.row), change.cells.get(at))
        if style is not None:
            cells[at] = Restyle(styles.cell_format(cell.style, style))
        for g in gone:  # an undone merge
            if at == g[:2]:
                same = styles.first_identical(cell.style)
                if same != cell.style:
                    cells[at] = Restyle(same)
            elif (
                _overlap((*at, *at), g)
                and cell.type == "none"
                and cell.formula is None
                and styles.first_identical(cell.style) == 0
            ):
                cells[at] = Blank(0)
    for at, style in change.cells.items():  # cells the sheet lacks
        if at not in current:
            cells[at] = Restyle(styles.cell_format(0, style))
    for r1, c1, r2, c2 in adding:
        top = cells.get((r1, c1))
        base = top.style if isinstance(top, Restyle) else current.get((r1, c1), 0)
        dup = styles.copy_format(base)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cells[r, c] = Restyle(dup) if (r, c) == (r1, c1) else Blank(dup)
    rows: dict[int, dict[str, str | None]] = {}
    for r, row in change.rows.items():
        attrs: dict[str, str | None] = {}
        if row.format is not None:
            old = sheet.rows.get(r)
            was = (old.style or 0) if old is not None and old.custom_format else 0
            attrs.update(s=str(styles.cell_format(was, row.format)), customFormat="1")
        if row.height == 0 or row.hidden:
            attrs["hidden"] = "1"
        elif row.hidden is False:
            attrs["hidden"] = None
        if row.height:
            attrs["ht"] = _number(row.height)
            attrs["customHeight"] = None if row.custom_height is False else "1"
        if row.descent is not None:
            attrs["x14ac:dyDescent"] = _number(row.descent)
        rows[r] = attrs
    columns = None
    if change.columns:
        default = sheet.format.raw_default_col_width
        if default is None and change.default_width is not None:
            default = _number(change.default_width)
        columns = _Columns(change.columns, styles, default)
    merges = _merges(change.merge, change.unmerge) if adding or gone else None
    sheet_format = _sheet_format(change.sheet_format) if change.sheet_format else None
    return cells, Layout(rows, columns, merges, sheet_format), drop_chain


def relayout(
    source: str | os.PathLike[str],
    target: str | os.PathLike[str],
    sheets: Mapping[str, SheetChange],
    *,
    limits: ReadLimits | None = None,
) -> int:
    """Write ``source`` to ``target`` with sheets' layouts changed; returns the cells changed.

    ``styles.xml`` gains the cell formats the changes need; every part not changed is copied
    as stored.
    """
    with Book(source, limits) as book:
        rels = book.package.relationships(book.workbook_part)
        part = next(t for typ, t, ext in rels.values() if typ.endswith("/styles") and not ext)
        styles = StylesEdit(book.package.read(part))
    edits: dict[str, dict[tuple[int, int], Cell]] = {}
    layouts: dict[str, Layout] = {}
    drop_chain = False
    with xlio.open(source, limits=limits) as wb:
        for name, change in sheets.items():
            cells, layout, drops = plan(wb[name], change, styles)
            edits[name] = cells
            layouts[name] = layout
            drop_chain = drop_chain or drops
    return write(source, target, {}, edits=edits, full_calc_on_load=None, limits=limits,
                 drop_calc_chain=drop_chain, replace={part: styles.data},
                 layouts=layouts)  # fmt: skip
