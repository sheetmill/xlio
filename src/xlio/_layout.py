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
from typing import Literal, NamedTuple

import xlio
from xlio._book import Book
from xlio._package import ReadLimits
from xlio._restyle import StyleChange, StylesEdit, _number
from xlio._richdata import SpillAt
from xlio._write import Blank, Cell, Edit, Layout, Restyle, write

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
        outline_level: The columns' outline level (``outlineLevel``), 0 to 7; 0 removes it.
            The sheet's ``outlineLevelCol`` follows the deepest, as Excel keeps it (capture
            ``outline_group``).
        collapsed: The column marks a collapsed group beside it (``collapsed``).
        style: The columns' cell format, by index, set outright (``style``; 0 removes it);
            not with ``format``.
    """

    width: float | None = None
    custom_width: bool | None = None
    best_fit: bool | None = None
    hidden: bool | None = None
    format: StyleChange | None = None
    outline_level: int | None = None
    collapsed: bool | None = None
    style: int | None = None
    thick_top: bool | None = None
    thick_bottom: bool | None = None

    def __post_init__(self) -> None:
        if self.outline_level is not None and not 0 <= self.outline_level <= 7:
            raise ValueError("an outline level is 0 to 7")
        if self.style is not None and (self.format is not None or self.style < 0):
            raise ValueError("a style is an index of 0 or more, and not given with format")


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
        outline_level: The rows' outline level (``outlineLevel``), 0 to 7; 0 removes it. The
            sheet's ``outlineLevelRow`` follows the deepest, as Excel keeps it (capture
            ``outline_group``).
        collapsed: The row marks a collapsed group beside it (``collapsed``).
        style: The rows' cell format, by index, set outright (``s`` with ``customFormat``;
            0 removes both); not with ``format``.
        thick_top: The row has a thick top border (``thickTop``; ``False`` removes it), as
            Excel marks a row below one whose cells have a thick bottom border (capture
            ``line_thick``); which rows to mark is the caller's.
        thick_bottom: The row has a thick bottom border (``thickBot``; ``False`` removes it).
    """

    height: float | None = None
    custom_height: bool | None = None
    hidden: bool | None = None
    format: StyleChange | None = None
    descent: float | None = None
    outline_level: int | None = None
    collapsed: bool | None = None
    style: int | None = None
    thick_top: bool | None = None
    thick_bottom: bool | None = None

    def __post_init__(self) -> None:
        if self.outline_level is not None and not 0 <= self.outline_level <= 7:
            raise ValueError("an outline level is 0 to 7")
        if self.style is not None and (self.format is not None or self.style < 0):
            raise ValueError("a style is an index of 0 or more, and not given with format")


@dataclass(frozen=True, kw_only=True)
class SheetFormat:
    """A sheet's defaults (``<sheetFormatPr>``); ``None`` leaves each as it is.

    For a sheet added (``Workbook.create_sheet``), the element holds only the fields given:
    ``None`` leaves an attribute out, and ``default_row_height`` is needed.

    Attributes:
        default_column_width: The width of columns without one of their own, as the file
            stores it (the caller converts characters, as for ``ColumnChange.width``): what
            Format > Default Width sets, the only attribute Excel changes for it, on both
            platforms (capture ``sheet_format``, and ``tests/captures/windows/sheet_format.tsv``,
            whose sheets, as Excel for Windows writes them, carry no ``baseColWidth``).
        base_column_width: The base width in characters (``baseColWidth``).
        default_row_height: The height of rows without one of their own, in points; a sheet
            that has no ``<sheetFormatPr>`` needs it, as the schema does.
        custom_height: Whether the default height was set rather than fitted (``customHeight``).
        descent: The descent of the standard font (``x14ac:dyDescent``), which Excel computes
            from the Normal style's font on each platform (Calibri 11: 0.25 on Windows, 0.2 on
            the Mac; capture ``book_ops``): the caller measures it. Written only where the sheet
            declares the namespace.
        thick_top: Rows have a thick top border by default (``thickTop``; ``False`` removes
            it), as Excel marks a sheet one of whose whole columns has a thick border (capture
            ``line_thick``).
        thick_bottom: Rows have a thick bottom border by default (``thickBottom``).
    """

    default_column_width: float | None = None
    base_column_width: int | None = None
    default_row_height: float | None = None
    custom_height: bool | None = None
    descent: float | None = None
    thick_top: bool | None = None
    thick_bottom: bool | None = None


@dataclass(frozen=True, kw_only=True)
class ResetColumns(ColumnChange):
    """Columns back to the sheet's defaults: width, hiding and format removed (internal)."""


@dataclass(frozen=True, kw_only=True)
class ResetRows(RowChange):
    """Rows back to the sheet's defaults: height, hiding and format removed (internal)."""


def new_format(change: SheetFormat) -> str:
    """A new sheet's ``sheetFormatPr`` attributes from ``change``, the fields given only."""
    if change.default_row_height is None:
        raise ValueError("a new sheet's format needs default_row_height")
    out = ""
    for key, value in (
        ("baseColWidth", change.base_column_width),
        ("defaultColWidth", change.default_column_width),
        ("defaultRowHeight", change.default_row_height),
    ):
        if value is not None:
            out += f' {key}="{_number(value)}"'
    if change.custom_height:
        out += ' customHeight="1"'
    if change.thick_top:
        out += ' thickTop="1"'
    if change.thick_bottom:
        out += ' thickBottom="1"'
    if change.descent is not None:
        out += f' x14ac:dyDescent="{_number(change.descent)}"'
    return out


# CT_SheetFormatPr's attributes in the schema's order (ECMA-376 Part 1, 18.3.1.81).
_FORMAT_ORDER = ("baseColWidth", "defaultColWidth", "defaultRowHeight", "customHeight",
                 "zeroHeight", "thickTop", "thickBottom", "outlineLevelRow",
                 "outlineLevelCol")  # fmt: skip


def _sheet_format(
    change: SheetFormat, levels: Mapping[str, str | None] | None = None
) -> Callable[[bytes | None, bytes], bytes | None]:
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
        if change.descent is not None:
            key = next((k for k in attrs if k.endswith(":dyDescent")), "x14ac:dyDescent")
            attrs[key] = _number(change.descent)  # the sheet's prefix: see _write's hook
        for key, flag in (("customHeight", change.custom_height), ("thickTop", change.thick_top),
                          ("thickBottom", change.thick_bottom)):  # fmt: skip
            if flag is True:
                attrs[key] = "1"
            elif flag is False:
                attrs.pop(key, None)
        for key, level in (levels or {}).items():
            if level is None:
                attrs.pop(key, None)
            else:
                attrs[key] = level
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
    ``steps``, if given, replaces ``merge`` and ``unmerge`` with merges and unmerges applied
    in their order, as Excel applies them one after another.
    """

    cells: Mapping[tuple[int, int], StyleChange] = field(default_factory=dict)
    columns: Mapping[tuple[int, int], ColumnChange] = field(default_factory=dict)
    rows: Mapping[int, RowChange] = field(default_factory=dict)
    merge: Sequence[str] = ()
    unmerge: Sequence[str] = ()
    sheet_format: SheetFormat | None = None
    default_width: float | None = None
    steps: Sequence[MergeStep] = ()

    def merge_steps(self) -> list[MergeStep]:
        """The merges and unmerges in the order they apply.

        ``steps`` if given, else every ``unmerge`` and then every ``merge``.
        """
        if self.steps:
            return list(self.steps)
        return [MergeStep("unmerge", r) for r in self.unmerge] + [
            MergeStep("merge", r) for r in self.merge
        ]


class MergeStep(NamedTuple):
    """One merge or unmerge, in a sequence that applies in order.

    ``base`` is the top-left cell's format when the merge was asked for, if a change pending
    with it gave the cell one; ``None`` takes the cell's format as the earlier steps leave it.
    """

    kind: Literal["merge", "unmerge", "mark", "unmark"]
    """``mark`` and ``unmark``: a merged range added or undone, its cells left as they are (a
    pivot table's merged labels, whose cells its refresh writes)."""
    ref: str
    base: int | None = None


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
            if not set(seg.attrs) - {"min", "max"}:  # a column back to the sheet's defaults
                continue
            attrs = {**seg.attrs, "min": str(seg.first), "max": str(seg.last)}
            ordered = [k for k in _COL_ORDER if k in attrs]
            ordered += [k for k in attrs if k not in _COL_ORDER]
            written = b"".join(b' %s="%s"' % (k.encode(), attrs[k].encode()) for k in ordered)
            body += b"<" + prefix + b"col" + written + b"/>"
        if not body:
            return b""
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
        reset = isinstance(change, ResetColumns)
        if reset:
            for key in ("width", "customWidth", "bestFit", "hidden", "style"):
                attrs.pop(key, None)
        new = not attrs and not reset
        if change.style is not None:
            if change.style:
                attrs["style"] = str(change.style)
            else:
                attrs.pop("style", None)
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
        if change.outline_level is not None:
            if change.outline_level:
                attrs["outlineLevel"] = str(change.outline_level)
            else:
                attrs.pop("outlineLevel", None)
        if change.collapsed:
            attrs["collapsed"] = "1"
        elif change.collapsed is False:
            attrs.pop("collapsed", None)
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


def _apply_merges(
    name: str,
    stored: Sequence[str],
    steps: Sequence[MergeStep],
    cells: dict[tuple[int, int], Cell],
    current: Mapping[tuple[int, int], int],
    filled: set[tuple[int, int]],
    styles: StylesEdit,
) -> tuple[list[str], list[str]]:
    """Apply ``steps`` in order to ``cells``; returns the merges added and the stored ones undone.

    Each step sees the cells as the steps before it left them: a merge copies the top-left
    cell's format as it then is, and an unmerge may undo a merge an earlier step added.
    """
    merged = [parse_range(r) for r in stored]
    added: list[tuple[int, int, int, int]] = []
    removed: list[tuple[int, int, int, int]] = []

    def style_of(at: tuple[int, int]) -> int:
        cell = cells.get(at)
        return cell.style if isinstance(cell, Restyle | Blank) else current.get(at, 0)

    def empty(at: tuple[int, int]) -> bool:
        return isinstance(cells.get(at), Blank) or at not in filled

    for step in steps:
        g = parse_range(step.ref)
        r1, c1, r2, c2 = g
        top = (r1, c1)
        if step.kind == "unmark":
            if g in merged:
                merged.remove(g)
                if g in added:
                    added.remove(g)
                else:
                    removed.append(g)
            continue
        if step.kind == "mark":
            if any(_overlap(g, m) for m in merged):
                raise ValueError(f"{name}: merged ranges overlap")
            merged.append(g)
            added.append(g)
            continue
        if step.kind == "unmerge":
            if g not in merged:
                raise ValueError(f"{name}: {g} is not a merged range")
            merged.remove(g)
            if g in added:
                added.remove(g)
            else:
                removed.append(g)
            same = styles.first_identical(style_of(top))
            if same != style_of(top):
                cells[top] = Restyle(same)
            covered = {at for at in (*current, *cells) if at != top and _overlap((*at, *at), g)}
            for at in sorted(covered):
                if empty(at) and styles.first_identical(style_of(at)) == 0:
                    cells[at] = Blank(0)
            continue
        if r1 == r2 and c1 == c2:
            raise ValueError(f"{name}: a merge needs more than one cell")
        if any(_overlap(g, m) for m in merged):
            raise ValueError(f"{name}: merged ranges overlap")
        merged.append(g)
        added.append(g)
        dup = styles.copy_format(step.base if step.base is not None else style_of(top))
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cells[r, c] = Restyle(dup) if (r, c) == top else Blank(dup)
    return [_ref(g) for g in added], [_ref(g) for g in removed]


def _blocked(
    name: str,
    anchor: tuple[int, int],
    box: tuple[int, int, int, int],
    text: str,
    merging: Sequence[tuple[int, int, int, int]],
    cells: dict[tuple[int, int], Cell],
    current: Mapping[tuple[int, int], int],
    filled: set[tuple[int, int]],
) -> None:
    """A dynamic array whose spill a merge meets, as Excel leaves it (capture ``spill_merge``).

    Its formula stays at its anchor, or at the top-left cell of the merge that covers the anchor
    elsewhere when that cell is empty, as a dynamic array of that one cell showing ``#SPILL!``
    with the extent it spilled over, marked for Excel to recalculate; the cells it spilled over
    are emptied.
    """
    target = anchor
    for g in merging:
        if _overlap((*anchor, *anchor), g) and g[:2] != anchor:
            if g[:2] in filled:  # the merge keeps that cell's content, a case not read from Excel
                raise ValueError(f"{name}: a merge over a dynamic array's anchor whose top-left "
                                 f"cell, {_ref((*g[:2], *g[:2])).partition(':')[0]}, holds "
                                 "content")  # fmt: skip
            target = g[:2]
    for r in range(box[0], box[2] + 1):
        for c in range(box[1], box[3] + 1):
            if (r, c) != target:  # emptied, a merge's top-left cell among them
                old = cells.get((r, c))
                cells[r, c] = Blank(old.style if isinstance(old, Restyle | Blank)
                                    else current.get((r, c), 0))  # fmt: skip
    old = cells.get(target)
    cells[target] = Edit(
        text,
        ("e", SpillAt(box[2] - box[0], box[3] - box[1], sub_type=6)),
        _ref((*target, *target)).partition(":")[0],
        dynamic=True,
        style=old.style if isinstance(old, Restyle | Blank) else None,
        recalculate=True,
    )


def _ref(g: tuple[int, int, int, int]) -> str:
    def letters(col: int) -> str:
        out = ""
        while col:
            col, rest = divmod(col - 1, 26)
            out = chr(65 + rest) + out
        return out

    return f"{letters(g[1])}{g[0]}:{letters(g[3])}{g[2]}"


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
    steps = change.merge_steps()
    spans = [parse_range(step.ref) for step in steps]
    merging = [g for g, step in zip(spans, steps, strict=True) if step.kind == "merge"]
    wanted_cols = sorted(change.columns.items())
    row_styles = {r: c.format for r, c in change.rows.items() if c.format is not None}
    cells: dict[tuple[int, int], Cell] = {}
    current: dict[tuple[int, int], int] = {}
    filled: set[tuple[int, int]] = set()  # cells in a step's range that hold a value or formula
    # shared formulas by index: the first cell of one a merge empties, and a cell that keeps one
    firsts: dict[int | None, tuple[int, int]] = {}
    using: dict[int | None, tuple[int, int]] = {}
    dynamic = sheet._workbook.cell_metadata.dynamic_arrays
    spills: list[tuple[tuple[int, int], tuple[int, int, int, int], str]] = []
    for cell in sheet.cells():
        at = (cell.row, cell.column)
        current[at] = cell.style
        if any(_overlap((*at, *at), g) for g in spans) and (
            cell.type != "none" or cell.formula is not None
        ):
            filled.add(at)
        if cell.formula is not None:
            over = [g for g in merging if _overlap((*at, *at), g)]
            if cell.formula.kind == "array":
                ref = cell.formula.ref or _ref((*at, *at))
                box = parse_range(ref if ":" in ref else f"{ref}:{ref}")
                hit = [g for g in merging if _overlap(box, g)]
                if hit and cell.cm is not None and cell.cm in dynamic:  # its spill meets them
                    spills.append((at, box, cell.formula.text or ""))
                elif hit and not (box == (*at, *at) and all(g[:2] == at for g in hit)):
                    # Excel refuses: "You can't change part of an array" (capture ``spill_merge``)
                    raise ValueError(f"{name}: a merge over an array formula")
            emptied = any(at != g[:2] for g in over)
            if cell.formula.kind == "shared":
                if not emptied:
                    using.setdefault(cell.formula.si, at)
                elif cell.formula.ref is not None:
                    firsts[cell.formula.si] = at
            drop_chain = drop_chain or bool(over)
        col_change = _combine(*(c.format for (lo, hi), c in wanted_cols
                                if lo <= cell.column <= hi))  # fmt: skip
        style = _combine(col_change, row_styles.get(cell.row), change.cells.get(at))
        if style is not None:
            cells[at] = Restyle(styles.cell_format(cell.style, style))
    for si in firsts.keys() & using.keys():  # its text is the first cell's, moved
        lost, left = (_ref((*at, *at)).partition(":")[0] for at in (firsts[si], using[si]))
        raise ValueError(f"{name}: a merge that empties {lost}, the first cell of a shared "
                         f"formula, which {left} keeps: write that one's own formula first (xlio "
                         "moves no formula text)")  # fmt: skip
    for at, style in change.cells.items():  # cells the sheet lacks
        if at not in current:
            cells[at] = Restyle(styles.cell_format(0, style))
    added, removed = _apply_merges(name, sheet.merges, steps, cells, current, filled, styles)
    for anchor, box, text in spills:
        _blocked(name, anchor, box, text, merging, cells, current, filled)
    rows: dict[int, dict[str, str | None]] = {}
    for r, row in change.rows.items():
        attrs: dict[str, str | None] = {}
        reset = isinstance(row, ResetRows)
        if reset:  # first: the fields a later set_rows joined to it apply after it
            attrs.update(dict.fromkeys(("ht", "customHeight", "hidden", "s", "customFormat")))
        if row.format is not None:
            old = sheet.rows.get(r)
            kept = old is not None and old.custom_format and not reset
            was = (old.style or 0) if old is not None and kept else 0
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
        if row.style is not None:
            attrs["s"] = str(row.style) if row.style else None
            attrs["customFormat"] = "1" if row.style else None
        if row.outline_level is not None:
            attrs["outlineLevel"] = str(row.outline_level) if row.outline_level else None
        if row.collapsed is not None:
            attrs["collapsed"] = "1" if row.collapsed else None
        if row.thick_top is not None:
            attrs["thickTop"] = "1" if row.thick_top else None
        if row.thick_bottom is not None:
            attrs["thickBot"] = "1" if row.thick_bottom else None
        rows[r] = attrs
    columns = None
    if change.columns:
        default = sheet.format.raw_default_col_width
        if change.sheet_format and change.sheet_format.default_column_width is not None:
            default = _number(change.sheet_format.default_column_width)  # the edit's own
        if default is None and change.default_width is not None:
            default = _number(change.default_width)
        columns = _Columns(change.columns, styles, default)
    merges = _merges(added, removed) if added or removed else None
    levels = _outline_levels(sheet, change)
    sheet_format = (
        _sheet_format(change.sheet_format or SheetFormat(), levels)
        if change.sheet_format or levels
        else None
    )
    return cells, Layout(rows, columns, merges, sheet_format), drop_chain


def _outline_levels(sheet: xlio.Sheet, change: SheetChange) -> dict[str, str | None]:
    """``outlineLevelRow`` and ``outlineLevelCol`` where the change sets lines' levels."""
    out: dict[str, str | None] = {}
    rows = {r: c.outline_level for r, c in change.rows.items() if c.outline_level is not None}
    if rows:
        kept = [f.outline_level for r, f in sheet.rows.items() if r not in rows]
        deepest = max([*kept, *rows.values()], default=0)
        out["outlineLevelRow"] = str(deepest) if deepest else None
    columns = [(lo, hi, c.outline_level) for (lo, hi), c in change.columns.items()
               if c.outline_level is not None]  # fmt: skip
    if columns:

        def covered(lo: int, hi: int) -> bool:
            at = lo
            for a, b, _ in sorted(columns):
                if a <= at <= b:
                    at = b + 1
            return at > hi

        kept = [r.outline_level for r in sheet.columns if not covered(r.min, r.max)]
        deepest = max([*kept, *(level for _, _, level in columns)], default=0)
        out["outlineLevelCol"] = str(deepest) if deepest else None
    return out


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
