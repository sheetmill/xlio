"""Editing a workbook's package: parts, cells and cell formats, as Excel writes them.

An editing layer over xlio's reading and writing; it may change in any minor release. Open a
workbook with :func:`open`, change what it holds through the :class:`Package` (its parts as stored),
its :class:`Sheet` objects (cells) and its :class:`Styles` (cell formats), read the edited state
back with :meth:`Package.workbook`, and write it with :meth:`Package.save`. Nothing is written until
then; every part no change touches is copied as stored, compressed bytes included.

Cells are 1-based ``(row, column)``. Text goes to the shared strings, as Excel writes it
(capture ``string_apply``); a cell format is an index into the workbook's cell formats, made or
found with :meth:`Styles.cell_format`.
"""

from __future__ import annotations

import io
import os
from collections.abc import Callable, Iterator
from contextlib import ExitStack, contextmanager
from typing import BinaryIO

import xlio
from xlio._book import Book
from xlio._edit import PackageEdit
from xlio._layout import ColumnChange, MergeStep, RowChange, SheetChange, SheetFormat, plan
from xlio._package import ReadLimits
from xlio._patch import ArrayFill, CellValue, _file_value
from xlio._patch import _fill as _array_fill
from xlio._restyle import Change, StylesEdit
from xlio._write import Cell, Edit, FileValue, Fill, Layout, Restyle, apply

__all__ = [
    "Change",
    "ColumnChange",
    "Package",
    "RowChange",
    "Sheet",
    "SheetFormat",
    "Styles",
    "open",
]


class Styles:
    """The workbook's cell formats, as an edit changes them (``xl/styles.xml``).

    A record the part holds is reused, record for record, as Excel reuses it; anything new is
    appended to its list, and the counts follow. A cell format no cell uses any more is kept:
    Excel drops it, renumbering the rest, when it next saves the file.
    """

    def __init__(self, data: bytes) -> None:
        self._edit = StylesEdit(data)

    def cell_format(self, base: int, change: Change) -> int:
        """The index of the cell format of a cell in format ``base`` with ``change`` made.

        Args:
            base: The cell's format now (its ``s``; 0 for a cell without one).
            change: What to change; parts left ``None`` stay as in ``base``.

        Returns:
            The index to give the cell (:meth:`Sheet.set_style`).
        """
        return self._edit.cell_format(base, change)

    def number_format_id(self, code: str) -> int:
        """The id of a number format code: built-in, one the part holds, or a new one from 164."""
        return self._edit.number_format_id(code)

    def copy_format(self, index: int) -> int:
        """A new cell format identical to ``index``, appended even though the list holds it.

        Excel gives the cells of a range it merges such a copy of the top-left cell's format
        (capture ``layout_apply``, case ``merge``).
        """
        return self._edit.copy_format(index)

    def first_identical(self, index: int) -> int:
        """The first cell format identical, record for record, to ``index``."""
        return self._edit.first_identical(index)

    def data(self) -> bytes:
        """The part as edited."""
        return self._edit.data()


class Sheet:
    """A worksheet's cells, as an edit changes them.

    Changes are kept until the package is read back or saved, then written into the sheet as
    Excel writes them: each changed cell in place, a row or cell the sheet lacks inserted in
    order, every other byte of the sheet as stored. A later change to a cell replaces an earlier
    one, except that a format set apart from the value is kept with it.

    A shared formula's cells are written as given: replacing the master of a shared-formula
    group (the cell holding its ``ref``) needs every other cell of the group written too, since
    this layer moves no formula text between cells; a group whose master is replaced while one
    of its cells keeps it is refused (:class:`xlio.PackageError`) when the package is read back
    or saved.
    """

    def __init__(self, name: str, part: str) -> None:
        self.name = name
        """The sheet's name."""
        self.part = part
        """The sheet's part (``xl/worksheets/sheet1.xml``)."""
        self._cells: dict[tuple[int, int], Cell] = {}
        self._cached: dict[tuple[int, int], FileValue | None] = {}
        self._marks: set[tuple[int, int]] = set()
        self._fills: list[Fill] = []
        self._columns: dict[tuple[int, int], ColumnChange] = {}
        self._rows: dict[int, RowChange] = {}
        self._steps: list[MergeStep] = []
        self._format: SheetFormat | None = None

    def _style_of(self, at: tuple[int, int]) -> int | None:
        old = self._cells.get(at)
        if isinstance(old, Restyle):
            return old.style
        if isinstance(old, Edit):
            return old.style
        return None

    def set(
        self, row: int, column: int, value: CellValue | None, *, style: int | None = None
    ) -> None:
        """Give a cell a constant (``None``: no value), dropping any formula it has.

        Args:
            row: The row, 1-based.
            column: The column, 1-based.
            value: A number (``int`` is taken as a number), text, a boolean or an
                :class:`xlio.ErrorCode`. Text goes to the shared strings; an error is written
                as Excel writes it (a newer error as ``#VALUE!`` with a rich value).
            style: The cell format to give the cell; ``None`` keeps the one it has.
        """
        at = (row, column)
        if style is None:
            style = self._style_of(at)
        self._cells[at] = Edit(None, _file_value(value), style=style)

    def set_formula(
        self,
        row: int,
        column: int,
        formula: str,
        *,
        value: CellValue | None = None,
        array_ref: str | None = None,
        dynamic: bool = False,
        style: int | None = None,
        recalculate: bool = False,
    ) -> None:
        """Give a cell a formula, in file form (no leading ``=``), and its cached result.

        Args:
            row: The row, 1-based.
            column: The column, 1-based.
            formula: The formula as the file stores it.
            value: Its cached result; ``None`` writes none.
            array_ref: The range of an array formula whose master this cell is (``"B1:B5"``).
            dynamic: With ``array_ref``, a dynamic array (marked with the dynamic-array cell
                metadata, which the workbook gains if it has none).
            style: The cell format to give the cell; ``None`` keeps the one it has.
            recalculate: Mark the formula for Excel to recalculate (``ca="1"``, and ``aca="1"``
                on an array's master).
        """
        at = (row, column)
        if style is None:
            style = self._style_of(at)
        self._cells[at] = Edit(formula, _file_value(value), array_ref, dynamic, style=style)
        if recalculate:
            self._marks.add(at)

    def set_fill(self, fill: ArrayFill) -> None:
        """Write the values an array formula fills: a dynamic array's spilled cells, say.

        Each cell of the range takes ``fill.value_at(row, column)`` when it is written, so the range
        is never held at once: a number, a boolean or an error as a value, text as a formula's
        cached string (``t="str"``, the text in ``<v>``, the shared strings untouched), as Excel
        writes the text an array formula fills (capture ``spill_text``, both platforms), ``None`` an
        empty cell that keeps its format. A cell this sheet also gets through :meth:`set`,
        :meth:`set_formula` or :meth:`clear` takes that instead (the array's master cell, for one).
        """
        self._fills.append(_array_fill(fill))

    def set_style(self, row: int, column: int, style: int) -> None:
        """Give a cell a cell format (its ``s``; 0 for none), keeping its content.

        A cell the sheet lacks is added, empty, with the format.
        """
        at = (row, column)
        old = self._cells.get(at)
        self._cells[at] = old._replace(style=style) if isinstance(old, Edit) else Restyle(style)

    def clear(self, row: int, column: int) -> None:
        """Empty a cell, keeping its format (a cell with none is removed)."""
        self.set(row, column, None)

    def set_cached(self, row: int, column: int, value: CellValue | None) -> None:
        """Replace the cached result of a formula cell the sheet holds; ``None`` keeps it.

        Excel's own record of an error held in a rich value is kept while the error is the
        same.
        """
        self._cached[row, column] = _file_value(value)

    def mark_recalculate(self, row: int, column: int) -> None:
        """Mark a formula cell the sheet holds for Excel to recalculate (``ca="1"``)."""
        self._marks.add((row, column))

    def set_columns(self, first: int, last: int, change: ColumnChange) -> None:
        """Change columns ``first`` to ``last`` (1-based, inclusive): width, hiding, format.

        Written as Excel writes them (captures ``layout_apply`` and ``col_spans``): a ``<col>``
        covering more is split, and columns left alike share one again. A column the sheet has
        no ``<col>`` for, given a format or shown, takes the sheet's default width; a sheet that
        states none needs ``width`` given.
        """
        if not 1 <= first <= last <= 16_384:
            raise ValueError(f"not a range of columns: {first} to {last}")
        self._columns[first, last] = change

    def set_rows(self, first: int, last: int, change: RowChange) -> None:
        """Change rows ``first`` to ``last`` (1-based, inclusive): height, hiding, format.

        A row the sheet lacks is added. A height Excel would fit, and the font descent a row of
        larger text takes, are the caller's to compute.
        """
        if not 1 <= first <= last <= 1_048_576:
            raise ValueError(f"not a range of rows: {first} to {last}")
        for row in range(first, last + 1):
            self._rows[row] = change

    def merge(self, first_row: int, first_column: int, last_row: int, last_column: int) -> None:
        """Merge a range of cells, as Excel's Merge Cells does.

        The top-left cell keeps its content; the others are emptied, and every cell of the
        range takes a copy of the top-left cell's format (capture ``layout_apply``, case
        ``merge``). Merges, unmerges and cell changes apply in the order they are asked for,
        as one Excel edit after another: the copy is of the format the top-left cell has at
        this call (a format given it earlier in the same edit included), a change made earlier
        to another cell of the range is emptied with it, and a change made later is kept. A
        range of one cell, one that overlaps another merge, or one over an array formula is
        refused (``ValueError``) when the package is read back or saved.
        """
        ref = _range_ref(first_row, first_column, last_row, last_column)
        top = (first_row, first_column)
        self._steps.append(MergeStep("merge", ref, self._style_of(top)))
        for at in [*self._cells, *self._cached, *self._marks]:
            if first_row <= at[0] <= last_row and first_column <= at[1] <= last_column:
                old = self._cells.get(at)
                if at == top:  # keeps its content, takes the merge's copy
                    if isinstance(old, Edit):
                        self._cells[at] = old._replace(style=None)
                    else:
                        self._cells.pop(at, None)
                else:
                    self._cells.pop(at, None)
                    self._cached.pop(at, None)
                    self._marks.discard(at)

    def unmerge(self, first_row: int, first_column: int, last_row: int, last_column: int) -> None:
        """Undo the merge of exactly this range (``ValueError`` at the save if there is none).

        The merge may be one stored or one made earlier in this edit.
        """
        self._steps.append(
            MergeStep("unmerge", _range_ref(first_row, first_column, last_row, last_column))
        )

    def set_sheet_format(self, change: SheetFormat) -> None:
        """Change the sheet's defaults: column width, base width, row height.

        Written as Excel writes Format > Default Width (capture ``sheet_format``); a later
        change replaces an earlier one.
        """
        self._format = change

    def _layout(self) -> SheetChange | None:
        if not (self._columns or self._rows or self._steps or self._format):
            return None
        return SheetChange(columns=dict(self._columns), rows=dict(self._rows),
                           steps=list(self._steps),
                           sheet_format=self._format)  # fmt: skip

    @property
    def changed(self) -> bool:
        """Whether anything is waiting to be written."""
        return bool(self._cells or self._cached or self._marks or self._fills
                    or self._layout() is not None)  # fmt: skip


def _range_ref(r1: int, c1: int, r2: int, c2: int) -> str:
    if not (1 <= r1 <= r2 <= 1_048_576 and 1 <= c1 <= c2 <= 16_384):
        raise ValueError(f"not a range of cells: rows {r1} to {r2}, columns {c1} to {c2}")

    def letters(col: int) -> str:
        out = ""
        while col:
            col, rest = divmod(col - 1, 26)
            out = chr(65 + rest) + out
        return out

    return f"{letters(c1)}{r1}:{letters(c2)}{r2}"


class Package:
    """A workbook's package as an edit changes it (from :func:`open`).

    Parts are named as the package stores them (``xl/worksheets/sheet1.xml``, no leading
    ``/``). Part changes (:meth:`set`, :meth:`add`, :meth:`remove`, :meth:`relate`) take effect
    at once; the sheets' cell changes and the styles are applied when the package is read back
    (:meth:`workbook`, :meth:`save_to`) or saved, after every part change.
    """

    def __init__(
        self, source: str | os.PathLike[str] | BinaryIO, limits: ReadLimits | None
    ) -> None:
        self._source = source
        self._limits = limits
        self._book = Book(source, limits)
        self._edit = PackageEdit(self._book.package)
        self._sheets: dict[str, Sheet] = {}
        self._styles: Styles | None = None
        self._styles_part: str | None = None

    # The workbook --------------------------------------------------------------------------

    @property
    def workbook_part(self) -> str:
        """The workbook part (``xl/workbook.xml``)."""
        return self._book.workbook_part

    @property
    def sheet_names(self) -> list[str]:
        """The sheets that hold cells (worksheets and macro sheets), in the workbook's order."""
        return [s.name for s in self._book.sheets if s.kind in ("worksheet", "xlMacrosheet",
                                                                 "xlIntlMacrosheet")]  # fmt: skip

    def sheet(self, name: str) -> Sheet:
        """The sheet named ``name``, to change its cells.

        Raises:
            KeyError: The workbook has no such sheet holding cells.
        """
        if name not in self._sheets:
            self._sheets[name] = Sheet(name, self._book.sheet(name).part)
        return self._sheets[name]

    @property
    def styles(self) -> Styles:
        """The workbook's cell formats, to make or find the formats cells take.

        Raises:
            KeyError: The workbook has no styles part.
        """
        if self._styles is None:
            rels = self._edit.relationships(self.workbook_part)
            part = next((t for _, typ, t, ext in rels if typ.endswith("/styles") and not ext), None)
            if part is None:
                raise KeyError("the workbook has no styles part")
            self._styles_part = part
            self._styles = Styles(self._edit.read(part))
        return self._styles

    # Parts ---------------------------------------------------------------------------------

    def exists(self, name: str) -> bool:
        """Whether the edited package holds part ``name``."""
        return self._edit.exists(name)

    def read(self, name: str) -> bytes:
        """A part as the part changes left it (not the sheets' pending cell changes).

        Raises:
            KeyError: The edited package does not hold ``name``.
        """
        return self._edit.read(name)

    def set(self, name: str, data: bytes) -> None:
        """Replace a part the edited package holds."""
        self._edit.set(name, data)

    def add(self, name: str, data: bytes, content_type: str | None) -> None:
        """Add a part, with an ``Override`` for its content type.

        ``content_type`` ``None`` leaves it to a ``Default`` for its extension
        (:meth:`ensure_default`).

        Raises:
            ValueError: The edited package already holds ``name``.
        """
        self._edit.add(name, data, content_type)

    def remove(self, name: str) -> None:
        """Remove a part, with its ``Override``, the relationships to it and its own rels part."""
        self._edit.remove(name)

    def relate(self, source: str, target: str, kind: str, *, external: bool = False) -> str:
        """Relate part ``source`` (``""``: the package) to ``target``; returns the new id.

        ``kind`` is the relationship type; the id is the lowest free ``rIdN``, and the
        relationships part is made if ``source`` has none. An ``external`` target is a URL.
        """
        return self._edit.relate(source, target, kind, external=external)

    def relationships(self, source: str) -> list[tuple[str, str, str, bool]]:
        """``source``'s relationships as edited: (id, type, target part or URL, external)."""
        return self._edit.relationships(source)

    def free_name(self, pattern: str) -> str:
        """The first name ``pattern.format(n)``, n = 1, 2, ..., that no part has."""
        return self._edit.free_name(pattern)

    def ensure_default(self, extension: str, content_type: str) -> None:
        """A ``Default`` content type for ``extension``, unless one is there."""
        self._edit.ensure_default(extension, content_type)

    # Reading back and saving ---------------------------------------------------------------

    def _applied(self, stack: ExitStack, full_calc_on_load: bool | None,
                 drop_calc_chain: bool) -> PackageEdit:  # fmt: skip
        edit = self._edit.copy()
        sheets = [s for s in self._sheets.values() if s.changed]
        edits = {s.name: dict(s._cells) for s in sheets if s._cells}
        layouts: dict[str, Layout] = {}
        planned = [(s, change) for s in sheets if (change := s._layout()) is not None]
        if planned:
            styles = self.styles._edit
            book = xlio.Workbook(self._book)  # the sheets as stored; closed with the package
            for s, change in planned:
                cells, layouts[s.name], _ = plan(book[s.name], change, styles)
                own = edits.setdefault(s.name, {})
                for at, cell in cells.items():  # a cell this sheet also sets keeps its own
                    mine = own.get(at)
                    if mine is None:
                        own[at] = cell
                    elif isinstance(mine, Edit) and mine.style is None:
                        own[at] = mine._replace(style=cell.style)
        replace: dict[str, bytes | Callable[[], bytes]] = {}
        if self._styles is not None and self._styles_part is not None:
            replace[self._styles_part] = self._styles.data  # once the sheets are written
        values = {
            s.name: (lambda cached: lambda r, c: cached.get((r, c)))(dict(s._cached))
            for s in sheets
            if s._cached
        }
        apply(
            self._book, edit, stack, values,
            edits=edits, layouts=layouts,
            fills={s.name: list(s._fills) for s in sheets if s._fills},
            recalculate={s.name: set(s._marks) for s in sheets if s._marks},
            full_calc_on_load=full_calc_on_load, drop_calc_chain=drop_calc_chain,
            replace=replace,
        )  # fmt: skip
        return edit

    def save_to(
        self,
        out: BinaryIO,
        *,
        full_calc_on_load: bool | None = None,
        drop_calc_chain: bool = False,
    ) -> None:
        """Write the edited package to the binary stream ``out`` (to hand it on without a file).

        Args:
            out: Where the package goes, written from its current position.
            full_calc_on_load: ``True`` asks Excel to recalculate every formula when it opens
                the file, ``False`` removes a request the file holds, ``None`` leaves the
                workbook part as it is.
            drop_calc_chain: Remove the calculation chain; without it, the chain loses the
                entries of formulas the edits remove, as Excel's save prunes it.
        """
        with ExitStack() as stack:
            edit = self._applied(stack, full_calc_on_load, drop_calc_chain)
            edit.save_to(out, self._source)

    def save(
        self,
        target: str | os.PathLike[str] | None = None,
        *,
        full_calc_on_load: bool | None = None,
        drop_calc_chain: bool = False,
    ) -> None:
        """Write the edited package to ``target`` (``None``: the source path), atomically.

        The file is written to a temporary file beside it and moved into place, so a failure
        leaves it as it was. Arguments after ``target`` as for :meth:`save_to`.

        Raises:
            ValueError: No ``target`` given for a package opened from a stream.
        """
        if target is None:
            if not isinstance(self._source, (str, os.PathLike)):
                raise ValueError("a package opened from a stream needs a target")
            target = self._source
        with ExitStack() as stack:
            edit = self._applied(stack, full_calc_on_load, drop_calc_chain)
            edit.save(target, self._source)

    def workbook(self) -> xlio.Workbook:
        """The edited state, read as :func:`xlio.open` reads a file; close it when done.

        Every change so far is in it, the sheets' pending cell changes and the styles included;
        the package keeps them pending until it is saved.
        """
        buffer = io.BytesIO()
        self.save_to(buffer)
        buffer.seek(0)
        return xlio.open(buffer, limits=self._limits)

    # Closing -------------------------------------------------------------------------------

    def close(self) -> None:
        """Release the source file; nothing is saved."""
        self._book.close()

    def __enter__(self) -> Package:
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()


@contextmanager
def open(  # noqa: A001 (as xlio.open)
    source: str | os.PathLike[str] | BinaryIO, *, limits: ReadLimits | None = None
) -> Iterator[Package]:
    """Open a workbook for editing: ``with xlio.edit.open(path) as package: ...``.

    The source is read as :func:`xlio.open` reads it, under ``limits``. Leaving the block
    releases it without saving; save with :meth:`Package.save` inside the block.

    Raises:
        xlio.PackageError: The source is refused.
    """
    package = Package(source, limits)
    try:
        yield package
    finally:
        package.close()
