"""The public writer: ``patch``, over the surgical writer in ``_write``."""

from __future__ import annotations

import os
from collections.abc import Callable, Collection, Mapping, Sequence
from typing import BinaryIO, NamedTuple

from xlio import _write
from xlio._calculated import CalculatedColumn
from xlio._errors import ErrorCode
from xlio._package import ReadLimits

__all__ = [
    "ArrayFill",
    "CachedValues",
    "CalculatedColumn",
    "CellEdit",
    "CellValue",
    "Translate",
    "patch",
]

CellValue = float | str | bool | ErrorCode
"""A value to write: a number (``int`` is taken as a number), text, a boolean or an error."""

CachedValues = Callable[[int, int], CellValue | None]
"""A sheet's new cached formula results: ``lookup(row, col)`` (1-based) is called for each
formula cell, in file order, and returns its value, or ``None`` to keep the cell as it is."""

Translate = Callable[[str, int, int, int, int], str]
"""``translate(text, row, col, to_row, to_col)``: a formula's text moved from one cell to
another (0-based), used when a shared formula's master cell is replaced and its dependents need
their own text."""


class CellEdit(NamedTuple):
    """A cell's new content.

    Attributes:
        formula: The formula's text as a file stores it (no leading ``=``), or ``None`` for a
            constant.
        value: The constant, or the formula's cached result; ``None`` for a blank cell or a
            formula without a cached result.
        array_ref: Makes the formula an array formula over this range (``"B1:B5"``).
        dynamic: Marks the array formula as a dynamic array (with the workbook's cell metadata).
        number_format: A number format for the cell, merged into its own format as Excel's
            Format Cells merges one (capture ``style_apply``) and as Excel gives the cells a
            typed formula fills in a table column the typed cell's (capture ``table_dxf``): only
            the number format changes, an identical cell format the workbook holds is reused,
            else one is appended. A code (``"0.00"``, ``"0.00%"``: a built-in code takes its id,
            any other a custom format the workbook holds or a new one from 164) or a built-in
            format's id, 0 to 81 (written with no format record, as Excel writes one). ``None``
            keeps the cell's format.
    """

    formula: str | None
    value: CellValue | None
    array_ref: str | None = None
    dynamic: bool = False
    number_format: str | int | None = None


class ArrayFill(NamedTuple):
    """A range of constant cells, as an array formula fills them (1-based, inclusive).

    ``value_at(row, col)`` gives each cell's value when it is written, so the range is never
    held in memory; an edit of the same cell takes precedence.
    """

    r1: int
    c1: int
    r2: int
    c2: int
    value_at: Callable[[int, int], CellValue | None]


def _file_value(value: CellValue | None) -> _write.FileValue | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return "b", value
    if isinstance(value, ErrorCode):
        return "e", value
    if isinstance(value, int | float):
        return "n", float(value)
    if isinstance(value, str):
        return "str", value
    raise TypeError(f"not a cell value: {value!r}")


def _lookup(cached: CachedValues) -> _write.Lookup:
    return lambda row, col: _file_value(cached(row, col))


def _fill(fill: ArrayFill) -> _write.Fill:
    value_at = fill.value_at
    return _write.Fill(fill.r1, fill.c1, fill.r2, fill.c2, lambda r, c: _file_value(value_at(r, c)))


def patch(
    source: str | os.PathLike[str] | BinaryIO,
    target: str | os.PathLike[str],
    *,
    cached: Mapping[str, CachedValues] | None = None,
    cells: Mapping[str, Mapping[tuple[int, int], CellEdit]] | None = None,
    fills: Mapping[str, Sequence[ArrayFill]] | None = None,
    translate: Translate | None = None,
    recalculate: Mapping[str, Collection[tuple[int, int]]] | None = None,
    full_calc_on_load: bool = True,
    drop_calc_chain: bool = False,
    limits: ReadLimits | None = None,
    calculated_formulas: Mapping[str, Mapping[str, CalculatedColumn | None]] | None = None,
) -> int:
    """Write ``source`` to ``target`` with changed cells; every part not changed stays as stored.

    Every part that does not change is copied as stored, compressed bytes included; only the
    worksheets with changes, the shared strings, the calculation chain and, for
    ``full_calc_on_load``, the workbook part are rewritten. Within a worksheet only the changed
    cells, the rows that hold them and ``<dimension>`` change, as Excel's save writes them: a row
    added carries the sheet's ``x14ac:dyDescent``, a row left with no cell and no attribute of its
    own goes, and ``<dimension>`` is the range of what the sheet keeps
    (``tests/captures/windows/sheet_extent.tsv``). The calculation chain loses the entries of
    formulas the edits remove, and goes when none is left
    (``tests/captures/windows/calc_chain.tsv``). The target is written to a temporary file and
    moved into place, so ``target`` may be ``source``, and a failure leaves it as it was.

    Text goes to the shared strings, as Excel writes it (capture ``string_apply``): a text the part
    holds as a plain string, in the same case, is reused and any other appended, with ``count``
    and ``uniqueCount`` set; the part is otherwise copied as stored, and made, with its
    relationship and content type, for a workbook without one. A string no cell refers to any
    more is kept, until Excel's next save drops it. The text of ``fills`` is written as Excel
    writes the text an array formula fills: a formula's cached string (``t="str"``, the text in
    ``<v>``), the shared strings untouched (capture ``spill_text``, both platforms).

    An error is written as Excel writes it: the seven classic errors, ``#GETTING_DATA`` and
    ``ErrorCode("#BUSY!", 0)`` as their text, every other as ``#VALUE!`` with a rich value of
    structure ``_error`` behind the cell's ``vm``, whose ``errorType`` and ``subType`` read back
    as the same pair (capture ``error_kinds``); a file without rich values gains
    ``xl/metadata.xml`` and the ``xl/richData/`` parts. Excel opens such files without a repair
    and shows each error, on both platforms (capture ``rich_write``).

    ``calculated_formulas`` makes table columns calculated columns, as Excel records one when a
    formula typed into the column fills it (captures ``table_calc`` and ``table_dxf``, alike on
    both platforms): the column's ``<tableColumn>`` gains ``<calculatedColumnFormula>`` as its
    first child, replacing one it holds, and its ``dataDxfId`` names a differential format added
    at the end of ``styles.xml``'s ``dxfs``, holding the number format of the cell typed into
    and nothing else; every other byte of the table part is kept. ``None`` removes the column's
    calculated formula and keeps its ``dataDxfId``, as clearing every data cell of the column
    does in Excel. The cells are the caller's (``cells``): Excel fills the column's data rows
    with the formula and gives those without a number format of their own the typed cell's.
    Excel opens a file so written on both platforms and fills a row a person adds to the table
    (capture ``table_grow``).

    Args:
        source: The workbook to change: a path, or a binary file open for reading and seekable.
        target: Where to write the result (a path).
        cached: Sheet name → new cached results of its formula cells.
        cells: Sheet name → (row, column), 1-based → the cell's new content.
        fills: Sheet name → ranges of constants that array formulas fill.
        translate: Moves a formula between cells; needed when an edit replaces a shared
            formula's master cell while its dependents remain.
        recalculate: Sheet name → (row, column), 1-based, of formula cells marked for Excel to
            recalculate: ``ca="1"`` on the cell's formula, and ``aca="1"`` too on an array
            formula's master. A listed cell without a formula is left as it is, and cells not
            listed keep the marks they have. Excel opens a file so marked on both platforms,
            and a blocked dynamic array in it spills once the cells in its way are cleared, as
            in a file without the marks (capture ``recalc_marks``).
        full_calc_on_load: Ask Excel to recalculate every formula when it opens the file
            (``calcPr fullCalcOnLoad``), since changed values leave dependent cached results
            stale. ``False`` removes a request the file holds, as Excel's own saves do.
        drop_calc_chain: Remove the calculation chain (its part, relationship and content
            type). Without it, the chain loses the entry of each cell whose formula an edit
            replaces with a constant or empties, and goes when no entry is left, as Excel's save
            does (``tests/captures/windows/calc_chain.tsv``).
        limits: What reading the source may cost.
        calculated_formulas: Table name (as formulas name it, ``displayName``) → column name →
            the column's calculated formula, or ``None`` to remove one. Names are matched as
            Excel matches them, without regard to case.

    Returns:
        The number of cells changed.

    Raises:
        PackageError: The source is refused, or a part to rewrite is not UTF-8.
        KeyError: A sheet named in the changes does not exist.
        TypeError: A value is not a :data:`CellValue`.
        ValueError: A table or column ``calculated_formulas`` names does not exist, or a
            formula starts with ``=``; nothing is written.
    """
    styles, replace = _number_formats(source, cells or {}, limits)
    edits = {
        sheet: {
            at: _write.Edit(
                e.formula,
                _file_value(e.value),
                e.array_ref,
                e.dynamic,
                style=styles.get((sheet, at)),
            )
            for at, e in sheet_cells.items()
        }
        for sheet, sheet_cells in (cells or {}).items()
    }
    return _write.write(
        source,
        target,
        {sheet: _lookup(lookup) for sheet, lookup in (cached or {}).items()},
        edits=edits,
        fills={
            sheet: [_fill(f) for f in sheet_fills] for sheet, sheet_fills in (fills or {}).items()
        },
        translate=translate,
        recalculate=recalculate,
        drop_calc_chain=drop_calc_chain,
        full_calc_on_load=full_calc_on_load,
        limits=limits,
        replace=replace,
        calculated=calculated_formulas,
    )


def _number_formats(
    source: str | os.PathLike[str] | BinaryIO,
    cells: Mapping[str, Mapping[tuple[int, int], CellEdit]],
    limits: ReadLimits | None,
) -> tuple[dict[tuple[str, tuple[int, int]], int], dict[str, bytes]]:
    """The cell format each edit with a number format takes, and ``styles.xml`` if it changes.

    Raises:
        ValueError: A built-in format id outside 0 to 81.
    """
    wanted = {
        (sheet, at): e.number_format
        for sheet, sheet_cells in cells.items()
        for at, e in sheet_cells.items()
        if e.number_format is not None
    }
    if not wanted:
        return {}, {}
    from xlio._book import Book
    from xlio._restyle import PIVOT_PART, Change, StylesEdit, pivot_renumbered

    current: dict[tuple[str, tuple[int, int]], int] = {}
    with Book(source, limits) as book:
        rels = book.package.relationships(book.workbook_part)
        part = next(t for typ, t, ext in rels.values() if typ.endswith("/styles") and not ext)
        moves: list[tuple[int, int]] = []
        styles = StylesEdit(
            book.package.read(part), moved=lambda old, new: moves.append((old, new))
        )
        before = styles.data()
        pivots = {n: book.package.read(n) for n in book.package.names if PIVOT_PART.search(n)}
        for sheet in {s for s, _ in wanted}:
            for cell in book.cells(book.sheet(sheet)):
                if (sheet, (cell.row, cell.column)) in wanted:
                    current[sheet, (cell.row, cell.column)] = cell.style
    if not isinstance(source, (str, os.PathLike)):
        source.seek(0)
    found = {
        key: styles.cell_format(current.get(key, 0), Change(number_format=code))
        for key, code in wanted.items()
    }
    after = styles.data()
    replace = {part: after} if after != before else {}
    for name, data in pivots.items():
        made = data
        for old, new in moves:
            made = pivot_renumbered(made, old, new)
        if made != data:
            replace[name] = made
    return found, replace
