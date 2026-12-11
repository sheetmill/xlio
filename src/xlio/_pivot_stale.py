"""Whether a pivot cache's source still holds what its records say.

Excel keeps the answer as a mark in the cache (``dataSourceClean``): off as a source cell changes,
on again at a refresh, on both platforms.
"""

from __future__ import annotations

import datetime
import functools
import hashlib
import itertools
import re
from collections.abc import Callable, Iterator
from contextlib import AbstractContextManager
from dataclasses import dataclass, field
from typing import Any, Literal

from xlio._clear import _column, parse_box
from xlio._pivot import CacheValue, PivotCache
from xlio._pivot_write import identity, serial
from xlio._print import _sheet_and_range
from xlio._types import local
from xlio._workbook import Sheet, Workbook

__all__ = ["NotCompared", "StaleSource", "compared", "source_digest", "source_range", "stale"]

NotCompared = Literal["no_records", "source_gone", "source_outside"]
Box = tuple[int, int, int, int]
_Row = tuple[int, dict[int, tuple[CacheValue, int]]]
_EMPTY: tuple[CacheValue, int] = (None, 0)
_SECOND = 1 / 86400
_CUT = 255


Cell = tuple[str, int, int]


@dataclass(frozen=True, slots=True)
class StaleSource:
    """A pivot cache whose source does not hold what its records say, or cannot be compared.

    Attributes:
        tables: The pivot tables on it, each its sheet's name and its own.
        resized: The source has other columns, or a refresh would read another number of records
            from it: those down to the last used cell of its own columns, and a blank one more
            where the range goes on below; of a table, every row.
        not_compared: Why the source cannot be compared: the cache was saved without its records
            (``no_records``); its sheet, table or name is not in the workbook, or is not one range
            (``source_gone``); or it is no range of this workbook but another workbook, a
            connection, several ranges or scenarios (``source_outside``). ``None``: it was
            compared, and differs.
    """

    tables: tuple[tuple[str, str], ...]
    resized: bool = False
    not_compared: NotCompared | None = None
    _cells: Callable[[], Iterator[Cell]] | None = field(default=None, repr=False, compare=False)

    def cells(self) -> Iterator[Cell]:
        """Each source cell that does not match its record: its sheet's name, row and column.

        Compared as the caller goes, row by row, so that one who only needs to know whether some
        cell counts can stop there. Nothing where ``resized`` or ``not_compared`` says why there
        are none.

        The workbook is read as it is when the first cell is asked for, the edits made since
        :meth:`Workbook.stale_pivot_caches` with it and those made later not: a cell put back by
        then is not listed, and a source that has another size by then is compared row by row as far
        as both go. The package must still be open then.

        Raises:
            ValueError: The package is closed.
            LimitError: The cache's records hold more values than ``ReadLimits.max_cells``.
            PackageError: The edited package cannot be read back.
        """
        return iter(()) if self._cells is None else self._cells()


def source_range(book: Workbook, cache: PivotCache) -> tuple[str, Box, bool] | NotCompared:
    """The sheet and the range, header row included, a cache reads now, or why there is none.

    And whether it is a table, every row of which is a record.
    """
    source = cache.source
    if source is None or source.type != "worksheet":
        return "source_outside"
    for element in book.parts.xml(cache.part).iter():
        if local(element.tag) == "worksheetSource" and any(
            local(k) == "id" for k in element.attrib
        ):
            return "source_outside"  # another workbook's
    sheets = {s.name.casefold(): s.name for s in book.sheets if s.kind == "worksheet"}
    name, sheet, ref = source.name, source.sheet, source.ref
    if name:
        for s in book.sheets:
            for t in s.tables if s.kind == "worksheet" else ():
                if t.display_name.casefold() == name.casefold():
                    box = parse_box(t.ref)
                    if box is None or not t.header_row_count:
                        return "source_gone"
                    return s.name, (box[0], box[1], box[2] - t.totals_row_count, box[3]), True
        named = [n for n in book.defined_names if n.name.casefold() == name.casefold()]
        places = {s._info.position: s.name.casefold() for s in book.sheets}
        here = None if sheet is None else sheet.casefold()
        own = [n for n in named if n.sheet is not None and places.get(n.sheet) == here]
        found = next(iter(own or [n for n in named if n.sheet is None]), None)
        if found is None:
            return "source_gone"
        sheet, ref = _sheet_and_range(found.text.strip())
    box = None if not ref else parse_box(ref) or whole_columns(ref)
    if box is None or sheet is None or sheet.casefold() not in sheets:
        return "source_gone"
    return sheets[sheet.casefold()], box, False


def whole_columns(ref: str) -> Box | None:
    """Whole columns (``A:D``) as a box."""
    m = re.fullmatch(r"\$?([A-Z]{1,3}):\$?([A-Z]{1,3})", ref.upper())
    if m is None:
        return None
    first, last = sorted((_column(m[1]), _column(m[2])))
    return 1, first, 1_048_576, last


def _key(value: CacheValue, date1904: bool) -> tuple[Any, ...]:
    """The key equal for a cell and a record that hold one value.

    A date is its serial number, which the cell holds; numbers are equal to 15 digits; texts are
    one item whatever their case, whose spelling a record does not tell.
    """
    if isinstance(value, datetime.datetime):
        return ("number", serial(value, date1904))
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return ("number", float(f"{value:.15g}"))
    return identity(value)


def _same(cell: CacheValue, record: CacheValue, date1904: bool) -> bool:
    if isinstance(record, datetime.datetime):  # written to the second
        return (isinstance(cell, (int, float)) and not isinstance(cell, bool)
                and abs(cell - serial(record, date1904)) < _SECOND)  # fmt: skip
    if isinstance(cell, str) and isinstance(record, str) and len(record) == _CUT:
        cell = cell[:_CUT]  # an older Excel's records hold a long text so far
    return _key(cell, date1904) == _key(record, date1904)


def _headed(value: CacheValue, formatted: bool, name: str, earlier: set[str]) -> bool:
    """Whether a header cell gives a field its name.

    A repeated header's field has a number after it. A number shown through a number format is taken
    as the name's: the text it shows is not computed here.
    """
    if value is None:
        return False
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if formatted:
            return True
        text = f"{value:.15g}"
    elif isinstance(value, bool):
        text = "TRUE" if value else "FALSE"
    else:
        text = str(getattr(value, "text", value))
    given, wanted = text.casefold(), name.casefold()
    return given == wanted or (
        given in earlier and wanted.startswith(given) and wanted[len(given) :].isdigit()
    )


def compared(book: Workbook, cache: PivotCache) -> tuple[bool, bool] | NotCompared:
    """Whether a cache's source differs from its records, and whether it was resized."""
    at = source_range(book, cache)
    if isinstance(at, str):
        return at
    records: Iterator[tuple[CacheValue, ...]] = cache.records()
    first = next(records, None)
    if first is None:
        return "no_records"
    name, box, table = at
    sheet = book[name]
    rows = _rows(sheet, box)
    if not _heads_match(book, cache, box, rows):
        return True, True
    return _walk(sheet, box, table, rows, itertools.chain([first], records),
                 cache.record_count, book.date1904)  # fmt: skip


def differing(book: Workbook, cache: PivotCache) -> Iterator[Cell]:
    """Each source cell that differs from its record, in order, read as the caller goes."""
    at = source_range(book, cache)
    if isinstance(at, str):
        return
    name, box, _ = at
    rows = _rows(book[name], box)
    if not _heads_match(book, cache, box, rows):
        return
    for row, mine, record in _beside(box, rows, cache.records()):
        if row > box[2] or record is None:
            return
        for j, value in enumerate(record):
            column = box[1] + j
            if not _same(mine.get(column, _EMPTY)[0], value, book.date1904):
                yield name, row, column


def _heads_match(book: Workbook, cache: PivotCache, box: Box, rows: Iterator[_Row]) -> bool:
    """Whether the source has the cache's fields as its columns, its header row read."""
    top, left, _, right = box
    stored = [f for f in cache.fields if f.database_field]
    if right - left + 1 != len(stored):
        return False
    row, cells = next(rows, (0, {}))
    if row != top:
        return False
    earlier: set[str] = set()
    formats = book.styles.cell_formats
    for j, f in enumerate(stored):
        value, style = cells.get(left + j, _EMPTY)
        formatted = style < len(formats) and formats[style].number_format_id != 0
        if not _headed(value, formatted, f.name, earlier):
            return False
        earlier.add(f.name.casefold())
    return True


def _rows(sheet: Sheet, box: Box) -> Iterator[_Row]:
    """Each row of the range with cells: its values and formats by column, in file order."""
    top, left, bottom, right = box
    inside = (c for c in sheet._read(False) if top <= c.row <= bottom and left <= c.column <= right)
    for row, cells in itertools.groupby(inside, key=lambda c: c.row):
        yield row, {c.column: (c.value, c.style) for c in cells}


def _beside(
    box: Box, rows: Iterator[_Row], records: Iterator[tuple[CacheValue, ...]]
) -> Iterator[tuple[int, dict[int, tuple[CacheValue, int]], tuple[CacheValue, ...] | None]]:
    """Each row below the header with its cells and its record: ``None`` past the last one.

    Every record has its row; past them, only the rows with cells come.
    """
    row, held = box[0], next(rows, None)
    for record in records:
        row += 1
        mine: dict[int, tuple[CacheValue, int]] = {}
        if held is not None and held[0] == row:
            mine, held = held[1], next(rows, None)
        yield row, mine, record
    while held is not None:
        yield held[0], held[1], None
        held = next(rows, None)


def _walk(
    sheet: Sheet,
    box: Box,
    table: bool,
    rows: Iterator[_Row],
    records: Iterator[tuple[CacheValue, ...]],
    known: int | None,
    date1904: bool,
) -> tuple[bool, bool]:
    """Whether a value differs, and whether a refresh would read another number of records.

    Blank records and blank rows at the end are alike, whatever their number. Otherwise a range
    gives the records down to the last used cell of its own columns, a formatted empty one
    included, and a blank one where it goes on below; a table gives every row. ``known``: how many
    records the cache says it has.
    """
    top, left, bottom, right = box
    height = bottom - top
    differs, count, told, valued = False, 0, 0, 0  # the last record and row that hold a value
    formatted: list[tuple[int, dict[int, int]]] = []  # the rows of formatted empty cells below it
    for row, mine, record in _beside(box, rows, records):
        place = row - top
        if any(v is not None for v, _ in mine.values()):
            valued = place
            formatted.clear()
        elif mine:
            formatted.append((place, {c: s for c, (_, s) in mine.items()}))
        if record is None:
            differs = differs or valued == place
            continue
        count = place
        if any(v is not None for v in record):
            told = place
        differs = differs or not all(
            _same(mine.get(left + j, _EMPTY)[0], v, date1904) for j, v in enumerate(record)
        )
        if differs and (place > height or (table and known == height)):
            return True, place > height  # the size is settled
    if not differs or valued == told:
        return differs, False
    if table:
        return True, count != height
    own = {c: r.style or 0 for r in sheet.columns for c in range(max(r.min, left),
                                                               min(r.max, right) + 1)}  # fmt: skip
    used = valued
    for place, styles in reversed(formatted):
        row_format = sheet.rows.get(top + place)
        of_row = None if row_format is None else row_format.style
        if any(s not in (own.get(c, 0), of_row) for c, s in styles.items()):
            used = place
            break
    return True, count != min(used + 1, height)


def source_digest(book: Workbook, cache: PivotCache) -> str | None:
    """What a cache's source holds, its range with it, or ``None`` where it is no range here."""
    at = source_range(book, cache)
    if isinstance(at, str):
        return None
    name, box, _ = at
    digest = hashlib.sha256(repr(box).encode())
    for row, cells in _rows(book[name], box):
        held = [(c, repr(v)) for c, (v, _) in cells.items() if v is not None]
        if held:
            digest.update(repr((row, held)).encode())
    return digest.hexdigest()


def stale(
    book: Workbook, reread: Callable[[], AbstractContextManager[Workbook]]
) -> dict[str, StaleSource]:
    """Every pivot cache of the workbook whose source differs or cannot be compared, by part.

    ``reread`` reads the workbook again, for the cells that differ.
    """

    def cells(part: str) -> Iterator[Cell]:
        with reread() as now:
            if part in now.parts:
                yield from differing(now, now._pivot_cache(part))

    tables: dict[str, list[tuple[str, str]]] = {}
    for s in book.sheets:
        for t in s.pivot_tables if s.kind == "worksheet" else ():
            tables.setdefault(t.cache.part, []).append((s.name, t.name))
    out = {}
    for part in dict.fromkeys([*book._all_related("/pivotCacheDefinition"), *tables]):
        found = compared(book, book._pivot_cache(part))
        on = tuple(tables.get(part, ()))
        if isinstance(found, str):
            out[part] = StaleSource(on, not_compared=found)
        elif found[1]:
            out[part] = StaleSource(on, resized=True)
        elif found[0]:
            out[part] = StaleSource(on, _cells=functools.partial(cells, part))
    return out
