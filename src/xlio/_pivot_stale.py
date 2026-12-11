"""Whether a pivot cache's source still holds what its records say.

Excel keeps the answer as a mark in the cache (``dataSourceClean``): off as a source cell changes,
on again at a refresh, on both platforms.
"""

from __future__ import annotations

import datetime
import hashlib
import itertools
import re
from collections.abc import Iterator
from dataclasses import dataclass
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
_SECOND = 1 / 86400
_CUT = 255


@dataclass(frozen=True, slots=True)
class StaleSource:
    """A pivot cache whose source does not hold what its records say, or cannot be compared.

    Attributes:
        tables: The pivot tables on it, each its sheet's name and its own.
        cells: Each source cell that does not match its record, as its sheet's name, row and
            column; empty where ``resized`` or ``not_compared`` says why there are none.
        resized: The source has other columns or another number of rows than the records.
        not_compared: Why the source cannot be compared: the cache was saved without its records
            (``no_records``); its sheet, table or name is not in the workbook, or is not one range
            (``source_gone``); or it is no range of this workbook but another workbook, a
            connection, several ranges or scenarios (``source_outside``). ``None``: it was
            compared, and differs.
    """

    tables: tuple[tuple[str, str], ...]
    cells: tuple[tuple[str, int, int], ...] = ()
    resized: bool = False
    not_compared: NotCompared | None = None


def _relates(attribute: str) -> bool:
    return local(attribute) == "id"


def source_range(book: Workbook, cache: PivotCache) -> tuple[str, Box] | NotCompared:
    """The sheet and the range, header row included, a cache reads now, or why there is none."""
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
                    return s.name, (box[0], box[1], box[2] - t.totals_row_count, box[3])
        named = [n for n in book.defined_names if n.name.casefold() == name.casefold()]
        places = {s._info.position: s.name.casefold() for s in book.sheets}
        here = None if sheet is None else sheet.casefold()
        own = [n for n in named if n.sheet is not None and places.get(n.sheet) == here]
        found = next(iter(own or [n for n in named if n.sheet is None]), None)
        if found is None:
            return "source_gone"
        sheet, ref = _sheet_and_range(found.text.strip())
    box = None if not ref else parse_box(ref) or _columns(ref)
    if box is None or sheet is None or sheet.casefold() not in sheets:
        return "source_gone"
    return sheets[sheet.casefold()], box


def _columns(ref: str) -> Box | None:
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


def compared(
    book: Workbook, cache: PivotCache
) -> tuple[tuple[tuple[str, int, int], ...], bool] | NotCompared:
    """The source cells that differ from the records, and whether the source was resized."""
    at = source_range(book, cache)
    if isinstance(at, str):
        return at
    records: Iterator[tuple[CacheValue, ...]] = cache.records()
    first = next(records, None)
    if first is None:
        return "no_records"
    name, (top, left, bottom, right) = at
    stored = [(k, f) for k, f in enumerate(cache.fields) if f.database_field]
    if right - left + 1 != len(stored):
        return (), True
    sheet = book[name]
    rows = _rows(sheet, (top, left, bottom, right))
    heads = next(rows, (top, {}))
    if heads[0] != top:  # no header row
        return (), True
    earlier: set[str] = set()
    formats = book.styles.cell_formats
    for j, (_, f) in enumerate(stored):
        value, style = heads[1].get(left + j, (None, 0))
        formatted = style < len(formats) and formats[style].number_format_id != 0
        if not _headed(value, formatted, f.name, earlier):
            return (), True
        earlier.add(f.name.casefold())
    return _walk(name, (top, left, bottom, right), rows, itertools.chain([first], records),
                 book.date1904)  # fmt: skip


def _rows(sheet: Sheet, box: Box) -> Iterator[tuple[int, dict[int, tuple[CacheValue, int]]]]:
    """Each row of the range with cells: its values and formats by column, in file order."""
    top, left, bottom, right = box
    inside = (c for c in sheet._read(False) if top <= c.row <= bottom and left <= c.column <= right)
    for row, cells in itertools.groupby(inside, key=lambda c: c.row):
        yield row, {c.column: (c.value, c.style) for c in cells}


def _walk(
    name: str,
    box: Box,
    rows: Iterator[tuple[int, dict[int, tuple[CacheValue, int]]]],
    records: Iterator[tuple[CacheValue, ...]],
    date1904: bool,
) -> tuple[tuple[tuple[str, int, int], ...], bool]:
    """The cells that differ, each record beside its row; or a range of another height."""
    top, left, bottom, _ = box
    cells: list[tuple[str, int, int]] = []
    row, held = top, next(rows, None)
    for record in records:
        row += 1
        if row > bottom:
            return (), True
        mine: dict[int, tuple[CacheValue, int]] = {}
        if held is not None and held[0] == row:
            mine, held = held[1], next(rows, None)
        for j, value in enumerate(record):
            if not _same(mine.get(left + j, (None, 0))[0], value, date1904):
                cells.append((name, row, left + j))
    while held is not None:
        if any(v is not None for v, _ in held[1].values()):
            return (), True
        held = next(rows, None)
    return tuple(cells), False


def source_digest(book: Workbook, cache: PivotCache) -> str | None:
    """What a cache's source holds, its range with it, or ``None`` where it is no range here."""
    at = source_range(book, cache)
    if isinstance(at, str):
        return None
    name, box = at
    digest = hashlib.sha256(repr(box).encode())
    for row, cells in _rows(book[name], box):
        held = [(c, repr(v)) for c, (v, _) in cells.items() if v is not None]
        if held:
            digest.update(repr((row, held)).encode())
    return digest.hexdigest()


def stale(book: Workbook) -> dict[str, StaleSource]:
    """Every pivot cache of the workbook whose source differs or cannot be compared, by part."""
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
        elif found[0] or found[1]:
            out[part] = StaleSource(on, *found)
    return out
