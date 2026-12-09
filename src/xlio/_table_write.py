"""Tables added to a sheet, as Excel saves them.

Behind ``xlio.edit.Sheet.add_table``. What Excel saves (capture ``add_parts``, both platforms): a
part ``xl/tables/tableN.xml`` related to the sheet and listed in the content types; its root
declares the revision namespaces, ``id`` (one past the workbook's highest), ``xr:uid``, ``name`` and
``displayName``, ``ref``, then ``totalsRowCount="1"`` or ``totalsRowShown="0"``; an ``autoFilter``
over the header and data rows, with the table's ``xr:uid`` (``tests/captures/windows/add_ops.tsv``:
a table Excel adds); ``tableColumns`` (ids 1..n, each with an ``xr3:uid``, its name and totals-row
label or function); ``tableStyleInfo``; and the sheet's ``<tableParts>`` lists it. Ids are random,
as Excel makes them when a table is added. The header cells' texts are the caller's (``columns``),
as the column names must be; formulas in file form, never parsed.
"""

from __future__ import annotations

import re
import uuid
from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass

import xlio
from xlio._clear import Box, ref_of
from xlio._edit import PackageEdit
from xlio._sheets import check_name
from xlio._tables import TableColumn, TableStyleInfo

__all__ = ["TABLE", "TableStep", "check_columns", "free_name", "prepare", "taken_names"]

TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"
TABLE_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
MEDIUM2 = TableStyleInfo("TableStyleMedium2", False, False, True, False)


@dataclass(frozen=True)
class TableStep:
    """A table over ``box``; ``columns`` give its columns' names (and totals) in order."""

    box: Box
    columns: Sequence[TableColumn]
    name: str | None = None
    style: TableStyleInfo | None = MEDIUM2
    header: bool = True
    totals: bool = False
    insert_row: bool = False


def _uid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


_CONTROL = re.compile(r"_x[0-9A-Fa-f]{4}_|[\x00-\x1f]")


def escape_x(text: str) -> str:
    """OOXML's ``_xHHHH_`` escape of a name, as the reader decodes it.

    A control character becomes its escape (a line break ``_x000a_``, which an attribute would
    otherwise turn into a space), and an underscore that would be read as an escape ``_x005F_``.
    """
    return _CONTROL.sub(
        lambda m: f"_x{ord(m[0]):04x}_" if len(m[0]) == 1 else "_x005F_" + m[0][1:], text
    )


def _esc(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _text(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def table_xml(table_id: int, name: str, step: TableStep) -> bytes:
    """The table part Excel writes for ``step``."""
    r1, c1, r2, c2 = step.box
    uid = _uid()  # the table's, its autoFilter's too (tests/captures/windows/add_ops.tsv)
    head = (
        '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'mc:Ignorable="xr xr3" '
        'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
        'xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" '
        f'id="{table_id}" xr:uid="{uid}" name="{_esc(name)}" displayName="{_esc(name)}" '
        f'ref="{ref_of(step.box)}"'
    )
    if not step.header:
        head += ' headerRowCount="0"'
    if step.insert_row:  # the schema's place, after headerRowCount
        head += ' insertRow="1"'
    head += ' totalsRowCount="1"' if step.totals else ' totalsRowShown="0"'
    body = ""
    if step.header:
        last = r2 - 1 if step.totals else r2
        body += f'<autoFilter ref="{ref_of((r1, c1, last, c2))}" xr:uid="{uid}"/>'
    body += f'<tableColumns count="{len(step.columns)}">'
    for k, column in enumerate(step.columns, 1):
        attrs = f' id="{k}" xr3:uid="{_uid()}" name="{_esc(escape_x(column.name))}"'
        if step.totals and column.totals_row_label is not None:
            attrs += f' totalsRowLabel="{_esc(column.totals_row_label)}"'
        if step.totals and column.totals_row_function is not None:
            attrs += f' totalsRowFunction="{column.totals_row_function}"'
        # the differential formats in the schema's order, as Excel writes dataDxfId after the
        # name (capture table_calc)
        for value, attr in ((column.header_row_dxf_id, "headerRowDxfId"),
                            (column.data_dxf_id, "dataDxfId"),
                            (column.totals_row_dxf_id if step.totals else None,
                             "totalsRowDxfId")):  # fmt: skip
            if value is not None:
                attrs += f' {attr}="{value}"'
        inner = ""
        if column.calculated_formula is not None:
            formula = _text(column.calculated_formula)
            inner += f"<calculatedColumnFormula>{formula}</calculatedColumnFormula>"
        if step.totals and column.totals_row_formula is not None:
            inner += f"<totalsRowFormula>{_text(column.totals_row_formula)}</totalsRowFormula>"
        body += f"<tableColumn{attrs}>{inner}</tableColumn>" if inner else f"<tableColumn{attrs}/>"
    body += "</tableColumns>"
    if step.style is not None:
        s = step.style
        style_name = f' name="{_esc(s.name)}"' if s.name else ""
        body += (
            f'<tableStyleInfo{style_name} showFirstColumn="{int(s.show_first_column)}" '
            f'showLastColumn="{int(s.show_last_column)}" '
            f'showRowStripes="{int(s.show_row_stripes)}" '
            f'showColumnStripes="{int(s.show_column_stripes)}"/>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        + head
        + ">"
        + body
        + "</table>"
    ).encode()


def _meets(a: Box, b: Box) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


def taken_names(
    book: xlio.Workbook, edit: PackageEdit, names: Iterable[str] | None = None
) -> tuple[set[str], list[int]]:
    """The table and defined names in use (case folded), and the tables' ids.

    ``book``'s tables whose parts ``edit`` still holds, and ``names`` (the defined names, as an
    edit has them) or else ``book``'s defined names.
    """
    tables = [t for s in book.sheets for t in s.tables if edit.exists(t.part)]
    defined = names if names is not None else (n.name for n in book.defined_names)
    taken = {t.name.casefold() for t in tables} | {n.casefold() for n in defined}
    return taken, [t.id for t in tables if t.id is not None]


def free_name(taken: set[str]) -> str:
    """The first ``TableN`` not in ``taken`` (case folded)."""
    n = 1
    while f"table{n}" in taken:
        n += 1
    return f"Table{n}"


def check_columns(step: TableStep) -> None:
    """Refuse columns that do not fit ``step``'s width or repeat a name, or no data row."""
    r1, c1, r2, c2 = step.box
    if len(step.columns) != c2 - c1 + 1:
        raise ValueError("a table needs one column per column of its range")
    if len({c.name.casefold() for c in step.columns}) != len(step.columns):
        raise ValueError("a table's column names must differ, in any case")
    if r2 - r1 + 1 < int(step.header) + int(step.totals) + 1:
        raise ValueError("a table needs a data row")


def prepare(
    edit: PackageEdit,
    sheet: xlio.Sheet,
    part: str,
    steps: Sequence[TableStep],
    taken: set[str],
    ids: list[int],
) -> tuple[
    list[str],
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:
    """Add ``steps``' table parts to ``edit``; returns their names, the hooks and the inserts.

    ``taken`` and ``ids`` (from :func:`taken_names`) gain each table's name and id, so that the
    tables of several sheets are numbered in turn.

    Raises:
        ValueError: A table that overlaps another or a merge, columns that do not fit its width or
            repeat a name (in any case), or a name Excel refuses or the workbook holds.
    """
    from xlio._clear import parse_box

    boxes = [b for t in sheet.tables if edit.exists(t.part) and (b := parse_box(t.ref)) is not None]
    boxes += [b for m in sheet.merges if (b := parse_box(m)) is not None]
    names, rids = [], []
    for step in steps:
        check_columns(step)
        if any(_meets(step.box, b) for b in boxes):
            raise ValueError(f"{ref_of(step.box)} overlaps a table or a merge")
        name = step.name if step.name is not None else free_name(taken)
        check_name(name)
        if name.casefold() in taken:
            raise ValueError(f"the workbook holds a name or table {name!r}")
        table_id = max(ids, default=0) + 1
        target = edit.free_name("xl/tables/table{}.xml")
        edit.add(target, table_xml(table_id, name, step), TABLE_TYPE)
        rids.append(edit.relate(part, target, TABLE))
        taken.add(name.casefold())
        ids.append(table_id)
        boxes.append(step.box)
        names.append(name)

    def parts(prefix: bytes) -> bytes:
        return b"".join(b"<" + prefix + b'tablePart r:id="' + r.encode() + b'"/>' for r in rids)

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        inner = re.sub(rb"^<[^>]*?/>$|^<[^>]*>|</(?:[\w.-]+:)?tableParts>$", b"", element)
        inner += parts(prefix)
        n = len(re.findall(rb"<(?:[\w.-]+:)?tablePart\b", inner))
        open_tag = b"<" + prefix + b'tableParts count="%d">' % n
        return open_tag + inner + b"</" + prefix + b"tableParts>"

    def insert(prefix: bytes) -> bytes:
        return (
            b"<"
            + prefix
            + b'tableParts count="%d">' % len(rids)
            + parts(prefix)
            + (b"</" + prefix + b"tableParts>")
        )

    return names, {"tableParts": hook}, {"tableParts": (("extLst",), insert)}
