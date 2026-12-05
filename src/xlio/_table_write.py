"""Tables added to a sheet, as Excel saves them.

Private, behind the writer ``xlio.edit``'s ``Sheet`` will offer (no public name yet). What
Excel saves (capture ``add_parts``, both platforms): a part ``xl/tables/tableN.xml`` related to the
sheet and listed in the content types; its root declares the revision namespaces, ``id`` (one
past the workbook's highest), ``xr:uid``, ``name`` and ``displayName``, ``ref``, then
``totalsRowCount="1"`` or ``totalsRowShown="0"``; an ``autoFilter`` over the header and data rows;
``tableColumns`` (ids 1..n, each with an ``xr3:uid``, its name and totals-row label or function);
``tableStyleInfo``; and the sheet's ``<tableParts>`` lists it. Ids are random, as Excel makes them
when a table is added. The header cells' texts are the caller's (``columns``), as the column
names must be; formulas in file form, never parsed.
"""

from __future__ import annotations

import re
import uuid
from collections.abc import Callable, Sequence
from dataclasses import dataclass

import xlio
from xlio._clear import Box, ref_of
from xlio._edit import PackageEdit
from xlio._sheets import check_name
from xlio._tables import TableColumn, TableStyleInfo

__all__ = ["TABLE", "TableStep", "prepare"]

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


def _uid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


def _esc(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _text(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def table_xml(table_id: int, name: str, step: TableStep) -> bytes:
    """The table part Excel writes for ``step``."""
    r1, c1, r2, c2 = step.box
    head = (
        '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'mc:Ignorable="xr xr3" '
        'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
        'xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" '
        f'id="{table_id}" xr:uid="{_uid()}" name="{_esc(name)}" displayName="{_esc(name)}" '
        f'ref="{ref_of(step.box)}"'
    )
    if not step.header:
        head += ' headerRowCount="0"'
    head += ' totalsRowCount="1"' if step.totals else ' totalsRowShown="0"'
    body = ""
    if step.header:
        last = r2 - 1 if step.totals else r2
        body += f'<autoFilter ref="{ref_of((r1, c1, last, c2))}" xr:uid="{_uid()}"/>'
    body += f'<tableColumns count="{len(step.columns)}">'
    for k, column in enumerate(step.columns, 1):
        attrs = f' id="{k}" xr3:uid="{_uid()}" name="{_esc(column.name)}"'
        if step.totals and column.totals_row_label is not None:
            attrs += f' totalsRowLabel="{_esc(column.totals_row_label)}"'
        if step.totals and column.totals_row_function is not None:
            attrs += f' totalsRowFunction="{column.totals_row_function}"'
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


def prepare(
    edit: PackageEdit, book: xlio.Workbook, sheet: xlio.Sheet, part: str, steps: Sequence[TableStep]
) -> tuple[
    list[str],
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:
    """Add ``steps``' table parts to ``edit``; returns their names, the hooks and the inserts.

    Raises:
        ValueError: A table that overlaps another or a merge, columns that do not fit its width or
            repeat a name (in any case), or a name Excel refuses or the workbook holds.
    """
    from xlio._clear import parse_box

    taken = {t.name.casefold() for s in book.sheets for t in s.tables}
    taken |= {n.name.casefold() for n in book.defined_names}
    ids = [t.id for s in book.sheets for t in s.tables if t.id is not None]
    boxes = [b for t in sheet.tables if (b := parse_box(t.ref)) is not None]
    boxes += [b for m in sheet.merges if (b := parse_box(m)) is not None]
    names, rids = [], []
    for step in steps:
        r1, c1, r2, c2 = step.box
        if len(step.columns) != c2 - c1 + 1:
            raise ValueError("a table needs one column per column of its range")
        if len({c.name.casefold() for c in step.columns}) != len(step.columns):
            raise ValueError("a table's column names must differ, in any case")
        if r2 - r1 + 1 < int(step.header) + int(step.totals) + 1:
            raise ValueError("a table needs a data row")
        if any(_meets(step.box, b) for b in boxes):
            raise ValueError(f"{ref_of(step.box)} overlaps a table or a merge")
        name = step.name
        if name is None:
            n = 1
            while f"table{n}" in taken:
                n += 1
            name = f"Table{n}"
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
