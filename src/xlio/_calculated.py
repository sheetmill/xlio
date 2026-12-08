"""A table column's calculated formula, set in its table part (``patch``'s ``calculated_formulas``).

The table part is changed in place: only the column's ``<tableColumn>`` element is rewritten,
every other byte kept; ``styles.xml`` gains the column's data format at the end of its ``dxfs``.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from collections.abc import Mapping
from typing import TYPE_CHECKING, NamedTuple

from xlio._cells import unescape
from xlio._edit import PackageEdit

if TYPE_CHECKING:
    from xlio._restyle import StylesEdit


class CalculatedColumn(NamedTuple):
    """A table column's calculated formula, as Excel records one when a typed formula fills it.

    Attributes:
        formula: The formula as the file stores it in the column's ``calculatedColumnFormula``
            (no leading ``=``): the table's first data row's form, whichever row it was typed
            into (capture ``table_calc``).
        number_format: The number format of the cell the formula was typed into, which Excel
            records as the column's data format (``dataDxfId``; capture ``table_dxf``).
    """

    formula: str
    number_format: str = "General"


_TABLE_TYPE = "/table"
_COLUMN = re.compile(
    rb"<((?:[\w.-]+:)?)tableColumn\b((?:[^>\"']|\"[^\"]*\"|'[^']*')*?)(/>|>(.*?)</\1tableColumn>)",
    re.S,
)
_ELEMENT = rb"<(%s)calculatedColumnFormula\b[^>]*?(?:/>|>.*?</\1calculatedColumnFormula>)"


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def table_parts(edit: PackageEdit, sheet_parts: list[str]) -> dict[str, str]:
    """Each table's part, by its name (``displayName``) folded to lower case."""
    found: dict[str, str] = {}
    for sheet in sheet_parts:
        for _, kind, target, external in edit.relationships(sheet):
            if external or not kind.endswith(_TABLE_TYPE) or not edit.exists(target):
                continue
            root = ET.fromstring(edit.read(target))
            name = root.get("displayName") or root.get("name") or ""
            found[name.casefold()] = target
    return found


def set_formula(
    data: bytes, table: str, column: str, formula: str | None, dxf: int | None = None
) -> bytes:
    """``data``, a table part, with ``column``'s calculated formula set or removed (``None``).

    ``dxf``, where given, becomes the column's ``dataDxfId``.

    Raises:
        ValueError: The table has no such column, or the formula starts with ``=``.
    """
    if formula is not None and formula.startswith("="):
        raise ValueError(
            f"table {table!r}, column {column!r}: a formula as the file stores it, without '='"
        )
    root = ET.fromstring(data)
    names = [
        unescape(c.get("name", ""))
        for child in root
        if _local(child.tag) == "tableColumns"
        for c in child
        if _local(c.tag) == "tableColumn"
    ]
    wanted = column.casefold()
    matches = [k for k, n in enumerate(names) if n.casefold() == wanted]
    if not matches:
        raise ValueError(f"table {table!r} has no column {column!r}")
    elements = list(_COLUMN.finditer(data))
    if len(elements) != len(names):
        raise ValueError(f"table {table!r}: its columns could not be told apart")
    m = elements[matches[0]]
    prefix, attrs, inner = m[1], m[2], m[4] or b""
    if dxf is not None:
        value = b'dataDxfId="%d"' % dxf
        attrs, held = re.subn(rb"""\bdataDxfId=(?:"[^"]*"|'[^']*')""", value, attrs, count=1)
        if not held:
            attrs = attrs.rstrip() + b" " + value
    inner = re.sub(_ELEMENT % re.escape(prefix), b"", inner, count=1, flags=re.S)
    if formula is not None:
        text = formula.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        tag = prefix + b"calculatedColumnFormula"
        inner = b"<" + tag + b">" + text.encode("utf-8") + b"</" + tag + b">" + inner
    whole = b"<" + prefix + b"tableColumn" + attrs
    whole += b">" + inner + b"</" + prefix + b"tableColumn>" if inner else b"/>"
    return data[: m.start()] + whole + data[m.end() :]


def apply(
    edit: PackageEdit,
    workbook_part: str,
    sheet_parts: list[str],
    wanted: Mapping[str, Mapping[str, CalculatedColumn | None]],
    styles: StylesEdit | None = None,
    dxfs: dict[tuple[str, str, str], int] | None = None,
) -> None:
    """Set every column's calculated formula ``wanted`` names, table by table, in ``edit``.

    ``styles``, where given, is the ``styles.xml`` edit the caller writes (an ``xlio.edit``
    package's); otherwise the part is read from ``edit`` and written back to it. ``dxfs``, where
    given, holds the differential format already added to ``styles`` for a table, column and
    number format (names case folded): an edit applied again (each save of a pending edit) uses
    it rather than adding the same format again, and a format added here is recorded in it.

    Raises:
        ValueError: A table or column ``wanted`` names does not exist, a formula starts with
            ``=``, or the workbook has no styles part to hold a column's data format.
    """
    from xlio._restyle import StylesEdit, _escape  # imports the writer, which imports this

    parts = table_parts(edit, sheet_parts)
    styles_part = None
    if styles is None:
        styles_part = next(
            (t for _, typ, t, ext in edit.relationships(workbook_part)
             if typ.endswith("/styles") and not ext and edit.exists(t)),
            None,
        )  # fmt: skip
        styles = StylesEdit(edit.read(styles_part)) if styles_part is not None else None
    for table, columns in wanted.items():
        part = parts.get(table.casefold())
        if part is None:
            raise ValueError(f"no table named {table!r}")
        data = edit.read(part)
        for column, calculated in columns.items():
            if calculated is None:
                data = set_formula(data, table, column, None)
                continue
            if styles is None:
                raise ValueError("the workbook has no styles part for a column's data format")
            key = (table.casefold(), column.casefold(), calculated.number_format)
            dxf = dxfs.get(key) if dxfs is not None else None
            if dxf is None:
                number, code = styles.dxf_number_format(calculated.number_format)
                dxf = styles.add_dxf(
                    f'<dxf><numFmt numFmtId="{number}" formatCode="{_escape(code)}"/></dxf>'
                )
                if dxfs is not None:
                    dxfs[key] = dxf
            data = set_formula(data, table, column, calculated.formula, dxf)
        edit.set(part, data)
    if styles is not None and styles_part is not None:
        new = styles.data()
        if new != edit.read(styles_part):
            edit.set(styles_part, new)
