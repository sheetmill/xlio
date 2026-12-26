"""A parsed formula as the text an xlsx file stores.

A binary workbook stores a formula as tokens in reverse Polish order ([MS-XLSB] 2.5.98 for
``.xlsb``, [MS-XLS] 2.5.198 for ``.xls``). The tokens are the same in both; how wide a row is, how
a string is stored and how an array constant is laid out differ, and a :class:`Form` holds those
differences, so one :class:`Decoder` reads both. xlio opens no
``.xls`` file.

The work is bounded by the formula's own bytes: every token is read once, an operand is moved and
never copied, nothing is recursive, and no count in the file is trusted before the bytes it counts
are there.
"""

from __future__ import annotations

import struct
from collections.abc import Callable
from dataclasses import dataclass
from decimal import Decimal
from typing import Any, Protocol

from xlio._binary._functions import ARGUMENTS, FUNCTIONS, USER_DEFINED
from xlio._package import PackageError

__all__ = ["BIFF8", "BIFF12", "ERRORS", "Decoder", "Form", "Names", "UnreadError", "constant",
           "letters"]  # fmt: skip

MAX_TOKENS = 16_384
"""The most bytes of tokens a formula has ([MS-XLSB] 2.5.98.4: ``cce``)."""
MAX_TEXT = 1 << 16
"""The longest text a formula is given. Excel takes 8,192 characters typed; the text a file stores
is longer by its functions' prefixes."""

ERRORS = {
    0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?",
    0x24: "#NUM!", 0x2A: "#N/A", 0x2B: "#GETTING_DATA",
}  # fmt: skip
"""An error's code and its text ([MS-XLSB] 2.5.98.2)."""

_BINARY = {
    0x03: "+", 0x04: "-", 0x05: "*", 0x06: "/", 0x07: "^", 0x08: "&", 0x09: "<", 0x0A: "<=",
    0x0B: "=", 0x0C: ">=", 0x0D: ">", 0x0E: "<>", 0x0F: " ", 0x10: ",", 0x11: ":",
}  # fmt: skip
_ROWS_OF_TABLE: dict[int, tuple[str, ...]] = {
    0x00: (), 0x01: ("#All",), 0x02: ("#Headers",), 0x04: ("#Data",),
    0x06: ("#Headers", "#Data"), 0x08: ("#Totals",), 0x0C: ("#Data", "#Totals"),
    0x10: ("#This Row",),
}  # fmt: skip
_COLUMN_RELATIVE = 0x4000
_ROW_RELATIVE = 0x8000
_COLUMN = 0x3FFF
_WHOLE = 1e15  # a whole number below it is written with all its digits
_MOST_DIGITS = 21
_PREFIX = "_xlfn."

_Node = Any  # a str, or a list of nodes read one after the other
_Base = tuple[int, int] | None


class UnreadError(Exception):
    """A formula xlio does not turn into text: its tokens are sound, and it says what they use."""


@dataclass(frozen=True, slots=True)
class Form:
    """How one of the formats lays out what the tokens share.

    Attributes:
        last_row: The sheet's last row, 0-based.
        last_column: The sheet's last column, 0-based.
        cell: A reference to a cell: its row, its column and flags.
        area: A reference to an area: its rows, then its columns.
        wide: Strings are UTF-16 behind a 16-bit count, and an array constant's rows and columns
            are 32-bit counts; else a string's bytes are 8 or 16 bits wide, as a flag says.
        array_token: The bytes an array constant takes among the tokens.
        list_count: The count before the areas of a union kept with its formula.
        list_area: The bytes of one such area.
    """

    last_row: int
    last_column: int
    cell: struct.Struct
    area: struct.Struct
    wide: bool
    array_token: int
    list_count: struct.Struct
    list_area: int


BIFF12 = Form(
    1_048_575, 16_383, struct.Struct("<IH"), struct.Struct("<IIHH"), True, 14, struct.Struct("<I"),
    16,
)  # fmt: skip
"""An ``.xlsb`` file's."""
BIFF8 = Form(
    65_535, 255, struct.Struct("<HH"), struct.Struct("<HHHH"), False, 7, struct.Struct("<H"), 8
)
"""An ``.xls`` file's."""

_U8 = struct.Struct("<B")
_U16 = struct.Struct("<H")
_F64 = struct.Struct("<d")
_CALL = struct.Struct("<BH")
_NAME = struct.Struct("<I")
_NAME_ELSEWHERE = struct.Struct("<HI")
_TABLE = struct.Struct("<HHIHH")
_ATTRIBUTE = struct.Struct("<BH")


class Names(Protocol):
    """What a formula refers to by number, as the workbook holds it."""

    def sheets(self, link: int) -> str:
        """The sheets of a reference, with its ``!``; ``#REF!`` for sheets no longer there."""

    def name(self, index: int, sheet: int | None) -> str:
        """The defined name ``index`` (1-based), as a formula on ``sheet`` writes it."""

    def name_elsewhere(self, link: int, index: int, sheet: int | None) -> str:
        """The name ``index`` (1-based) of what ``link`` leads to."""

    def pivot_name(self, index: int) -> str:
        """A field or an item, in a formula of a pivot table's."""

    def table(self, number: int) -> tuple[str, tuple[str, ...]]:
        """The name and the columns of the table with that id."""


def letters(column: int) -> str:
    """A 0-based column's letters."""
    out = ""
    column += 1
    while column:
        column, rest = divmod(column - 1, 26)
        out = chr(65 + rest) + out
    return out


def constant(value: float) -> str:
    """A constant as Excel writes it (capture ``binary_twins``, its ``constants``).

    In digits while they take 21 characters, the sign not counted; else with an exponent of two
    digits or more (``1.5E-09``).
    """
    if value != value or value in (float("inf"), float("-inf")):
        raise UnreadError("a number that is not finite")
    if value == int(value) and abs(value) < _WHOLE:
        return str(int(value))
    sign = "-" if value < 0 else ""
    number = Decimal(repr(abs(value))).normalize()
    text = format(number, "f")
    if len(text) <= _MOST_DIGITS:
        return sign + text
    _, digits, _ = number.as_tuple()
    head = str(digits[0]) + ("." if len(digits) > 1 else "") + "".join(map(str, digits[1:]))
    return f"{sign}{head}E{number.adjusted():+03d}"


def _string(text: str) -> str:
    return '"' + text.replace('"', '""') + '"'


def _column_name(name: str) -> str:
    """A table column's name between brackets, its special characters behind a ``'``."""
    return "".join("'" + ch if ch in "[]#'" else ch for ch in name)


class Decoder:
    """Turns tokens into text, for one format and one workbook."""

    def __init__(self, form: Form, names: Names) -> None:
        self.form = form
        self.names = names

    def text(
        self,
        tokens: bytes,
        extra: bytes = b"",
        *,
        sheet: int | None = None,
        base: _Base = None,
        elsewhere: _Base = None,
    ) -> str:
        """The formula's text, without ``=``.

        Args:
            tokens: The formula's tokens.
            extra: The data that goes with some of them (array constants).
            sheet: The place among the workbook's sheets of the one the formula stands on.
            base: The cell, 0-based, that a shared formula's relative references count from.
            elsewhere: The cell its relative references to other sheets count from: A1 for a
                defined name's, the base for a rule's; ``None`` where they are not counted.

        Raises:
            PackageError: The tokens are damaged.
            UnreadError: They use something xlio does not read.
        """
        if not 0 < len(tokens) <= MAX_TOKENS:
            raise PackageError(f"a formula of {len(tokens)} bytes")
        try:
            return self._text(tokens, extra, sheet, base, elsewhere)
        except (struct.error, IndexError, UnicodeDecodeError):
            raise PackageError("a formula shorter than what it holds") from None

    def _text(
        self, tokens: bytes, extra: bytes, sheet: int | None, base: _Base, elsewhere: _Base
    ) -> str:
        form = self.form
        stack: list[_Node] = []
        at = used = size = 0
        end = len(tokens)
        before = opening = closing = ""  # spaces and line breaks waiting for their token

        def push(node: _Node, length: int) -> None:
            nonlocal before, size
            size += length + len(before)
            if size > MAX_TEXT:
                raise PackageError(f"a formula of more than {MAX_TEXT} characters")
            if before:
                node = [before, node]
                before = ""
            stack.append(node)

        while at < end:
            token = tokens[at]
            at += 1
            kind = token if token < 0x20 else (token & 0x1F) | 0x20  # the operand class left out
            if kind == 0x24:  # a cell
                row, column = form.cell.unpack_from(tokens, at)
                at += form.cell.size
                text = self._cell(row, column, None)
                push(text, len(text))
            elif kind == 0x25:  # an area
                text = self._area(form.area.unpack_from(tokens, at), None)
                at += form.area.size
                push(text, len(text))
            elif token in _BINARY:
                sign = before + _BINARY[token]
                before = ""
                right, left = stack.pop(), stack.pop()
                push([left, sign, right], len(sign))
            elif token == 0x1E:  # a whole number
                text = str(_U16.unpack_from(tokens, at)[0])
                at += 2
                push(text, len(text))
            elif token == 0x1F:
                text = constant(_F64.unpack_from(tokens, at)[0])
                at += 8
                push(text, len(text))
            elif kind in (0x21, 0x22):  # a function of a fixed count of arguments, or of any
                if kind == 0x21:
                    number = _U16.unpack_from(tokens, at)[0]
                    at += 2
                    if number not in ARGUMENTS:
                        raise PackageError(f"a call to function {number} without its count")
                    count = ARGUMENTS[number]
                else:
                    count, number = _CALL.unpack_from(tokens, at)
                    at += 3
                    if number & 0x8000:
                        raise UnreadError("a command of the macro language")
                if count > len(stack):
                    raise IndexError
                given = stack[len(stack) - count :]
                del stack[len(stack) - count :]
                if number == USER_DEFINED:
                    called: _Node = _known(given.pop(0))
                    length = 2 + len(given)
                elif number in FUNCTIONS:
                    called = FUNCTIONS[number]
                    length = 2 + len(given) + len(called)
                else:
                    raise PackageError(f"a call to function {number}, which there is not")
                node: list[_Node] = [called, "("]
                for k, argument in enumerate(given):
                    if k:
                        node.append(",")
                    node.append(argument)
                node.append(closing + ")")
                length += len(closing)
                closing = ""
                push(node, length)
            elif token == 0x17:
                text, at = self._stored(tokens, at, short=True)
                text = _string(text)
                push(text, len(text))
            elif token == 0x19:
                flags, value = _ATTRIBUTE.unpack_from(tokens, at)
                at += 3
                if flags & 0x04:  # CHOOSE's offsets
                    at += 2 * (value + 1)
                    if at > end:
                        raise IndexError
                elif flags & 0x10:
                    push(["SUM(", stack.pop(), closing + ")"], 5 + len(closing))
                    closing = ""
                elif flags & 0x40:
                    space = ("\n" if value & 1 else " ") * (value >> 8)
                    where = value & 0xFF
                    if where in (2, 3):
                        opening += space
                    elif where in (4, 5):
                        closing += space
                    elif where in (0, 1, 6):
                        before += space
                    else:
                        raise UnreadError(f"spaces of kind {where}")
                    if len(before) + len(opening) + len(closing) > MAX_TEXT:
                        raise PackageError(f"a formula of more than {MAX_TEXT} characters")
                # the others (IF's, IFERROR's and GOTO's offsets, "volatile") show nothing
            elif token == 0x15:
                push([opening + "(", stack.pop(), closing + ")"], len(opening) + len(closing) + 2)
                opening = closing = ""
            elif token in (0x12, 0x13):
                push(["+" if token == 0x12 else "-", stack.pop()], 1)
            elif token == 0x14:
                sign = before + "%"
                before = ""
                push([stack.pop(), sign], len(sign))
            elif token == 0x16:  # an argument left out
                push("", 0)
            elif token == 0x1C:
                code = tokens[at]
                at += 1
                if code not in ERRORS:
                    raise UnreadError(f"error {code}")
                push(ERRORS[code], len(ERRORS[code]))
            elif token == 0x1D:
                text = "TRUE" if tokens[at] else "FALSE"
                at += 1
                push(text, len(text))
            elif kind == 0x23:
                index = _NAME.unpack_from(tokens, at)[0]
                at += 4
                text = self.names.name(index, sheet)
                push(text, len(text))
            elif kind in (0x2C, 0x2D):  # a cell or an area counted from the formula's own cell
                if base is None:
                    raise PackageError("a relative reference in a formula of one cell")
                if kind == 0x2C:
                    row, column = form.cell.unpack_from(tokens, at)
                    at += form.cell.size
                    text = self._cell(row, column, base)
                else:
                    text = self._area(form.area.unpack_from(tokens, at), base)
                    at += form.area.size
                push(text, len(text))
            elif kind in (0x3A, 0x3B, 0x3C, 0x3D):  # the same, on other sheets
                where_to = self.names.sheets(_U16.unpack_from(tokens, at)[0])
                at += 2
                if kind == 0x3A:
                    row, column = form.cell.unpack_from(tokens, at)
                    text = where_to + self._cell(row, column, elsewhere)
                elif kind == 0x3B:
                    text = where_to + self._area(form.area.unpack_from(tokens, at), elsewhere)
                else:
                    text = where_to + "#REF!"
                at += form.cell.size if kind in (0x3A, 0x3C) else form.area.size
                push(text, len(text))
            elif kind in (0x2A, 0x2B):  # a cell or an area no longer there
                at += form.cell.size if kind == 0x2A else form.area.size
                push("#REF!", 5)
            elif kind == 0x39:
                link, index = _NAME_ELSEWHERE.unpack_from(tokens, at)
                at += 6
                text = self.names.name_elsewhere(link, index, sheet)
                push(text, len(text))
            elif kind == 0x20:
                at += form.array_token
                text, used = self._array(extra, used)
                push(text, len(text))
            elif kind == 0x26:  # a union or an intersection, whose tokens follow; its areas
                at += 6
                count = form.list_count.unpack_from(extra, used)[0]
                used += form.list_count.size + count * form.list_area
                if used > len(extra):
                    raise IndexError
            elif kind in (0x27, 0x28):
                at += 6
            elif kind == 0x29:
                at += 2
            elif token == 0x18:
                at += 1
                if tokens[at - 1] == 0x1D:  # a pivot formula's field or item
                    text = self.names.pivot_name(_NAME.unpack_from(tokens, at)[0])
                    at += 4
                    push(text, len(text))
                    continue
                if tokens[at - 1] != 0x19 or not form.wide:
                    raise UnreadError(f"token 18 {tokens[at - 1]:02x}")
                text = self._table(_TABLE.unpack_from(tokens, at))
                at += _TABLE.size
                push(text, len(text))
            elif token in (0x01, 0x02):
                raise PackageError("a formula that points to another among other tokens")
            else:
                raise PackageError(f"token {token:02x}, which there is not")
            if at > end:
                raise IndexError
        if len(stack) != 1:
            raise PackageError(f"a formula that leaves {len(stack)} operands")
        return _joined(stack.pop())

    def _row(self, row: int, flags: int, base: _Base) -> str:
        """A row; a relative one is an offset where there is a ``base``."""
        last = self.form.last_row
        if not flags & _ROW_RELATIVE:
            sign = "$"
        else:
            sign = ""
            if base is not None:
                row = (base[0] + row) % (last + 1)
        if row > last:
            raise PackageError("a reference off the sheet")
        return f"{sign}{row + 1}"

    def _column(self, column: int, base: _Base) -> str:
        """A column with its flags, likewise."""
        last = self.form.last_column
        place = column & _COLUMN
        if not column & _COLUMN_RELATIVE:
            sign = "$"
        else:
            sign = ""
            if base is not None:
                place = (base[1] + place) % (last + 1)
        if place > last:
            raise PackageError("a reference off the sheet")
        return sign + letters(place)

    def _cell(self, row: int, column: int, base: _Base) -> str:
        return self._column(column, base) + self._row(row, column, base)

    def _area(self, area: tuple[int, int, int, int], base: _Base) -> str:
        """An area; every column of some rows is those rows, and the other way round.

        Excel writes it so whatever the area was typed as (``A1:A1048576`` as ``A:A``). A part
        counted from a cell (``base``) is an offset, which says nothing of where it leads.
        """
        first, last, left, right = area
        top, bottom = self._row(first, left, base), self._row(last, right, base)
        flags = 0 if base is None else left | right
        every_column = not left & _COLUMN and right & _COLUMN == self.form.last_column
        if every_column and not flags & _COLUMN_RELATIVE:
            return f"{top}:{bottom}"
        start, stop = self._column(left, base), self._column(right, base)
        if first == 0 and last == self.form.last_row and not flags & _ROW_RELATIVE:
            return f"{start}:{stop}"
        return f"{start}{top}:{stop}{bottom}"

    def _stored(self, data: bytes, at: int, *, short: bool) -> tuple[str, int]:
        """A string among the tokens (``short``) or in an array constant, and where it ends."""
        if self.form.wide:
            count = _U16.unpack_from(data, at)[0]
            at += 2
            width = 2
        else:
            count = (_U8 if short else _U16).unpack_from(data, at)[0]
            at += 1 if short else 2
            width = 2 if data[at] & 1 else 1
            at += 1
        end = at + width * count
        if end > len(data):
            raise IndexError
        if width == 1:
            return data[at:end].decode("latin-1"), end
        return data[at:end].decode("utf-16-le", "surrogatepass"), end

    def _array(self, data: bytes, at: int) -> tuple[str, int]:
        """An array constant and where its data ends."""
        if self.form.wide:
            rows, columns = struct.unpack_from("<II", data, at)
            at += 8
            smallest = 2  # an item's kind and a byte
        else:
            last_column, last_row = _CALL.unpack_from(data, at)
            rows, columns = last_row + 1, last_column + 1
            at += 3
            smallest = 4
        if not rows or not columns or rows * columns * smallest > len(data) - at:
            raise IndexError
        read = self._item_wide if self.form.wide else self._item
        out: list[str] = []
        size = 0
        for row in range(rows):
            for column in range(columns):
                text, at = read(data, at)
                out.append("{" if not (row or column) else "," if column else ";")
                out.append(text)
                size += len(text) + 1
                if size > MAX_TEXT:
                    raise PackageError(f"a formula of more than {MAX_TEXT} characters")
        out.append("}")
        return "".join(out), at

    def _item_wide(self, data: bytes, at: int) -> tuple[str, int]:
        kind = data[at]
        at += 1
        if kind == 0:
            return constant(_F64.unpack_from(data, at)[0]), at + 8
        if kind == 1:
            text, at = self._stored(data, at, short=False)
            return _string(text), at
        if kind == 2:
            return "TRUE" if data[at] else "FALSE", at + 1
        if kind == 4:
            if data[at] not in ERRORS:
                raise UnreadError(f"error {data[at]}")
            return ERRORS[data[at]], at + 4
        raise PackageError(f"an array constant's item of kind {kind}")

    def _item(self, data: bytes, at: int) -> tuple[str, int]:
        kind = data[at]
        at += 1
        if kind == 1:
            return constant(_F64.unpack_from(data, at)[0]), at + 8
        if kind == 2:
            text, at = self._stored(data, at, short=False)
            return _string(text), at
        if kind == 4:
            return "TRUE" if data[at] else "FALSE", at + 8
        if kind == 0x10:
            if data[at] not in ERRORS:
                raise UnreadError(f"error {data[at]}")
            return ERRORS[data[at]], at + 8
        if kind == 0:
            return "", at + 8
        raise PackageError(f"an array constant's item of kind {kind}")

    def _table(self, fields: tuple[int, ...]) -> str:
        """A table reference: ``Table1[[#This Row],[Column]]``."""
        _, flags, number, first, last = fields
        if flags & 0x1000:
            return "#REF!"
        if flags & 0x2000:
            raise UnreadError("a table of another workbook")
        shown = flags & 0x03
        rows = _ROWS_OF_TABLE.get(flags >> 2 & 0x1F)
        if rows is None or shown == 3:
            raise PackageError("a table reference to rows or columns there are not")
        name, columns = self.names.table(number)
        items = [f"[{r}]" for r in rows]
        if shown:
            chosen = [first] if shown == 1 else [first, last]
            if max(chosen) >= len(columns):
                raise PackageError(f"a table reference past the columns of {name!r}")
            wanted = [f"[{_column_name(columns[c])}]" for c in chosen]
            items.append(":".join(wanted))
        if not items:
            return f"{name}[]"
        if len(items) == 1 and shown != 2:
            return name + items[0]
        inner = (", " if flags & 0x0100 else ",").join(items)
        return f"{name}[ {inner} ]" if flags & 0x0080 else f"{name}[{inner}]"


def _known(called: _Node) -> _Node:
    """A function called by name: without the prefix where the format has it by number.

    ``.xls`` files name every function newer than theirs so, IFERROR among them.
    """
    if isinstance(called, str) and called.startswith(_PREFIX):
        plain = called[len(_PREFIX) :]
        if plain in _BY_NAME:
            return plain
    return called


_BY_NAME = frozenset(FUNCTIONS.values())


def _joined(node: _Node) -> str:
    if isinstance(node, str):
        return node
    out: list[str] = []
    waiting = [node]
    take: Callable[[], _Node] = waiting.pop
    while waiting:
        node = take()
        if isinstance(node, str):
            out.append(node)
        else:
            waiting.extend(reversed(node))
    return "".join(out)
