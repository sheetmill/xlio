"""Error values: the text Excel shows and the ``ERROR.TYPE`` it gives, as one pair."""

from __future__ import annotations

from typing import ClassVar, NoReturn, final

# The usual ERROR.TYPE of each text Excel shows for an error (capture error_kinds, on both
# platforms): what the text gives written in a cell's <v> (the classic codes and #GETTING_DATA)
# or as a CSV field (the others). A file may give a text another number.
_USUAL = {
    "#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5, "#NUM!": 6, "#N/A": 7,
    "#GETTING_DATA": 8, "#SPILL!": 9, "#CONNECT!": 10, "#BLOCKED!": 11, "#UNKNOWN!": 12,
    "#FIELD!": 13, "#CALC!": 14, "#BUSY!": 16, "#PYTHON!": 19, "#TIMEOUT!": 20,
}  # fmt: skip


@final
class ErrorCode:
    """An error value: the text Excel shows and the number ``ERROR.TYPE`` gives for it.

    Cells read the pair Excel holds while the workbook is open (capture ``error_kinds``, the
    same on both platforms).

    One text can stand for more than one error: a rich value of ``errorType`` 14 shows
    ``#CALC!`` with ``ERROR.TYPE`` 15, where a computed ``#CALC!`` gives 14 (a ``FILTER`` with
    no match, capture ``errors``). The constants are the usual pair of each text, as a CSV
    field or a cell's ``<v>`` gives it, except that ``#BUSY!`` written in a ``<v>`` gives 0,
    ``ErrorCode("#BUSY!", 0)``, not ``BUSY``'s 16. Other pairs are made with the constructor,
    ``ErrorCode("#CALC!", 15)``.

    An ``ErrorCode`` is immutable and hashable. It equals only an ``ErrorCode`` with the same
    pair, never its text (``ErrorCode.NA == "#N/A"`` is false; compare ``str(value)`` for the
    text). ``str()`` gives the text; ``repr()`` names the constant (``ErrorCode.NA``) or shows
    the pair (``ErrorCode('#CALC!', 15)``).

    Args:
        text: One of the texts Excel shows for an error, as the constants hold them.
        error_type: Its ``ERROR.TYPE``, a non-negative ``int``; omitted, the usual one.

    Raises:
        ValueError: ``text`` is not one of the constants' texts (``#EXTERNAL!`` is not: no
            form of it has been seen to be an error), or ``error_type`` is not a non-negative
            ``int`` (a ``bool`` is not).

    Attributes:
        text: The text Excel shows (``"#N/A"``).
        error_type: The number ``ERROR.TYPE`` gives (7).
    """

    __slots__ = ("error_type", "text")
    text: str
    error_type: int

    NULL: ClassVar[ErrorCode]
    """``#NULL!``, 1."""
    DIV0: ClassVar[ErrorCode]
    """``#DIV/0!``, 2."""
    VALUE: ClassVar[ErrorCode]
    """``#VALUE!``, 3. A file's rich value of ``errorType`` 2 reads as this; one of an
    ``errorType`` Excel shows as ``#VALUE!`` with another number reads as that pair:
    ``ErrorCode("#VALUE!", 17)`` for 16, and ``ErrorCode("#VALUE!", 1)`` for 0, 1, 5, 20, 22
    to 25 and an ``errorType`` past 25, negative or not an integer (capture ``error_kinds``,
    both platforms)."""
    REF: ClassVar[ErrorCode]
    """``#REF!``, 4 (rich value ``errorType`` 3)."""
    NAME: ClassVar[ErrorCode]
    """``#NAME?``, 5 (rich value ``errorType`` 4)."""
    NUM: ClassVar[ErrorCode]
    """``#NUM!``, 6."""
    NA: ClassVar[ErrorCode]
    """``#N/A``, 7 (rich value ``errorType`` 6)."""
    GETTING_DATA: ClassVar[ErrorCode]
    """``#GETTING_DATA``, 8. Excel reads it as written, in a cell's ``<v>`` or as a CSV field
    (captures ``errors`` and ``csv_errors``); when it saves the file it writes it as ``#N/A``."""
    SPILL: ClassVar[ErrorCode]
    """``#SPILL!``, 9 (rich value ``errorType`` 8)."""
    CONNECT: ClassVar[ErrorCode]
    """``#CONNECT!``, 10 (rich value ``errorType`` 9)."""
    BLOCKED: ClassVar[ErrorCode]
    """``#BLOCKED!``, 11 (rich value ``errorType`` 10)."""
    UNKNOWN: ClassVar[ErrorCode]
    """``#UNKNOWN!``, 12 (rich value ``errorType`` 11). A rich value of ``errorType`` 18 with
    a ``subType`` other than 1 shows this text with 19: ``ErrorCode("#UNKNOWN!", 19)``."""
    FIELD: ClassVar[ErrorCode]
    """``#FIELD!``, 13 (rich value ``errorType`` 12)."""
    CALC: ClassVar[ErrorCode]
    """``#CALC!``, 14 (rich value ``errorType`` 13). A rich value of ``errorType`` 14 shows
    this text with 15: ``ErrorCode("#CALC!", 15)``."""
    BUSY: ClassVar[ErrorCode]
    """``#BUSY!``, 16 (rich value ``errorType`` 15, or a CSV field). ``#BUSY!`` written as
    text in a cell's ``<v>`` gives 0: ``ErrorCode("#BUSY!", 0)``."""
    PYTHON: ClassVar[ErrorCode]
    """``#PYTHON!``, 19 (rich value ``errorType`` 18 with ``subType`` 1; capture
    ``errors_saved``)."""
    TIMEOUT: ClassVar[ErrorCode]
    """``#TIMEOUT!``, 20 (rich value ``errorType`` 19)."""

    def __init__(self, text: str, error_type: int | None = None) -> None:
        if not isinstance(text, str) or text not in _USUAL:
            raise ValueError(f"not an error Excel shows: {text!r}")
        if error_type is None:
            error_type = _USUAL[text]
        elif isinstance(error_type, bool) or not isinstance(error_type, int) or error_type < 0:
            raise ValueError(f"ERROR.TYPE is a non-negative int, not {error_type!r}")
        object.__setattr__(self, "text", text)
        object.__setattr__(self, "error_type", int(error_type))

    def __setattr__(self, name: str, value: object) -> NoReturn:
        raise AttributeError(f"ErrorCode is immutable: cannot set {name}")

    def __delattr__(self, name: str) -> NoReturn:
        raise AttributeError(f"ErrorCode is immutable: cannot delete {name}")

    def __eq__(self, other: object) -> bool:
        if not isinstance(other, ErrorCode):
            return NotImplemented
        return self.text == other.text and self.error_type == other.error_type

    def __hash__(self) -> int:
        return hash((self.text, self.error_type))

    def __str__(self) -> str:
        return self.text

    def __repr__(self) -> str:
        name = _NAMES.get((self.text, self.error_type))
        if name is not None:
            return f"ErrorCode.{name}"
        return f"ErrorCode({self.text!r}, {self.error_type!r})"

    def __reduce__(self) -> tuple[type[ErrorCode], tuple[str, int]]:
        return ErrorCode, (self.text, self.error_type)


_CONSTANTS = {
    "NULL": "#NULL!", "DIV0": "#DIV/0!", "VALUE": "#VALUE!", "REF": "#REF!", "NAME": "#NAME?",
    "NUM": "#NUM!", "NA": "#N/A", "GETTING_DATA": "#GETTING_DATA", "SPILL": "#SPILL!",
    "CONNECT": "#CONNECT!", "BLOCKED": "#BLOCKED!", "UNKNOWN": "#UNKNOWN!", "FIELD": "#FIELD!",
    "CALC": "#CALC!", "BUSY": "#BUSY!", "PYTHON": "#PYTHON!", "TIMEOUT": "#TIMEOUT!",
}  # fmt: skip
_NAMES = {(text, _USUAL[text]): name for name, text in _CONSTANTS.items()}
for _name, _text in _CONSTANTS.items():
    setattr(ErrorCode, _name, ErrorCode(_text))
del _name, _text

USUAL: dict[str, ErrorCode] = {text: ErrorCode(text) for text in _USUAL}
"""Each error text → its usual pair: how a CSV field reads (capture ``error_kinds`` for the
newer codes, ``#GETTING_DATA``, ``#N/A`` and ``#DIV/0!``)."""

STORED: dict[str, ErrorCode] = {**USUAL, "#BUSY!": ErrorCode("#BUSY!", 0)}
"""Each error text → the error a cell's ``<v>`` holding it reads as, while the workbook is open:
the usual pair, but for ``#BUSY!``, whose ``ERROR.TYPE`` is then 0 (capture ``error_kinds``, on
both platforms). Excel refuses a file with a code written there other than the seven classic
ones, ``#GETTING_DATA`` and ``#BUSY!`` (capture ``errors``)."""
