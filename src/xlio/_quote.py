"""A sheet's name as Excel writes it before a ``!``."""

from __future__ import annotations

import re

__all__ = ["quoted", "stands_plain"]

_PLAIN = re.compile(r"[^\W\d][\w.]*|\\[\w.]*")
_A1 = re.compile(r"([A-Za-z]{1,3})(\d+)")
_R1C1 = re.compile(r"[Rr]\d*(?:[Cc]\d*)?|[Cc]\d*")
_LAST_ROW = 1_048_576
_LAST_COLUMN = 16_384


def _column(letters: str) -> int:
    value = 0
    for ch in letters.upper():
        value = value * 26 + ord(ch) - 64
    return value


def stands_plain(sheet: str) -> bool:
    r"""Whether the name needs no quotes.

    It starts with a letter (any script's) or ``_``, holds only letters, digits, ``_`` and ``.``,
    and is no cell reference in A1 or R1C1 form (capture ``name_titles``, both platforms: quoted
    are ``Other sheet``, ``O'Neil``, ``1st``, ``A1``, ``R2C3``, ``Tab-x``; plain ``Ünïcode``,
    ``_under``, ``a.b``) and neither ``TRUE`` nor ``FALSE``, in any case (capture ``binary_twins``).
    A leading ``\`` is taken as plain, as a defined name may start with one; not captured.
    """
    if _PLAIN.fullmatch(sheet) is None or _R1C1.fullmatch(sheet) is not None:
        return False
    if sheet.upper() in ("TRUE", "FALSE"):
        return False
    a1 = _A1.fullmatch(sheet)
    return a1 is None or not (_column(a1[1]) <= _LAST_COLUMN and 1 <= int(a1[2]) <= _LAST_ROW)


def quoted(sheet: str) -> str:
    """The name, in quotes with a quote in it doubled where it does not stand plain."""
    return sheet if stands_plain(sheet) else "'" + sheet.replace("'", "''") + "'"
