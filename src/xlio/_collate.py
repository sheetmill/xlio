"""Excel's order of values in a slicer: text in each platform's order, for what xlio sorts itself.

The orders of text are xlrecalc's, from its captures ``collate_chars``, ``collate_words`` and
``modern`` (https://github.com/sheetmill/xlrecalc/tree/main/tests/captures), where every comparison
of text is tested; a character they leave out sorts after the others, by code point.
"""

from __future__ import annotations

import datetime
import unicodedata
from collections.abc import Sequence
from typing import Any

from xlio._errors import ErrorCode

_MAC = " _-,;:!¡?¿.'\"«»()[]{}§¶@*/\\&#%`^+<=>|~$0123456789aæbcdðefghijklmnoøœpqrstuvwxyzþμ"
_MAC_WEIGHTS = {c: i for i, c in enumerate(_MAC, 1)}
_MAC_WEIGHTS |= {"ª": _MAC_WEIGHTS["a"], "º": _MAC_WEIGHTS["o"]}
_WINDOWS = ' !"#$%&()*,./:;?@[\\]^_`{|}~¡¿+<=>«»§μ¶0123456789abcdefghijklmnopqrstuvwxyz'
_WINDOWS_WEIGHTS = {c: i for i, c in enumerate(_WINDOWS, 1)}
_SPECIAL = {"'": 0, "-": 1}  # on Windows they count only between texts otherwise equal
_EXPAND = {"æ": "ae", "œ": "oe", "þ": "th"}
_MARKED = {"ª": ("a", 1), "º": ("o", 1), "ð": ("d", 9), "ø": ("o", 9)}


def _weight(weights: dict[str, int], c: str) -> int:
    found = weights.get(c)
    if found is not None:
        return found
    code = ord(c)
    return code - 0x20 if code < 0x20 else len(_MAC) + 1 + code


def _mac(text: str) -> tuple[Any, ...]:
    bases, accents = [], []
    for c in unicodedata.normalize("NFD", text):
        if unicodedata.combining(c):
            accents.append(ord(c))
        else:
            bases.append(_weight(_MAC_WEIGHTS, c))
    return bases, accents


def _windows(text: str) -> tuple[Any, ...]:
    bases: list[int] = []
    marks: list[tuple[int, ...]] = []
    special: list[tuple[int, int]] = []
    for i, char in enumerate(text):
        if char in _SPECIAL:
            special.append((-i, _SPECIAL[char]))
            continue
        for c in _EXPAND.get(char, char):
            if c in _MARKED:
                letter, mark = _MARKED[c]
                bases.append(_WINDOWS_WEIGHTS[letter])
                marks.append((mark,))
                continue
            d = unicodedata.normalize("NFD", c)
            bases.append(_weight(_WINDOWS_WEIGHTS, d[0]))
            marks.append(tuple(2 + ord(m) for m in d[1:]))
    return bases, marks, special


_ERRORS = ("#TIMEOUT!", "#PYTHON!", "#BUSY!", "#CALC!", "#FIELD!", "#UNKNOWN!", "#BLOCKED!",
           "#CONNECT!", "#SPILL!", "#GETTING_DATA", "#N/A", "#NUM!", "#NAME?", "#REF!", "#VALUE!",
           "#DIV/0!", "#NULL!")  # fmt: skip
"""Errors as a slicer sorts them: by ``ERROR.TYPE``, the highest first (a pivot table's field has
them the other way round; captures ``pivot_slicers``, ``pivot_slicer_states``)."""
_LISTS = tuple(
    tuple(names.casefold().split())
    for names in (
        "Sun Mon Tue Wed Thu Fri Sat",
        "Sunday Monday Tuesday Wednesday Thursday Friday Saturday",
        "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec",
        "January February March April May June July August September October November December",
    )
)
"""The custom lists every Excel has, in English."""


def _listed(texts: Sequence[str]) -> dict[str, int]:
    """The texts on a custom list, folded, with their places on it.

    Raises:
        ValueError: Texts of several lists, which Excel puts in no one order.
    """
    found = {t for t in texts if any(t in names for names in _LISTS)}
    if not found:
        return {}
    names = next((n for n in _LISTS if found <= set(n)), None)
    if names is None:
        raise ValueError("a slicer's items named by several of Excel's custom lists "
                         f"({', '.join(sorted(found))}): their order is not modeled")  # fmt: skip
    return {t: names.index(t) for t in found}


def slicer_order(
    values: Sequence[Any], platform: str, *, descending: bool = False, lists: bool = True
) -> list[int]:
    """The places of ``values``, a field's items, in the order a slicer sorts them.

    Numbers, text, false and true, errors, dates, a blank last (captures ``pivot_slicers``, case
    ``kinds``, and ``pivot_slicer_states``); with ``lists``, names on a custom list before other
    texts, in its order. ``descending``: the other way round.
    """
    places = _listed([v.casefold() for v in values if isinstance(v, str)]) if lists else {}

    def key(k: int) -> tuple[Any, ...]:
        value = values[k]
        if value is None:
            return (5,)
        if isinstance(value, bool):
            return (2, value)
        if isinstance(value, ErrorCode):
            return (3, _ERRORS.index(value.text) if value.text in _ERRORS else -1)
        if isinstance(value, datetime.datetime):
            return (4, value)
        if isinstance(value, str):
            folded = value.casefold()
            if folded in places:
                return (1, 0, places[folded])
            return (1, 1, _mac(folded) if platform == "mac" else _windows(folded))
        return (0, value)

    order = sorted(range(len(values)), key=key)
    return order[::-1] if descending else order
