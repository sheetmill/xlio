"""A text entered into a cell, as Excel stores it: opened, typed or pasted (:func:`convert_text`).

Excel reads a text typed into a cell, or pasted into it, by rules of its own, which are not the
ones it opens a CSV file by (``_text.convert``): more forms are numbers, dates and times, a
leading apostrophe makes the rest text and marks the cell (its quote prefix), and the cell's
number format takes part (captures ``entry_keys`` and ``entry_paste``, both platforms, and
``tests/captures/windows/entry_keys.tsv``, ``entry_keys_currency.tsv``, ``entry_paste.tsv``).
"""

from __future__ import annotations

import datetime
import re
from typing import Literal, NamedTuple

from xlio import _fresh, _text
from xlio._errors import ErrorCode
from xlio._region import EN_US, Rules, rules_of
from xlio._text import Value, ValueOptions

__all__ = ["Entry", "TextValue", "convert_text", "entered"]

Entry = Literal["opened", "typed", "pasted"]
Entered = tuple[str, object, "int | str | None"]
"""(kind, value, number format), as ``_text.Value``: the format ``None`` where the cell keeps
its own."""

Kind = str  # "general", "text", "number", "percent", "date"

_DATE_IDS = frozenset({*range(14, 23), 45, 46, 47})
_QUOTED = re.compile(r'"((?:[^"]|"")*)"?')
_DATE_TOKEN = re.compile(r'"[^"]*"|\\.|\[[^\]]*\]|([dmyhs])', re.I)
_FRACTION = re.compile(r"(-?)(\d+)/(\d+)")
_ARABIC = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")
_ARABIC_FORMAT = "[$-2000401]0"
# A typed or pasted amount of dollars takes the built-in currency format, by id (the saved copies of
# captures entry_keys and entry_paste; tests/captures/windows/style_builtin.tsv for the ids' codes).
_CURRENCY_IDS: dict[object, int] = {_text._CURRENCY: 6, _text._CURRENCY_CENTS: 8}


def kind_of(cell_format: int | str) -> Kind:
    """What a cell's number format is, for an entry: general, text, number, percent or date."""
    if isinstance(cell_format, int):
        if cell_format == 0:
            return "general"
        if cell_format == 49:
            return "text"
        if cell_format in (9, 10):
            return "percent"
        return "date" if cell_format in _DATE_IDS else "number"
    code = cell_format.split(";")[0]
    if cell_format.strip().lower() == "general":
        return "general"
    if code.strip() == "@":
        return "text"
    if any(m[1] for m in _DATE_TOKEN.finditer(code)):
        return "date"
    stripped = _DATE_TOKEN.sub("", code)
    return "percent" if "%" in stripped else "number"


def _general(text: str, today: datetime.date, rules: Rules = EN_US) -> Value | None:
    """``text`` entered into a General cell: (kind, value, format), ``None`` for no cell."""
    if text == "":
        return None
    upper = text.upper()
    if upper in ("TRUE", "FALSE"):
        return "b", upper == "TRUE", 0
    if upper == "#GETTING_DATA":
        return "e", "#N/A", 0
    if upper in _text._ERROR_TEXTS:
        return "e", upper, 0
    s = text.strip(" ")
    if s.translate(_ARABIC) != s and re.fullmatch(r"\d+", s.translate(_ARABIC)):
        return "n", float(s.translate(_ARABIC)), _ARABIC_FORMAT
    number = _text._number(s, False, rules) if s else None
    if number is not None:
        return number
    when = _text._when(s, today, rules) if s else None
    if when is not None:
        return "n", when[0], when[1]
    if s and (dated := _text.dated_text(s, today, rules)) is not None:
        return "str", text, dated
    if text[0] == "=":
        formula = _text._formula(text, rules)
        if formula is not None:
            return "f", formula, 0
    if text[0] in "+-":
        formula = _text._formula(text, rules)
        if formula is not None:
            return "f", formula, 0
    return "str", text, 0


def entered(
    text: str,
    options: ValueOptions,
    today: datetime.date,
    entry: str,
    platform: str,
    cell_format: int | str,
    rules: Rules = EN_US,
) -> tuple[Entered | None, bool]:
    """``text`` typed or pasted into a cell in ``cell_format``: its value and quote prefix.

    The value's format is ``None`` where the cell keeps its own.
    """
    if entry == "opened":
        return _text.convert(text, options, today, rules), False
    if options.conversions != "excel" or options.formulas != "formula":
        raise ValueError("typed and pasted texts are converted as Excel converts them only")
    if entry == "pasted":  # a trailing line break adds nothing
        text = text.removesuffix("\n").removesuffix("\r")
    if entry == "pasted" and text.startswith('"'):
        m = _QUOTED.fullmatch(text)
        if m is not None:
            text = m[1].replace('""', '"')
    kind = kind_of(cell_format)
    if entry == "typed" and text.startswith("'"):
        return ("str", text[1:], None), True
    if kind == "text":
        return (("str", text, None) if text else None), False
    value = _general(text, today, rules)
    if value is not None and value[2] in _CURRENCY_IDS:  # by its built-in id, as Excel writes it
        value = (value[0], value[1], _CURRENCY_IDS[value[2]])
    if value is None or kind == "general":
        return value, False
    percent = kind == "percent" and entry == "typed"
    m = _FRACTION.fullmatch(text.strip(" "))
    if value[0] == "n" and entry == "typed" and kind != "date" and m and int(m[3]) != 0:
        # 1/2 is a fraction here, not a date
        return ("n", int(m[2]) / int(m[3]) / (100 if percent else 1), None), False
    if percent and re.match(r"-?\d", text):
        return _percent_entry(text, value, platform, cell_format, rules), False
    if value[0] != "n":
        return (value[0], value[1], None), False
    number, fmt = float(value[1]), value[2]  # type: ignore[arg-type]
    if percent and fmt in _PLAIN:
        number /= 100
    return ("n", number, fmt if _gives_way(cell_format, fmt) else None), False


def _percent_entry(
    text: str, value: Value, platform: str, cell_format: int | str, rules: Rules
) -> Entered:
    """A text typed into a percentage that begins with a digit, or a minus and one.

    Excel's automatic percent entry adds the sign at its end, before anything is read: a number is
    divided by 100, and what is no number with the sign after it (a date, a time, an amount of
    money) is a text that ends with it.
    """
    if value[0] == "n" and value[2] in _PLAIN:
        fmt = 11 if value[2] == 11 and _gives_way(cell_format, 11) else None
        return "n", float(value[1]) / 100, fmt  # type: ignore[arg-type]
    if value[0] == "n" and value[2] in (9, 10):
        if platform == "windows":
            return "n", value[1], None  # no second sign, which Excel for Mac adds
        if text[0] == "-":
            return "f", _text._formula(text + "%", rules), None  # -5%% is one
    if value[0] == "f":
        return "f", value[1], None
    if text[0] == "-":  # -5 €% is a formula Excel does not take: it asks, the text is as written
        return "str", text, None
    return "str", text if value[0] == "str" and text.endswith("%") else text + "%", None


# Kinds of built-in formats, of a cell and of what is entered: plain numbers, with or without
# thousands separators; percentages; scientific; fractions; dates, with a time or without; times.
_KINDS: dict[int | str, str] = {
    **dict.fromkeys((9, 10), "percent"), 11: "scientific", **dict.fromkeys((12, 13), "fraction"),
    **dict.fromkeys((14, 15, 16, 17, 22), "date"),
    **dict.fromkeys((18, 19, 20, 21, 45, 46, 47), "time"),
}  # fmt: skip
_PLAIN = (0, 3, 4, 11, 12, 13, _ARABIC_FORMAT)
"""The formats of numbers that a typed percentage divides by 100."""


def _gives_way(cell_format: int | str, fmt: int | str) -> bool:
    """Whether a cell's number format gives way to that of what is entered into it.

    A custom format never does, and a built-in number format does not; a built-in date, time,
    fraction or percentage gives way to an entry of another kind, but not to a plain number
    (captures ``over_keys_en``, ``over_paste_en``, ``over_keys_de`` and ``over_paste_de``).
    """
    if isinstance(cell_format, str) or fmt in (0, 3, 4, _ARABIC_FORMAT):
        return False
    held = _KINDS.get(cell_format)
    return held not in (None, "scientific") and _KINDS.get(fmt, "money") != held


class TextValue(NamedTuple):
    """What a cell holds once a text is entered into it, as Excel stores it.

    Attributes:
        value: The value: a number, a text, a boolean or an :class:`ErrorCode`; ``None`` for a
            formula, or for no value (an empty text).
        formula: The formula as a file stores it (no leading ``=``), or ``None``.
        number_format: The cell's number format afterwards: a built-in format's id or a code,
            as :class:`xlio.edit.Change` takes it; ``None`` where the cell keeps its own.
        quote_prefix: The text was typed after an apostrophe, which marks the cell
            (``Change.quote_prefix``).
        wrap: The text holds a line break, typed, or pasted inside quotes (kept as written, CR
            LF included), which turns the cell's wrapping on (``Change.wrap``), as Excel does on
            both platforms. A line break pasted outside quotes starts another cell, so a pasted
            field holds none; an opened field leaves wrapping off.
    """

    value: float | str | bool | ErrorCode | None
    formula: str | None
    number_format: int | str | None
    quote_prefix: bool
    wrap: bool = False


def convert_text(
    text: str,
    options: ValueOptions | None = None,
    *,
    entry: Entry = "typed",
    platform: object = None,
    cell_format: int | str = 0,
    regional_settings: object = None,
) -> TextValue:
    """A text entered into a cell, as Excel stores it: its value, formula and number format.

    Args:
        text: The text: one field, without the delimiters of the file or paste it came in.
        options: How it is converted (:class:`ValueOptions`, or the :class:`TextOptions` of a
            file); Excel's defaults when ``None``. A typed or pasted text is converted only as
            Excel converts it, with ``today``.
        entry: How the text arrives: ``"opened"``, a field of a text file Excel opens, as
            :func:`read_csv` converts each one; ``"typed"``, typed into the cell; ``"pasted"``,
            pasted into it (quotes around it go, a leading apostrophe stays in the text).
        platform: Which Excel: ``"windows"``, ``"mac"`` or an object so named; ``None`` is
            ``"windows"``. Excel for Mac's automatic percent entry makes ``5%``, typed into a
            percentage, the text ``5%%``.
        cell_format: The cell's number format beforehand, a built-in format's id or a code: a
            Text cell keeps any text as text. A custom format, a code, is kept whatever is
            entered, and so is a built-in number format; a built-in date, time, fraction or
            percentage gives way to an entry of another kind that has a format of its own. A
            number typed into a percentage is divided by 100, an amount, a date or a time that
            begins with a digit is a text there (``5 €%``), and ``1/2`` typed there or into a
            number is a fraction. ``"opened"`` takes General only.
        regional_settings: The regional settings the text is read by: any object
            with the fields they are read by (``decimal_separator``, ``thousands_separator``,
            ``list_separator``, ``short_date``, ``long_date``, ``am_pm``, ``month_names``,
            ``short_month_names``, ``currency``, ``currency_pattern``,
            ``negative_currency_pattern``, ``two_digit_year_max``), each filled in for the
            platform; ``None`` is en-US.
            The formula and the number format are Excel's stored forms, English whatever the
            region: ``=SUM(1,5;2)`` typed in Germany is ``SUM(1.5,2)``. An amount in the
            region's own currency gets the built-in currency format by id (6 or 8), whose code
            is the region's.

    Returns:
        The cell's value, formula, number format, quote prefix and wrapping. A typed formula
        Excel does not take as it stands (it asks, or offers a correction) is the text written,
        which is what a pasted one leaves in the cell (captures
        ``entry_keys`` and ``entry_paste``, both platforms;
        ``tests/captures/windows/entry_keys.tsv``, ``entry_keys_currency.tsv`` and
        ``entry_paste.tsv``).

    Raises:
        TypeError: ``regional_settings`` lacks a field.
        ValueError: ``entry``, ``platform`` or ``cell_format`` is not one of those, a typed
            or pasted text is asked to be converted otherwise than as Excel does, or a field of
            ``regional_settings`` is ``None`` (the error names it) or not of its kind.
    """
    if entry not in ("opened", "typed", "pasted"):
        raise ValueError(f"entry must be 'opened', 'typed' or 'pasted': {entry!r}")
    if entry == "opened" and cell_format not in (0, "General"):
        raise ValueError("a field Excel opens has no number format beforehand")
    options = options or ValueOptions()
    today = options.today or _fresh.today()
    which = _text._which(platform)
    rules = rules_of(regional_settings, which)
    value, prefix = entered(text, options, today, entry, which, cell_format, rules)
    if value is None:
        return TextValue(None, None, None if entry != "opened" else 0, prefix)
    kind, data, fmt = value
    if kind == "f":
        return TextValue(None, str(data), fmt, prefix)
    if kind == "e":
        return TextValue(ErrorCode(str(data)), None, fmt, prefix)
    wrap = entry != "opened" and isinstance(data, str) and ("\n" in data or "\r" in data)
    return TextValue(data, None, fmt, prefix, wrap)  # type: ignore[arg-type]
