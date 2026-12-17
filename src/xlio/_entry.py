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
_LOOSE = re.compile(r"[+-]?\d{1,3}(?:,\d{3,})+(?:\.\d*)?")  # 1,2345: groups of three or more
_PARENTHESES = re.compile(r"\((\d{1,3}(?:,\d{3})+(?:\.\d*)?|\d+\.?\d*|\.\d+)\)")
_SIGNED_DOLLARS = re.compile(r"(-)\$(\d+\.?\d*)|\$(-)(\d+\.?\d*)")
_SPACED_PERCENT = re.compile(r"([+-]?\d{1,3}(?:,\d{3})+(?:\.\d*)?|[+-]?\d+(?:\.\d*)?) ?%")
_MONTH_DAY = re.compile(r"([A-Za-z]+) (\d{1,2})")
_MONTH_YEAR = re.compile(r"(\d{1,2})/(\d{1,2})")
_SHORT_TIME = re.compile(r"(\d{1,2}):(\d{1,2})(?: ?([AaPp]))?")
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


def _when(s: str, today: datetime.date) -> tuple[float, int | str] | None:
    """A date, a time or both, as typed: its serial and format."""
    date = _text._date(s, today)
    if date is not None:
        return float(date[0]), date[1]
    if s.upper() == "2/29/1900":  # the day 1900 never had, Excel's serial 60
        return 60.0, 14
    if m := _MONTH_DAY.fullmatch(s):
        serial = _text._day(today.year, _text._MONTHS.get(m[1].lower()[:3], 0), int(m[2]))
        if serial is not None and m[1].lower()[:3] in _text._MONTHS:
            return float(serial), 16
    if (m := _MONTH_YEAR.fullmatch(s)) and 1 <= int(m[1]) <= 12:  # 1/0: January 2000
        serial = _text._day(_text._year(m[2]), int(m[1]), 1)
        if serial is not None:
            return float(serial), 17
    time = _text._time(s)
    if time is not None:
        return time
    if m := _SHORT_TIME.fullmatch(s):  # 1:2, 1:45 p
        hours, minutes = int(m[1]), int(m[2])
        if m[3]:
            if not 1 <= hours <= 12:
                return None
            hours = hours % 12 + (12 if m[3].lower() == "p" else 0)
        if hours < 24 and minutes < 60:
            return (hours * 60 + minutes) / 1440, 18 if m[3] else 20
    if " " in s:
        day_part, _, time_part = s.rpartition(" ")
        if time_part.upper() in ("AM", "PM"):
            day_part, _, clock = day_part.rpartition(" ")
            time_part = f"{clock} {time_part}"
        day, clock_value = _text._date(day_part, today), _text._time(time_part)
        if day is not None and clock_value is not None:
            return day[0] + clock_value[0], 22
    return None


def _general(text: str, today: datetime.date, entry: str) -> Value | None:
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
    number: Value | None = None
    if m := _PARENTHESES.fullmatch(s):
        fmt = (4 if "." in m[1] else 3) if "," in m[1] else 0
        number = "n", -_text._fifteen(m[1].replace(",", "")), fmt
    elif m := _SPACED_PERCENT.fullmatch(s):
        digits = m[1].replace(",", "")
        number = "n", _text._fifteen(digits) / 100, 10 if "." in digits else 9
    elif s:
        number = _text._number(s, False)
    if number is None and s:
        if _LOOSE.fullmatch(s):
            number = "n", _text._fifteen(s.replace(",", "")), 4 if "." in s else 3
        elif m := _SIGNED_DOLLARS.fullmatch(s):
            digits = m[2] or m[4]
            code = _text._CURRENCY_CENTS if "." in digits else _text._CURRENCY
            number = "n", -_text._fifteen(digits), code
    if number is not None:
        return number
    when = _when(s, today) if s else None
    if when is not None:
        return "n", when[0], when[1]
    if text[0] == "=":
        formula = _text._formula(text)
        if formula is not None:
            return "f", formula, 0
    if text[0] in "+-":
        formula = _text._formula(text)
        if formula is not None:
            return "f", text if text[0] == "-" else text[1:], 0
    return "str", text, 0


def entered(
    text: str,
    options: ValueOptions,
    today: datetime.date,
    entry: str,
    platform: str,
    cell_format: int | str,
) -> tuple[Entered | None, bool]:
    """``text`` typed or pasted into a cell in ``cell_format``: its value and quote prefix.

    The value's format is ``None`` where the cell keeps its own.
    """
    if entry == "opened":
        return _text.convert(text, options, today), False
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
    value = _general(text, today, entry)
    if value is not None and value[2] in _CURRENCY_IDS:  # by its built-in id, as Excel writes it
        value = (value[0], value[1], _CURRENCY_IDS[value[2]])
    if value is None or kind == "general":
        return value, False
    if value[0] != "n":
        return (value[0], value[1], None), False
    number, fmt = float(value[1]), value[2]  # type: ignore[arg-type]
    if kind == "percent" and entry == "typed" and platform == "mac" and fmt in (9, 10):
        # Excel for Mac's automatic percent entry adds its own sign to one typed
        return ("str", text + "%", None), False
    m = _FRACTION.fullmatch(text.strip(" "))
    if kind in ("number", "percent") and entry == "typed" and m and int(m[3]) != 0:
        number, fmt = int(m[2]) / int(m[3]) * (-1 if m[1] else 1), 12  # a fraction, not a date
    if kind == "percent" and entry == "typed" and fmt not in (9, 10):
        number /= 100  # Excel's automatic percent entry
    if kind == "date" and _is_time_or_percent(fmt):
        return ("n", number, fmt), False
    if kind == "percent" and entry == "pasted" and not _is_time_or_percent(fmt) and fmt != 0:
        return ("n", number, fmt), False  # a date pasted into a percentage takes its format
    return ("n", number, None), False


def _is_time_or_percent(fmt: int | str) -> bool:
    return fmt in (9, 10, 18, 19, 20, 21, 45, 46, 47)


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
            Text cell keeps any text as text, a date, number or percentage keeps its format but
            for a time or a percentage entered into a date, a typed number in a percentage is
            divided by 100, and ``1/2`` there or in a number is a fraction. ``"opened"`` takes
            General only.

    Returns:
        The cell's value, formula, number format, quote prefix and wrapping (captures
        ``entry_keys`` and ``entry_paste``, both platforms;
        ``tests/captures/windows/entry_keys.tsv``, ``entry_keys_currency.tsv`` and
        ``entry_paste.tsv``).

    Raises:
        ValueError: ``entry``, ``platform`` or ``cell_format`` is not one of those, or a typed
            or pasted text is asked to be converted otherwise than as Excel does.
    """
    if entry not in ("opened", "typed", "pasted"):
        raise ValueError(f"entry must be 'opened', 'typed' or 'pasted': {entry!r}")
    if entry == "opened" and cell_format not in (0, "General"):
        raise ValueError("a field Excel opens has no number format beforehand")
    options = options or ValueOptions()
    today = options.today or _fresh.today()
    value, prefix = entered(text, options, today, entry, _text._which(platform), cell_format)
    if value is None:
        return TextValue(None, None, None if entry != "opened" else 0, prefix)
    kind, data, fmt = value
    if kind == "f":
        return TextValue(None, str(data), fmt, prefix)
    if kind == "e":
        return TextValue(ErrorCode(str(data)), None, fmt, prefix)
    wrap = entry != "opened" and isinstance(data, str) and ("\n" in data or "\r" in data)
    return TextValue(data, None, fmt, prefix, wrap)  # type: ignore[arg-type]
