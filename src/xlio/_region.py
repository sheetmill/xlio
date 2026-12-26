"""The regional settings a text is read by: what each one decides, compiled once per set.

A text typed, pasted or opened is read by the machine's regional settings: its separators, the
order and separator of its short date, the order of its long date, its month names, AM and PM,
its currency and where it stands, and its two-digit-year window. :class:`Rules` holds the
patterns of one set, :data:`EN_US` those of en-US, and :func:`rules_of` makes them from any
object that has the fields. Formulas and number formats are stored in English whatever the
region, so :meth:`Rules.formula` gives a formula as a file stores it.
"""

from __future__ import annotations

import functools
import re
from typing import NamedTuple

__all__ = ["EN_US", "FIELDS", "Rules", "rules_of"]

FIELDS = ("decimal_separator", "thousands_separator", "list_separator", "short_date", "long_date",
          "am_pm", "month_names", "short_month_names", "currency", "currency_pattern",
          "negative_currency_pattern", "two_digit_year_max")  # fmt: skip
"""The fields read, of those a settings object has: the others decide nothing about a text."""
_PATTERNS = ("$n", "n$", "$ n", "n $")
_CODE_TOKENS = re.compile(r'"[^"]*"|\\.|\[[^\]]*\]|([dmy])\1*', re.I)
_NAME = r"([^\W\d_]+)"
_N = r"(\d{1,2})"


class _Settings(NamedTuple):
    """The fields' values, hashable, in the order of :data:`FIELDS`."""

    decimal: str
    thousands: str
    list_separator: str
    short_date: str
    long_date: str
    am_pm: tuple[str, ...]
    month_names: tuple[str, ...]
    short_month_names: tuple[str, ...]
    currency: str
    currency_pattern: str
    negative_currency_pattern: str
    two_digit_year_max: int


def _order(code: str) -> str:
    """The order of day, month and year in a date's format code: ``"mdy"``, ``"dmy"`` ..."""
    out = ""
    for m in _CODE_TOKENS.finditer(code):
        letter = (m[1] or "").lower()
        # ddd and dddd are the day's name, which has no place among the three
        if letter and not (letter == "d" and len(m[0]) > 2) and letter not in out:
            out += letter
    return out


def _date_separator(code: str) -> str:
    """The character between the first two parts of a short date's code (``.`` of ``dd.mm.yy``)."""
    parts = [m for m in _CODE_TOKENS.finditer(code) if m[1]]
    between = code[parts[0].end() : parts[1].start()] if len(parts) > 1 else ""
    between = between.replace('"', "").replace("\\", "").strip()
    return between[:1] or "/"


class Rules:
    """How texts are read under one set of regional settings."""

    def __init__(self, s: _Settings, platform: str = "windows") -> None:
        self.settings = s
        self.decimal, self.thousands, self.list = s.decimal, s.thousands, s.list_separator
        d, t = re.escape(s.decimal), re.escape(s.thousands)
        plain = rf"\d+{d}?\d*|{d}\d+"
        grouped = rf"\d{{1,3}}(?:{t}\d{{3}})+(?:{d}\d*)?"
        amount = rf"({grouped}|{plain})"
        self.plain = re.compile(rf"[+-]?(?:{plain})")
        self.exponent = re.compile(rf"[+-]?(?:{plain})[eE][+-]?\d+")
        self.grouped = re.compile(rf"[+-]?{grouped}")
        self.loose = re.compile(rf"[+-]?\d{{1,3}}(?:{t}\d{{3,}})+(?:{d}\d*)?")
        self.percent = re.compile(rf"([+-]?(?:{grouped}|{plain})) ?%|%((?:{grouped}|{plain}))")
        self.parentheses = re.compile(rf"\({amount}\)")
        self._currency(re.escape(s.currency), amount)
        self._dates(s)
        marks = "|".join(_mark(x, platform) for x in dict.fromkeys((*s.am_pm, "AM", "PM")) if x)
        # What may close a time: the decimal separator, or the point a short date is written with.
        # Before a date it is that point, or a comma that is no decimal separator.
        points = "." if self.date_separator == "." else ""
        ends = f"(?: ?[{re.escape(s.decimal + points)}])?"
        between = re.escape(("" if s.decimal == "," else ",") + points)
        # A mark, or its letter, stands after a space: 2 PM, 2:30 p
        marks = rf"(?: +({marks}|[ap]))"
        # Where the dates' separator is the decimal separator, a time has no fraction.
        fraction = "(?!)" if self.date_separator == s.decimal else rf"{d}\d+"
        self.time = re.compile(
            rf"(\d{{1,4}}):(\d{{1,2}})(?::(\d{{1,2}})({fraction})?)?{marks}?{ends}", re.I
        )
        self.hour_alone = re.compile(rf"(\d{{1,2}}){marks}{ends}", re.I)
        bare = marks.replace("(?: +(", "(?: +(?:", 1)
        clock = rf"\d+(?::\d+(?::\d+(?:{fraction})?)?)?{bare}?"
        self.date_time = re.compile(rf"(.+?) +({clock}){ends}", re.I)
        closed = f"(?:(?<!\\d) ?[{between}])?" if between else ""  # 2 PM, 1/2/2026
        self.time_date = re.compile(rf"({clock}){closed} +(.+)", re.I)
        self.marked = re.compile(rf"[\d:]*\d{bare}(?=[ .,]|$)", re.I)
        self._afternoon = {_spaced(x).lower() for x in (*s.am_pm[1:], "PM", "p") if x}
        # Mexico's $ stands where en-US's does, and differs in a negative amount alone: -$n.
        self.en_us_currency = (s.currency, s.currency_pattern, s.negative_currency_pattern) == (
            "$", "$n", "($n)")  # fmt: skip

    def _currency(self, own: str, amount: str) -> None:
        def before(sign: str) -> re.Pattern[str]:
            return re.compile(rf"(\()?([+-])?{sign} ?([+-])?{amount}(\))?")

        def after(sign: str) -> re.Pattern[str]:
            return re.compile(rf"(\()?([+-])?(){amount} ?{sign}(\))?")

        first = self.settings.currency_pattern.startswith("$")
        # The euro is read where it is not the region's own currency, and on its other side too.
        self._money = [
            ("own", before(own) if first else after(own)),
            ("before", before("€")),
            ("after", after("€")),
        ]

    def is_afternoon(self, mark: str) -> bool:
        """Whether a mark :attr:`time` took is that of the afternoon."""
        return _spaced(mark).lower() in self._afternoon

    def money(self, s: str) -> tuple[str, str, bool] | None:
        """An amount of money: whose it is, its digits and whether it is negative.

        The region's ``"own"``, or a euro's with its sign ``"before"`` or ``"after"``; the digits
        are as :meth:`number` gives them.
        """
        for kind, pattern in self._money:
            m = pattern.fullmatch(s)
            if m is None:
                continue
            signs = (m[2] or "") + (m[3] or "")
            if bool(m[1]) != bool(m[5]) or len(signs) > 1 or (m[1] and signs):
                continue
            return kind, self.number(m[4]), bool(m[1]) or signs == "-"
        return None

    def _dates(self, s: _Settings) -> None:
        self.date_order = _order(s.short_date)
        self.date_separator = _date_separator(s.short_date)
        self.year_first = self.date_order.startswith("y")
        self.day_first = self.date_order.find("d") < self.date_order.find("m")
        long_order = _order(s.long_date)
        month_first = long_order.find("m") < long_order.find("d")
        self.months: dict[str, int] = {}
        for names in (s.month_names, s.short_month_names):
            for number, name in enumerate(names[:12], 1):
                self.months.setdefault(name.lower().rstrip("."), number)
        if self.months.get("märz") == 3:  # Windows' short form, which the Mac reads beside its own
            self.months.setdefault("mrz", 3)
        self._long_names = [name.lower() for name in s.month_names[:12]]
        self.year_max = s.two_digit_year_max
        sep = "[/" + ("" if self.date_separator in "/-" else re.escape(self.date_separator)) + "-]"
        # 1 / 2 / 2026 is a date as 1/2/2026 is
        own = "" if self.date_separator in "/-" else "|" + re.escape(self.date_separator)
        apart = rf"(?: ?[/-] ?{own})"
        order = "".join(x for x in self.date_order if x in "dmy")
        # A month's name stands between spaces, hyphens or slashes, and between points where the
        # dates' separator is one: 5. März 2026, 5.Mrz.2026.
        gap = r"(?:\.? ?|[ /-])" if self.date_separator == "." else "[ /-]"
        beside = "(?: ?[/-] ?| )"  # Mar/2026, Mar - 2026, Mar 2026
        gap = rf"(?: ?[/-] ?|{gap})"
        dates = [
            (rf"{_N}{apart}{_N}{apart}(\d{{1,4}})", "dmy" if self.day_first else "mdy", 14),
            (rf"(\d{{4}}){apart}{_N}{apart}{_N}", "ymd", 14),
            (rf"{_N}{apart}{_N}", "dm" if self.day_first else "md", 16),
            (rf"{_N}{gap}{_NAME}{gap}(\d{{2,4}})", "dMy", 15),
            (rf"{_NAME} {_N}, (\d{{4}})", "Mdy", 15),
            (rf"{_N}{gap}{_NAME}", "dM", 16),
            (
                rf"{_NAME}{beside}{_N}",
                "My" if self.day_first else "Md",
                17 if self.day_first else 16,
            ),
            (rf"{_NAME}{beside}(\d{{4}})", "My", 17),
        ]
        if order.startswith("y"):
            dates[0] = (rf"{_N}{apart}{_N}{apart}{_N}", order, 14)  # no date has its year last
        if not month_first:
            dates = [x for x in dates if x[1] != "Mdy"]
        self.dates = [(re.compile(p), kind, fmt) for p, kind, fmt in dates]
        self.name_year = re.compile(rf"{_NAME}{beside}(\d{{1,2}})")
        self.month_year = re.compile(rf"(\d{{1,2}}){apart}(\d{{1,2}})")
        self.ordered_date = re.compile(rf"(\d{{1,4}}){sep}(\d{{1,4}}){sep}(\d{{1,4}})")

    def number(self, text: str) -> str:
        """The digits of a number as written here, with ``.`` and no thousands separators."""
        return text.replace(self.thousands, "").replace(self.decimal, ".")

    def month(self, name: str) -> int:
        """The month a name is, or 0: a whole name, a short one, or a long one's beginning."""
        name = name.lower()
        found = self.months.get(name, 0)
        if found or len(name) < 3:
            return found
        starts = [k for k, long in enumerate(self._long_names, 1) if long.startswith(name)]
        return starts[0] if len(starts) == 1 else 0

    def year(self, text: str) -> int | None:
        """A year of four digits, or of at most two by the two-digit-year window."""
        if len(text) == 4:
            return int(text)
        if len(text) <= 2:
            year = self.year_max // 100 * 100 + int(text)
            return year if year <= self.year_max else year - 100
        return None

    def formula(self, body: str) -> str | None:
        """A formula (without its ``=``) as a file stores it, or ``None`` where Excel reads none.

        The list separator becomes a comma and the decimal separator a point; text in quotes,
        sheet names and column names stay. A formula Excel takes only with a correction of its
        own (a thousands separator in a number, ``;`` where the list separator is a comma) is
        none here, as when it is pasted.
        An array's rows are separated by ``;``, its columns by a comma, or by a backslash where
        the comma is the decimal separator.
        """
        out: list[str] = []
        nesting: list[str] = []
        columns: list[int] = []  # of each row of the array the place is in
        i, n = 0, len(body)
        while i < n:
            ch = body[i]
            array = bool(nesting) and nesting[-1] == "{"
            if ch in "\"'":
                end = _quoted_end(body, i)
                out.append(body[i:end])
                i = end
                continue
            if ch == "[":
                piece, i = self._brackets(body, i)
                out.append(piece)
                continue
            if m := _WORD.match(body, i):
                out.append(m[0])
                i = m.end()
                continue
            if m := self._literal.match(body, i):
                number = m[0].replace(self.decimal, ".")
                out.append("0" + number if number[0] == "." else number)  # as Excel writes it
                i = m.end()
                if not nesting and body[i : i + 1] == self.list:  # 1,5 is no list of two
                    return None
                if _NAME_AFTER.match(body, i):  # -2 PM: a number and a name with nothing between
                    return None
                continue
            if ch == "$" and not _WORD.match(body, i + 1):
                m = _ROW.match(body, i)
                if m is None or ":" not in (body[i - 1 : i], body[m.end() : m.end() + 1]):
                    return None  # $5 is no reference, $5:$6 is one
                out.append(m[0])
                i = m.end()
                continue
            if array and ch == ("\\" if self.decimal == "," else ","):
                ch = ","
                columns[-1] += 1
            elif array and ch == ";":
                columns.append(1)
            elif not array and ch == self.list:
                if _last(out) in _OPERATORS:
                    return None
                ch = ","
            elif ch in ",;" or (array and ch == "\\") or (ch == "." and self.decimal != "."):
                return None
            elif ch in "({":
                nesting.append(ch)
                columns = [1]
            elif ch in ")}" and nesting:
                if array and len(set(columns)) > 1:  # rows of different lengths
                    return None
                nesting.pop()
            out.append(ch)
            i += 1
        return "".join(out)

    @functools.cached_property
    def _literal(self) -> re.Pattern[str]:
        d = re.escape(self.decimal)
        return re.compile(rf"(?:\d+(?:{d}\d*)?|{d}\d+)(?:[eE][+-]?\d+)?")

    def _brackets(self, body: str, start: int) -> tuple[str, int]:
        """A bracketed run (a table's columns, a workbook's name) and where it ends.

        Only a separator between two bracketed items is one: a column's name keeps its own.
        """
        out: list[str] = []
        depth, i, n = 0, start, len(body)
        while i < n:
            ch = body[i]
            if ch == "'" and i + 1 < n:  # escapes the next character in a column's name
                out.append(body[i : i + 2])
                i += 2
                continue
            depth += (ch == "[") - (ch == "]")
            if ch == self.list and depth == 1 and _last(out) == "]":
                ch = ","
            out.append(ch)
            i += 1
            if depth == 0:
                break
        return "".join(out), i


_SPACES = re.compile("[ \u00a0\u202f]")


def _spaced(mark: str) -> str:
    return _SPACES.sub(" ", mark)


def _mark(mark: str, platform: str) -> str:
    """The pattern of a mark for a half of the day, the space in ``p. m.`` as Excel takes it.

    Excel for Mac takes an ordinary space and either no-break space alike, whichever the settings
    have (captures ``region_keys_es`` and ``region_keys_spaced``, and those pasted and opened).
    Excel for Windows takes the mark's own space alone (captures ``windows/region_keys_mx.tsv`` and
    ``windows/region_keys_ar.tsv``). Its marks are the user's settings, but in a few locales marks
    of their own, whatever the user's are: Colombia's have a no-break space
    (``windows/region_keys_co.tsv``), and Mexico's stay ``a. m.`` and ``p. m.``
    (``windows/region_keys_vorm.tsv``). ``am_pm`` holds the marks Excel reads.
    """
    if platform != "mac":
        return re.escape(mark)
    return "[ \u00a0\u202f]".join(re.escape(x) for x in _SPACES.split(mark))


_OPERATORS = tuple("+-*/^&=<>")
_NAME_AFTER = re.compile(r" +[^\W\d]")
_ROW = re.compile(r"\$\d+")
_WORD = re.compile(r"[^\W\d][\w.]*")
"""A name, a function or a cell: its digits and points are its own."""


def _last(pieces: list[str]) -> str:
    """The last character but for spaces, or ``""``."""
    return next((p[-1] for p in reversed(pieces) if not p.isspace()), "")


def _quoted_end(body: str, start: int) -> int:
    """Where a quoted run ends, its quote doubled inside it."""
    quote, i = body[start], start + 1
    while i < len(body):
        if body[i] == quote:
            if body[i + 1 : i + 2] != quote:
                return i + 1
            i += 1
        i += 1
    return len(body)


_MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September",
           "October", "November", "December")  # fmt: skip
EN_US = Rules(
    _Settings(".", ",", ",", "m/d/yyyy", "dddd, mmmm d, yyyy", ("AM", "PM"), _MONTHS,
              tuple(name[:3] for name in _MONTHS), "$", "$n", "($n)", 2049)
)  # fmt: skip
"""The rules of en-US, the same on both platforms (their short dates differ in the year alone)."""


def rules_of(settings: object, platform: str) -> Rules:
    """The rules of an object that has :data:`FIELDS` on a platform; ``None`` is en-US."""
    if settings is None:
        return EN_US
    values: list[object] = []
    for name in FIELDS:
        if not hasattr(settings, name):
            raise TypeError(f"regional_settings has no {name}: {settings!r}")
        value = getattr(settings, name)
        if value is None:
            raise ValueError(
                f"regional_settings.{name} is None: pass settings with every field filled in, "
                "settings.resolve(platform)"
            )
        if name in ("am_pm", "month_names", "short_month_names"):
            count = 2 if name == "am_pm" else 12
            value = (value,) if isinstance(value, str) else tuple(value)
            if len(value) != count or not all(isinstance(x, str) for x in value):
                raise ValueError(f"regional_settings.{name} must be {count} texts: {value!r}")
        elif name == "two_digit_year_max":
            if isinstance(value, bool) or not isinstance(value, int) or not 99 <= value <= 9999:
                raise ValueError(f"regional_settings.{name} must be a year: {value!r}")
        elif not isinstance(value, str) or not value:
            raise ValueError(f"regional_settings.{name} must be a text: {value!r}")
        values.append(value)
    made = _Settings(*values)  # type: ignore[arg-type]
    if made.currency_pattern not in _PATTERNS:
        raise ValueError(
            f"regional_settings.currency_pattern must be one of {_PATTERNS}: "
            f"{made.currency_pattern!r}"
        )
    if made.decimal == made.thousands:
        raise ValueError(
            "regional_settings.decimal_separator and thousands_separator are the same: "
            f"{made.decimal!r}"
        )
    return _made(made, platform)


@functools.lru_cache(maxsize=32)
def _made(settings: _Settings, platform: str) -> Rules:
    return EN_US if settings == EN_US.settings else Rules(settings, platform)
