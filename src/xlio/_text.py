"""Text formats: a CSV file read as Excel opens it (File > Open), on the Mac or Windows.

Every rule here is one the captures ``text``, ``text_launch_*``, ``text_extra``, ``text_forms``,
``text_limits`` and ``csv_open`` (with its Windows twin, ``tests/captures/windows/``) show,
unless its comment says it is not captured, and those of other regions the captures
``region_csv_*`` show. The file becomes a one-sheet workbook package built by xlio (in memory,
or in a temporary file past 8 MiB) and read by :func:`xlio.open`, so a text file and an xlsx
file give the same :class:`~xlio.Workbook`.
"""

from __future__ import annotations

import codecs
import dataclasses
import datetime
import itertools
import os
import re
import tempfile
import zipfile
from collections.abc import Iterator, Sequence
from dataclasses import dataclass
from decimal import ROUND_DOWN, Decimal
from pathlib import Path
from typing import TYPE_CHECKING, BinaryIO, Literal, cast
from xml.sax.saxutils import escape

from xlio import _fresh
from xlio._errors import USUAL
from xlio._package import LimitError, ReadLimits
from xlio._region import EN_US, Rules, rules_of

if TYPE_CHECKING:
    from xlio._workbook import Workbook

__all__ = ["CsvOptions", "TextOptions", "ValueOptions", "read_csv"]

Conversions = Literal["excel", "keep", "none"]
Formulas = Literal["formula", "text"]


@dataclass(frozen=True, kw_only=True)
class ValueOptions:
    """How a text becomes a cell's value, for :func:`convert_text` and the text files' readers.

    Attributes:
        conversions: ``"excel"``, Excel's conversions (numbers, dates, times, percentages,
            currency, booleans, errors); ``"keep"``, the conversions Excel makes when its notice
            of default conversions is answered "Don't Convert" (exponent forms, leading zeros,
            more than 15 digits and ``0 1/2`` stay text); ``"none"``, every field text.
        formulas: ``"formula"``: a field Excel takes as a formula (``=1+1``, ``+1+1``,
            ``@SUM(1)``) is a formula cell without a cached value, as Excel holds it before
            calculating; ``"text"``: it stays the text written. xlio evaluates nothing, and
            ``ReadLimits.UNTRUSTED`` leaves this as Excel does (limits bound resources, not
            meaning); a caller that passes fields on to another program that may evaluate
            them (a spreadsheet, a CSV export: "CSV injection") asks for ``"text"``.
        today: The date a date without a year takes its year from (``1/2``); ``None`` is the
            clock's.
    """

    conversions: Conversions = "excel"
    formulas: Formulas = "formula"
    today: datetime.date | None = None


@dataclass(frozen=True, kw_only=True)
class TextOptions(ValueOptions):
    """How a text file is read; every default is what Excel does with File > Open.

    The conversion of each field is a :class:`ValueOptions`'; besides it:

    Attributes:
        encoding: The file's encoding. ``None`` is Excel's detection: a UTF-8 or a UTF-16
            little-endian byte order mark, else ``fallback_encoding`` (so a UTF-8 file without
            a mark reads as Mac Roman on the Mac and as Windows-1252 on Windows, as Excel shows
            it).
        fallback_encoding: The encoding of a file without a byte order mark, when ``encoding``
            is ``None``; ``None`` is the platform's code page, as Excel reads it: Mac Roman on
            the Mac, Windows-1252 on Windows (whose five undefined bytes read as the code
            points of the same value; captures ``text`` and ``csv_open``).
        sheet_name: The sheet's name; ``None`` takes the file's name as Excel does (its stem,
            brackets as parentheses, cut to 31 characters), or ``Sheet1`` for a stream.
    """

    encoding: str | None = None
    fallback_encoding: str | None = None
    sheet_name: str | None = None


@dataclass(frozen=True, kw_only=True)
class CsvOptions(TextOptions):
    """How a delimited file is read.

    Attributes:
        delimiter: The field delimiter. ``None`` is Excel's: the one a first line ``sep=;``
            names (that line is then no row), else a tab in a file with a UTF-16 mark, else the
            regional settings' list separator, a comma in en-US (capture ``region_csv_de``). One
            stated here is taken whatever the file says, and a ``sep=`` line is then a row like
            the others.
        quote: The quote character.
    """

    delimiter: str | None = None
    quote: str = '"'

    @classmethod
    def tsv(cls, **changes: object) -> CsvOptions:
        """Options for tab-delimited text, otherwise a CSV file's."""
        return dataclasses.replace(cls(delimiter="\t"), **changes)  # type: ignore[arg-type]


_MAX_ROW, _MAX_COL = 1_048_576, 16_384
_SPOOL = 8 << 20  # a built package larger than this goes to a temporary file
_LINE = 32_759  # a longer line continues on the next row (capture text_limits)


def _same_code_point(error: UnicodeError) -> tuple[str, int]:
    """Windows-1252's undefined bytes as the code points of the same value (capture csv_open)."""
    assert isinstance(error, UnicodeDecodeError)
    return error.object[error.start : error.end].decode("latin-1"), error.end


codecs.register_error("xlio-same-code-point", _same_code_point)
_Platform = Literal["mac", "windows"]
_CODE_PAGES = {"mac": "mac_roman", "windows": "cp1252"}


def _decode(data: bytes, options: TextOptions, platform: _Platform) -> str:
    """The file's text, as Excel decodes it (captures ``text`` and ``csv_open``)."""
    if options.encoding is not None:
        text = data.decode(options.encoding, errors="replace")
        return text[1:] if text[:1] == "﻿" else text
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8", errors="replace")
    if data.startswith(b"\xff\xfe"):
        return data[2:].decode("utf-16-le", errors="replace")
    # A UTF-16 big-endian mark is not taken: its bytes read as the fallback encoding, and the
    # NUL characters dropped (capture text, case "encoding utf-16-be with BOM").
    if options.fallback_encoding is not None:
        text = data.decode(options.fallback_encoding, errors="replace")
    else:
        text = data.decode(_CODE_PAGES[platform], errors="xlio-same-code-point")
    return text.replace("\x00", "")


def _records(text: str, delimiter: str, quote: str) -> Iterator[list[str]]:
    """The rows and fields, as Excel splits them (capture ``text``, the ``structure`` cases).

    A quote opens a quoted run only as a field's first character; inside it ``""`` is a quote,
    and the closing quote ends the run while the field goes on (``"a"b`` is ``ab``). An
    unterminated run takes the rest of the file. CR, LF and CRLF end a row; an empty line is an
    empty row.
    """
    fields: list[str] = []
    field: list[str] = []
    i, n = 0, len(text)
    quoted = start = False
    start = True
    while i < n:
        ch = text[i]
        if quoted:
            if ch == quote:
                if i + 1 < n and text[i + 1] == quote:
                    field.append(quote)
                    i += 2
                    continue
                quoted = False
            else:
                field.append(ch)
            i += 1
            continue
        if start and ch == quote:
            quoted, start = True, False
            i += 1
            continue
        start = False
        if ch == delimiter:
            fields.append("".join(field))
            field = []
            start = True
        elif ch in "\r\n":
            fields.append("".join(field))
            yield fields
            fields, field, start = [], [], True
            if ch == "\r" and i + 1 < n and text[i + 1] == "\n":
                i += 1
        else:
            field.append(ch)
        i += 1
    if field or fields or quoted:
        fields.append("".join(field))
        yield fields


# Conversions --------------------------------------------------------------------------------

_FONT_SIZES = {"mac": 12, "windows": 11}
"""The size of the font of the workbook Excel makes of a text file (capture csv_open)."""
_EURO_BEFORE = "[$€-2]\\ #,##0;[Red]\\-[$€-2]\\ #,##0"
_EURO_AFTER = "#,##0\\ [$€-1];[Red]\\-#,##0\\ [$€-1]"
"""The euro's formats, sign before and after (capture csv_open, on both platforms)."""
_CURRENCY = '"$"#,##0_);[Red]\\("$"#,##0\\)'
_CURRENCY_CENTS = '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)'
_FRACTION = re.compile(r"(-?)(\d+) (\d+)/(\d+)")
_ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"}
# The newer errors and #GETTING_DATA, each held as itself while the workbook is open (capture
# csv_errors, on both platforms; Excel saves the newer ones as #VALUE! with a rich value, and
# #GETTING_DATA as #N/A). #EXTERNAL! stays text.
_NEWER_ERRORS = frozenset({"#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!",
                           "#UNKNOWN!", "#PYTHON!", "#TIMEOUT!", "#GETTING_DATA"})  # fmt: skip
_ERROR_TEXTS = frozenset(_ERRORS | _NEWER_ERRORS)
"""Every code a cell of the workbook ``read_csv`` builds may hold as text."""

Value = tuple[str, object, "int | str"]  # (kind, value, number format: a built-in id or a code)


def _fifteen(text: str) -> float:
    """A decimal as Excel keeps it: cut (not rounded) to 15 significant digits."""
    d = Decimal(text)
    if d == 0:
        return 0.0
    exponent = d.adjusted() - 14
    return float(d.quantize(Decimal(1).scaleb(exponent), rounding=ROUND_DOWN))


def _too_many_digits(text: str) -> bool:
    digits = re.sub(r"\D", "", text.split("e")[0].split("E")[0]).lstrip("0")
    return len(digits.rstrip("0") if "." in text else digits) > 15


def _number(s: str, keep: bool, rules: Rules = EN_US) -> Value | None:
    """A number Excel converts, with the format it assigns; ``None`` when it is not one."""
    # Each pattern after the first is tried only on a text with a character it needs: most fields
    # of a file are none of these.
    number = rules.number
    if rules.plain.fullmatch(s):
        s = number(s)
        if keep and (re.match(r"[+-]?0\d", s) or _too_many_digits(s)):
            return None
        return "n", _fifteen(s) + 0.0, 0
    if ("e" in s or "E" in s) and rules.exponent.fullmatch(s):
        written, s = s, number(s)
        value = float(s)
        if value in (float("inf"), float("-inf")) or (
            value == 0 and _fifteen(s.lower().split("e")[0]) != 0
        ):
            return "str", written, 11  # out of a double's range: text, formatted (capture text)
        if value != 0 and abs(value) < 2.2250738585072014e-308:
            return "str", written, 11
        if keep:  # "Don't Convert": an exponent form in range stays text (capture text_launch_dont)
            return None
        return "n", _fifteen(f"{Decimal(s):f}") + 0.0, 11
    if rules.thousands in s and rules.loose.fullmatch(s):  # 1,2345 too: groups of three or more
        return "n", _fifteen(number(s)), 4 if rules.decimal in s else 3
    m = rules.percent.fullmatch(s) if "%" in s else None
    if m:
        digits = number(m[1] or m[2])
        return "n", _fifteen(digits) / 100, 10 if "." in digits else 9
    money = rules.money(s) if rules.settings.currency in s or "€" in s else None
    if money is not None:
        kind, digits, negative = money
        cents = "." in digits
        if kind == "own":
            fmt = currency_format(cents, rules)
        else:
            fmt = _EURO_BEFORE if kind == "before" else _EURO_AFTER
            fmt = fmt.replace("#,##0", "#,##0.00") if cents else fmt
        value = _fifteen(digits)
        return "n", -value if negative else value, fmt
    m = rules.parentheses.fullmatch(s) if s[0] == "(" else None
    if m:
        digits = number(m[1])
        grouped = rules.thousands in m[1]
        return "n", -_fifteen(digits), (4 if "." in digits else 3) if grouped else 0
    m = _FRACTION.fullmatch(s) if "/" in s and " " in s else None
    if m and int(m[4]) != 0:
        if keep and m[2] == "0":
            return None
        value = int(m[2]) + int(m[3]) / int(m[4])
        # "# ?/?" for a one-digit denominator, "# ??/??" for more (capture text_forms)
        return "n", -value if m[1] else value, 12 if int(m[4]) < 10 else 13
    return None


def currency_format(cents: bool, rules: Rules) -> int | str:
    """The format of an amount in the region's currency: its built-in id, 6 or 8.

    In en-US an opened field has the format's code, which Excel writes beside the id; another
    region's code is the settings' to give, so its field has the id alone.
    """
    if rules.en_us_currency:
        return _CURRENCY_CENTS if cents else _CURRENCY
    return 8 if cents else 6


def _serial(day: datetime.date) -> int | None:
    """Excel's serial number of a date (1900 system), or ``None`` outside 1900-9999."""
    if not 1900 <= day.year <= 9999:
        return None
    serial = (day - datetime.date(1899, 12, 30)).days
    return serial if day >= datetime.date(1900, 3, 1) else serial - 1


def _day(year: int | None, month: int, day: int) -> int | None:
    if year is None or not 1 <= month <= 12:
        return None
    try:
        return _serial(datetime.date(year, month, day))
    except ValueError:
        return None


def _date(s: str, today: datetime.date, rules: Rules = EN_US) -> tuple[int, int] | None:
    """A date Excel reads in the region, as its serial and format."""
    for pattern, order, fmt in rules.dates:
        m = pattern.fullmatch(s)
        if m is None:
            continue
        if order == "mdy":  # the form most dates have, in en-US
            month, day, last = m.groups()
            serial = _day(rules.year(last), int(month), int(day))
            return None if serial is None else (serial, fmt)
        part = dict(zip(order, m.groups(), strict=True))
        month = rules.month(part["M"]) if "M" in part else int(part["m"])
        year = rules.year(part["y"]) if "y" in part else today.year
        serial = _day(year, month, int(part.get("d", 1)))  # without a day, the month's first
        if serial is not None:
            return serial, fmt
        if order == "dm":  # 2/13 where the day comes first: February 2013
            return month_year(s, rules)
        named = rules.name_year.fullmatch(s) if order in ("Md", "My") else None
        if named is not None:  # Mar/32 and Mar/0, no days: March 2032 and 2000
            serial = _day(rules.year(named[2]), month, 1)
            return None if serial is None else (serial, 17)
        if order == "md" and rules.year_first:  # 13/2 where the year does: 13 February
            serial = _day(year, int(part["d"]), month)
            return None if serial is None else (serial, fmt)
        return None
    return None


def month_year(s: str, rules: Rules) -> tuple[int, int] | None:
    """The first of a month given with its year (``2/13``), where no day and month fit."""
    m = rules.month_year.fullmatch(s)
    if m is None or rules.year_first or (rules.day_first and int(m[2]) == 0):  # 2/00
        return None
    serial = _day(rules.year(m[2]), int(m[1]), 1)
    return None if serial is None else (serial, 17)


def _time(s: str, rules: Rules = EN_US) -> tuple[float, int] | None:
    """A time of day as a fraction of a day, and its format."""
    m = rules.time.fullmatch(s)
    if m is None:
        return None
    hours, minutes = int(m[1]), int(m[2])
    seconds = int(m[3]) if m[3] else 0
    fraction = float(rules.number(m[4])) if m[4] else 0.0
    if minutes > 59 or seconds > 59:
        return None
    if m[5]:
        if hours > 12:
            return None
        hours = hours % 12 + (12 if rules.is_afternoon(m[5]) else 0)  # 0 PM is noon
        fmt = 19 if m[3] else 18
    elif m[4]:
        fmt = 47
    elif hours > 23:
        fmt = 46
    else:
        fmt = 21 if m[3] else 20
    return (hours * 3600 + minutes * 60 + seconds + fraction) / 86400, fmt


_LONGEST = 100
"""No date with a time is longer, so that a text of any length costs no more than its reading."""


def _hour(s: str, rules: Rules) -> tuple[float, int] | None:
    """An hour alone with its half of the day: 2 PM."""
    m = rules.hour_alone.fullmatch(s)
    if m is None or int(m[1]) > 12:
        return None
    return (int(m[1]) % 12 + (12 if rules.is_afternoon(m[2]) else 0)) / 24, 18


def _date_time(s: str, today: datetime.date, rules: Rules = EN_US) -> float | None:
    """The serial of a date and a time with a space between them, in either order, or ``None``."""
    if len(s) > _LONGEST or (":" not in s and rules.marked.search(s) is None):
        return None
    for pattern, date, time in ((rules.date_time, 1, 2), (rules.time_date, 2, 1)):
        if m := pattern.fullmatch(s):
            day = _date(m[date], today, rules)
            clock = _time(m[time], rules) or _hour(m[time], rules)
            if day is not None and clock is not None:
                return day[0] + clock[0]
    return None


def dated_text(s: str, today: datetime.date, rules: Rules = EN_US) -> int | None:
    """The date's format that a text takes where the time beside its date has no such hour.

    ``1/2/2026 13 PM`` and ``13 PM 1/2/2026`` are texts, and so is ``1/2/2026 14:30 PM``.
    """
    if not s[0].isdigit() or len(s) > _LONGEST or rules.marked.search(s) is None:
        return None
    for pattern, date, time in ((rules.date_time, 1, 2), (rules.time_date, 2, 1)):
        if (m := pattern.fullmatch(s)) and rules.marked.fullmatch(m[time]):
            day = _date(m[date], today, rules)
            if day is not None and int(re.split("[: ]", m[time])[0]) > 12:
                return day[1]
    return None


_DIGIT = re.compile(r"\d")


def _when(s: str, today: datetime.date, rules: Rules = EN_US) -> tuple[float, int | str] | None:
    """A date, a time or both, as typed: its serial and format."""
    if _DIGIT.search(s) is None:  # every form has a figure
        return None
    date = _date(s, today, rules)
    if date is not None:
        return float(date[0]), date[1]
    if _is_no_day(s, rules):
        return 60.0, 14
    found = month_year(s, rules)  # 1/0: January 2000
    if found is not None:
        return float(found[0]), found[1]
    time = _time(s, rules) or _hour(s, rules)
    if time is not None:
        return time
    both = _date_time(s, today, rules)
    return None if both is None else (both, 22)


def _is_no_day(s: str, rules: Rules) -> bool:
    """Whether a date is 29 February 1900, the day that year never had, Excel's serial 60."""
    pattern, order, _ = rules.dates[1 if rules.year_first else 0]
    m = pattern.fullmatch(s)
    day = dict(zip(order, m.groups(), strict=True)) if m else {}
    return day.get("y") == "1900" and int(day["m"]) == 2 and int(day["d"]) == 29


def _formula(field: str, rules: Rules = EN_US) -> str | None:
    """The formula a field holds, as Excel takes it and a file stores it, or ``None``.

    ``=``, ``+``, ``-`` and ``@`` start one (``+1+1`` is ``1+1``, ``@SUM(1)`` is ``SUM(1)``);
    ``=`` alone, ``==1``, text ending in an operator (``-5-``, ``=1+``, ``=A1:``) and unbalanced
    parentheses (``=SUM(``, ``=1)``) stay text, while ``=foo bar`` is a formula. Excel parses
    the formula; xlio does not, so this test of its shape follows the cases captured (captures
    ``text`` and ``text_forms``) and may differ from Excel's parser elsewhere.
    """
    if not field or field[0] not in "=+-@":
        return None
    body = rules.formula(field[1:] if field[0] in "=+@" else field)
    if not body or body[0] == "=" or body[-1] in "+-*/^&=<>,(:":
        return None
    if body.count("(") != body.count(")"):
        return None
    return body


def convert(
    field: str, options: ValueOptions, today: datetime.date, rules: Rules = EN_US
) -> Value | None:
    """A field as Excel holds it: (kind, value, number format), or ``None`` for no cell.

    Kinds: ``n`` (a float), ``str``, ``b`` (a bool), ``e`` (an error's text) and ``f`` (a
    formula's text, without the ``=``).
    """
    if field == "":
        return None
    if options.conversions == "none":
        return "str", field, 0
    s = field.strip(" ")  # spaces around a number are dropped; around text, kept
    upper = s.upper()
    if upper in ("TRUE", "FALSE") and s == field:
        return "b", upper == "TRUE", 0
    if upper in _ERRORS and s == field:
        return "e", upper, 0
    if upper in _NEWER_ERRORS and s == field:
        return "e", upper, 0
    keep = options.conversions == "keep"
    number = _number(s, keep, rules) if s else None
    if number is not None:
        return number
    when = _when(s, today, rules) if s else None
    if when is not None:
        return "n", when[0], when[1]
    if s and (dated := dated_text(s, today, rules)) is not None:
        return "str", field, dated
    if options.formulas == "formula":
        formula = _formula(field, rules)
        if formula is not None:
            return "f", formula, 0
    return "str", field, 0


# The workbook --------------------------------------------------------------------------------

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
_TYPES = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def _letters(col: int) -> str:
    out = ""
    while col:
        col, r = divmod(col - 1, 26)
        out = chr(65 + r) + out
    return out


def _text_xml(text: str) -> str:
    """Text as element content: XML's escapes, and OOXML's for characters XML cannot hold."""
    out = escape(text.replace("_x", "_x005F_x"))
    return re.sub(
        r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff￾￿]",
        lambda m: f"_x{ord(m[0]):04X}_",
        out,
    )


def _package(
    rows: Iterator[list[Value | None]],
    name: str,
    platform: _Platform,
) -> BinaryIO:
    """The workbook package, its sheet written row by row as the rows come.

    The package goes to a temporary file past a few megabytes (deleted when it is closed), so
    a large file's package is not held in memory beside its text and shared strings.
    """
    # Each text is written to the shared strings as it comes, without looking for an equal
    # one: a table of the texts met would cost far more than the file (a value reads the same).
    strings = tempfile.SpooledTemporaryFile(max_size=_SPOOL)  # noqa: SIM115
    count = 0
    formats: dict[int | str, int] = {0: 0}
    out = tempfile.SpooledTemporaryFile(max_size=_SPOOL)  # noqa: SIM115 - the workbook keeps it
    z = zipfile.ZipFile(out, "w", zipfile.ZIP_STORED)
    sheet = z.open("xl/worksheets/sheet1.xml", "w", force_zip64=True)
    sheet.write(f'<worksheet xmlns="{_MAIN}"><sheetData>'.encode())
    for r, values in enumerate(itertools.islice(rows, _MAX_ROW), 1):
        cells = []
        for c, value in enumerate(values[:_MAX_COL], 1):
            if value is None:
                continue
            kind, data, fmt = value
            style = formats.setdefault(fmt, len(formats))
            ref = f'r="{_letters(c)}{r}"' + (f' s="{style}"' if style else "")
            if kind == "n":
                cells.append(f"<c {ref}><v>{float(data)!r}</v></c>")  # type: ignore[arg-type]
            elif kind == "b":
                cells.append(f'<c {ref} t="b"><v>{int(bool(data))}</v></c>')
            elif kind == "e":
                cells.append(f'<c {ref} t="e"><v>{escape(str(data))}</v></c>')
            elif kind == "f":
                cells.append(f"<c {ref}><f>{_text_xml(str(data))}</f></c>")
            else:
                index, count = count, count + 1
                strings.write(
                    f'<si><t xml:space="preserve">{_text_xml(str(data))}</t></si>'.encode()
                )
                cells.append(f'<c {ref} t="s"><v>{index}</v></c>')
        if cells:
            sheet.write((f'<row r="{r}">' + "".join(cells) + "</row>").encode("utf-8"))
    sheet.write(b"</sheetData></worksheet>")
    sheet.close()
    custom = {code: 164 + i for i, code in enumerate(f for f in formats if isinstance(f, str))}
    xfs = "".join(
        f'<xf numFmtId="{custom[f] if isinstance(f, str) else f}" fontId="0" fillId="0"'
        ' borderId="0"' + (' applyNumberFormat="1"/>' if f else "/>")
        for f in formats
    )
    num_fmts = "".join(
        f'<numFmt numFmtId="{i}" formatCode="{escape(code, {chr(34): "&quot;"})}"/>'
        for code, i in custom.items()
    )
    styles = (
        f'<styleSheet xmlns="{_MAIN}">'
        + (f'<numFmts count="{len(custom)}">{num_fmts}</numFmts>' if custom else "")
        + f'<fonts count="1"><font><sz val="{_FONT_SIZES[platform]}"/><name val="Aptos Narrow"/>'
        "</font></fonts>"
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f'<cellXfs count="{len(formats)}">{xfs}</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )
    parts = {
        "[Content_Types].xml": (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.'
            'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{_TYPES}sheet.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{_TYPES}worksheet+xml"/>'
            f'<Override PartName="/xl/styles.xml" ContentType="{_TYPES}styles+xml"/>'
            f'<Override PartName="/xl/sharedStrings.xml" ContentType="{_TYPES}sharedStrings+xml"/>'
            "</Types>"
        ),
        "_rels/.rels": (
            f'<Relationships xmlns="{_PKG}"><Relationship Id="rId1" '
            f'Type="{_DOC}/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        ),
        "xl/workbook.xml": (
            f'<workbook xmlns="{_MAIN}" xmlns:r="{_DOC}"><sheets>'
            f'<sheet name="{escape(name, {chr(34): "&quot;"})}" sheetId="1" r:id="rId1"/>'
            "</sheets></workbook>"
        ),
        "xl/_rels/workbook.xml.rels": (
            f'<Relationships xmlns="{_PKG}">'
            f'<Relationship Id="rId1" Type="{_DOC}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{_DOC}/styles" Target="styles.xml"/>'
            f'<Relationship Id="rId3" Type="{_DOC}/sharedStrings" Target="sharedStrings.xml"/>'
            "</Relationships>"
        ),
        "xl/styles.xml": styles,
    }
    with z:
        for part, body in parts.items():
            z.writestr(part, body.encode("utf-8"))
        with z.open("xl/sharedStrings.xml", "w", force_zip64=True) as sst:
            sst.write(f'<sst xmlns="{_MAIN}">'.encode())
            strings.seek(0)
            while chunk := strings.read(1 << 20):
                sst.write(chunk)
            sst.write(b"</sst>")
        strings.close()
    out.seek(0)
    return out  # type: ignore[return-value]


_SEPARATOR_LINE = re.compile(r"[^\r\n]*")
_SEPARATOR = re.compile(r"sep *= *(.*)", re.I)


def _separator(text: str) -> tuple[str | None, int]:
    """The delimiter a first line ``sep=`` names, and where the rows start.

    Quotes around the line, spaces and capitals make no difference (capture ``region_csv_de``).
    Without a character after it, Excel splits at tabs; with several, too, and the line stays.
    """
    m = _SEPARATOR_LINE.match(text)
    line = m[0].strip(" ") if m else ""
    if len(line) > 1 and line[0] == line[-1] == '"':
        line = line[1:-1].strip(" ")
    named = _SEPARATOR.fullmatch(line)
    if m is None or named is None:
        return None, 0
    if len(named[1]) > 1:
        return "\t", 0
    end = m.end()
    return named[1] or "\t", end + (2 if text[end : end + 2] == "\r\n" else 1)


def _lines(
    text: str, options: CsvOptions, rules: Rules = EN_US, *, wide: bool = False
) -> Iterator[list[str]]:
    """The rows, a line past Excel's length continuing below (capture text_limits).

    ``wide``: the file has a UTF-16 mark, whose fields Excel splits at tabs whatever the region.
    """
    delimiter = options.delimiter
    if delimiter is None:
        delimiter, start = _separator(text)
        text = text[start:]
        delimiter = delimiter or ("\t" if wide else rules.list)
    for row in _records(text, delimiter, options.quote):
        if len(row) != 1 or len(row[0]) <= _LINE:
            yield row
        else:
            yield from ([row[0][i : i + _LINE]] for i in range(0, len(row[0]), _LINE))


def _read_bounded(stream: BinaryIO, limit: int) -> bytes:
    """The stream's bytes, read in chunks (a read of the limit's size would allocate it)."""
    chunks, size = [], 0
    while chunk := stream.read(1 << 20):
        size += len(chunk)
        if size > limit:
            raise LimitError(f"the file is larger than the limit of {limit} bytes")
        chunks.append(chunk)
    return b"".join(chunks)


def sheet_name_of(path: str | os.PathLike[str]) -> str:
    """The sheet's name Excel gives a file: its stem, brackets as parentheses, 31 characters."""
    stem = Path(path).stem
    return stem.replace("[", "(").replace("]", ")")[:31]


def read_csv(
    source: str | os.PathLike[str] | BinaryIO,
    options: CsvOptions | None = None,
    *,
    limits: ReadLimits | None = None,
    platform: object = None,
    regional_settings: object = None,
) -> Workbook:
    """Read a delimited text file as Excel opens it: a one-sheet :class:`Workbook`.

    Args:
        source: A path, or a binary file open for reading.
        options: How to read it (:class:`CsvOptions`); Excel's defaults when ``None``.
        limits: What reading may cost: the file's size is bounded by ``max_text_bytes``, and the
            workbook built from it by the other limits.
        platform: Which Excel opens it: ``"windows"``, ``"mac"``, or an object whose ``name`` is
            one of them (such as ``xlformat.Platform.MAC``); ``None`` (the default) is
            ``"windows"``, Excel for Windows. It decides
            the code page of a file without a byte order mark (unless
            ``TextOptions.fallback_encoding`` names one) and the size of the workbook's font,
            Aptos Narrow 12 on the Mac and 11 on Windows (capture ``csv_open``).
        regional_settings: The regional settings Excel opens it under: any object
            with the fields they are read by (``decimal_separator``, ``thousands_separator``,
            ``list_separator``, ``short_date``, ``long_date``, ``am_pm``, ``month_names``,
            ``short_month_names``, ``currency``, ``currency_pattern``,
            ``negative_currency_pattern``, ``two_digit_year_max``), each filled in:
            the list separator splits the file, and the others read its fields; ``None`` is en-US.

    Returns:
        The workbook, one sheet built by xlio (in memory, or in a temporary file past 8 MiB,
        deleted when the workbook is closed): its parts (``Workbook.parts``) are the ones xlio
        synthesizes for it, not a file's, and :func:`xlio.patch` cannot write it. When a file
        comes from people the caller does not trust and its fields go on to another program,
        ``TextOptions.formulas`` says when to read formulas as text.

    Raises:
        LimitError: The file is larger than ``limits.max_text_bytes``.
        TypeError: ``regional_settings`` lacks a field.
        ValueError: ``platform`` is not ``None``, ``"mac"`` or ``"windows"``, nor has such a
            name, or a field of ``regional_settings`` is ``None`` or not of its kind.
    """
    which, rules = _which(platform), rules_of(regional_settings, _which(platform))
    options = options or CsvOptions()
    limits = limits or ReadLimits()
    name, data = _source(source, options, limits)
    text = _decode(data, options, which)
    wide = options.encoding is None and data.startswith(b"\xff\xfe")
    del data
    today = options.today or _fresh.today()
    from xlio._entry import entered  # every field as convert_text converts it, opened

    rows = ([cast("Value | None", entered(f, options, today, "opened", which, 0, rules)[0])
             for f in row] for row in _lines(text, options, rules, wide=wide))  # fmt: skip
    return _built(_package(rows, name, which), limits)


def _which(platform: object) -> _Platform:
    """``"mac"`` or ``"windows"`` from ``platform=`` (``None`` is Windows)."""
    if platform is None:
        return "windows"
    named = platform if isinstance(platform, str) else getattr(platform, "name", None)
    if named == "mac":
        return "mac"
    if named == "windows":
        return "windows"
    raise ValueError(f"platform must be 'mac', 'windows' or an object so named: {platform!r}")


def _source(
    source: str | os.PathLike[str] | BinaryIO, options: TextOptions, limits: ReadLimits
) -> tuple[str, bytes]:
    """The sheet's name and the file's bytes, at most ``limits.max_text_bytes`` of them."""
    if isinstance(source, (str, os.PathLike)):
        with Path(source).open("rb") as f:
            return options.sheet_name or sheet_name_of(source), _read_bounded(
                f, limits.max_text_bytes
            )
    return options.sheet_name or "Sheet1", _read_bounded(source, limits.max_text_bytes)


def _built(package: BinaryIO, limits: ReadLimits) -> Workbook:
    """The workbook of a package xlio built from a text file."""
    from xlio._workbook import open as open_workbook

    workbook = open_workbook(package, limits=limits)
    workbook._plain_errors = _ERROR_TEXTS  # its own package: every code as text,
    workbook._errors = USUAL  # each its usual pair (capture error_kinds)
    return workbook


# Fixed-width text -----------------------------------------------------------------------------

FieldType = Literal["general", "text", "skip", "mdy", "dmy", "ymd", "myd", "dym", "ydm"]
_FIELD_TYPES = frozenset(("general", "text", "skip", "mdy", "dmy", "ymd", "myd", "dym", "ydm"))
_TEXT_FORMAT = 49  # "@"
_LINE_BREAK = re.compile(r"\r\n|\r|\n")


@dataclass(frozen=True)
class Field:
    """A field of a fixed-width line: where it starts and how Excel reads it.

    Excel's ``FieldInfo`` pair for ``Workbooks.OpenText`` with ``DataType:=xlFixedWidth``: a
    field runs from its start to the next field's, and the last to the end of the line.

    Attributes:
        start: The position of its first character in the decoded line, 0-based.
        type: ``"general"``, the conversions a CSV field gets; ``"text"``, the text as written
            (number format ``@``); ``"skip"``, not read, its cells not made; ``"mdy"``,
            ``"dmy"``, ``"ymd"``, ``"myd"``, ``"dym"``, ``"ydm"``: a date written in that order
            of month, day and year, or else read as ``"general"``.

    Raises:
        ValueError: ``start`` is not a non-negative ``int``, or ``type`` is not one of these.
    """

    start: int
    type: FieldType = "general"

    def __post_init__(self) -> None:
        if isinstance(self.start, bool) or not isinstance(self.start, int) or self.start < 0:
            raise ValueError(f"a field's start is a non-negative int, not {self.start!r}")
        if self.type not in _FIELD_TYPES:
            raise ValueError(f"not a field type: {self.type!r}")


@dataclass(frozen=True, kw_only=True)
class FixedWidthOptions(TextOptions):
    """How a fixed-width text file is read, as Excel's ``Workbooks.OpenText`` reads it.

    Attributes:
        fields: Where each field starts and its type. They are taken in the order of their
            starts, the later of two at one start winning, and a first field starting past 0
            gets a ``"general"`` field before it, as Excel does (capture ``fixed_width``).
            The default, one ``"general"`` field at 0, is what Excel does given none: each
            line one cell (case ``no breaks``).
        start_row: The line read into the first row (``StartRow``); the lines before it are
            not read.

    Raises:
        ValueError: ``fields`` is empty or holds something other than :class:`Field`, or
            ``start_row`` is not a positive ``int``.
    """

    fields: tuple[Field, ...] = (Field(0),)
    start_row: int = 1

    def __post_init__(self) -> None:
        fields = tuple(self.fields)
        if not fields or not all(isinstance(f, Field) for f in fields):
            raise ValueError(f"fields must be one or more Field values, not {self.fields!r}")
        object.__setattr__(self, "fields", fields)
        if isinstance(self.start_row, bool) or not isinstance(self.start_row, int):
            raise ValueError(f"start_row is a positive int, not {self.start_row!r}")
        if self.start_row < 1:
            raise ValueError(f"start_row is a positive int, not {self.start_row!r}")

    @classmethod
    def from_widths(
        cls, widths: Sequence[int], types: Sequence[FieldType] = (), **changes: object
    ) -> FixedWidthOptions:
        """Options whose fields are ``widths`` characters wide, one after the other.

        Args:
            widths: Each field's width, from position 0. The last field still takes the rest
                of the line, as Excel's does; to leave the rest unread, end with a ``"skip"``.
            types: Each field's type, in order; the fields without one are ``"general"``.
            **changes: Other options (``encoding=``, ``start_row=`` ...).

        Raises:
            ValueError: A width is not a positive ``int``, or there are more types than widths.
        """
        if len(types) > len(widths):
            raise ValueError("more types than widths")
        fields, start = [], 0
        for k, width in enumerate(widths):
            if isinstance(width, bool) or not isinstance(width, int) or width < 1:
                raise ValueError(f"a width is a positive int, not {width!r}")
            fields.append(Field(start, types[k] if k < len(types) else "general"))
            start += width
        return cls(fields=tuple(fields), **changes)  # type: ignore[arg-type]


def _breaks(fields: tuple[Field, ...]) -> list[tuple[int, FieldType]]:
    """The fields in order of their starts, as Excel takes them (capture ``fixed_width``)."""
    starts: dict[int, FieldType] = {0: "general"}
    for f in fields:
        starts[f.start] = f.type  # the later of two at one start wins (case "duplicate")
    return sorted(starts.items())


def _ordered_date(s: str, order: str, rules: Rules = EN_US) -> int | None:
    """The serial of a date written in ``order`` (``"dmy"`` ...), or ``None``."""
    m = rules.ordered_date.fullmatch(s)
    if m is None:
        return None
    parts = dict(zip(order, m.groups(), strict=True))
    year = rules.year(parts["y"])
    return _day(year, int(parts["m"]), int(parts["d"])) if year is not None else None


def _fixed_value(
    field: str,
    kind: FieldType,
    options: TextOptions,
    today: datetime.date,
    rules: Rules = EN_US,
) -> Value | None:
    """A fixed-width field as Excel holds it, by its type (capture ``fixed_width``).

    The spaces at its edges are dropped, its tabs kept.
    """
    s = field.strip(" ")
    if s == "":
        return None
    if kind == "text":
        return "str", s, _TEXT_FORMAT
    if kind not in ("general", "skip") and options.conversions != "none":
        serial = _ordered_date(s, kind, rules)
        if serial is not None:
            return "n", float(serial), 14
    return convert(s, options, today, rules)


def _text_lines(text: str) -> Iterator[str]:
    """The lines of a text, one at a time, without the line break that ends the last."""
    start = 0
    for m in _LINE_BREAK.finditer(text):
        yield text[start : m.start()]
        start = m.end()
    if start < len(text):
        yield text[start:]


def _fixed_rows(
    text: str, options: FixedWidthOptions, today: datetime.date, rules: Rules = EN_US
) -> Iterator[list[Value | None]]:
    """The rows of values, each line cut at the fields' starts.

    A line past Excel's length continues on the next row, as in a CSV file (not captured for
    fixed-width text).
    """
    breaks = _breaks(options.fields)
    for line in itertools.islice(_text_lines(text), options.start_row - 1, None):
        for piece in (line[i : i + _LINE] for i in range(0, max(len(line), 1), _LINE)):
            values = []
            for k, (start, kind) in enumerate(breaks):
                if kind == "skip":
                    continue
                end = breaks[k + 1][0] if k + 1 < len(breaks) else None
                values.append(_fixed_value(piece[start:end], kind, options, today, rules))
            yield values


def _decode_fixed(data: bytes, options: TextOptions) -> str:
    """The file's text as Excel opens it as fixed-width text (capture ``fixed_width``, Mac).

    A UTF-8 byte order mark is dropped and the rest read as Windows-1252, unless ``encoding``
    or ``fallback_encoding`` names one: Excel for Mac's ``open text file`` reads a file so when
    given no origin (cases ``utf-8`` and ``utf-8 bom``), where File > Open of a CSV file reads
    Mac Roman; Excel for Windows reads it the same. Its origin 65001 counts the characters of
    UTF-8, as ``encoding="utf-8"`` does (case ``utf-8 65001``).
    """
    if options.encoding is not None:
        text = data.decode(options.encoding, errors="replace")
        return text[1:] if text[:1] == "﻿" else text
    if data.startswith(b"\xef\xbb\xbf"):
        data = data[3:]
    elif data.startswith(b"\xff\xfe"):  # not captured: read as the mark says, as read_csv does
        return data[2:].decode("utf-16-le", errors="replace")
    if options.fallback_encoding is not None:
        text = data.decode(options.fallback_encoding, errors="replace")
    else:
        text = data.decode("cp1252", errors="xlio-same-code-point")
    return text.replace("\x00", "")


def read_fixed_width(
    source: str | os.PathLike[str] | BinaryIO,
    options: FixedWidthOptions | None = None,
    *,
    limits: ReadLimits | None = None,
    platform: object = None,
    regional_settings: object = None,
) -> Workbook:
    """Read a fixed-width text file as Excel opens it: a one-sheet :class:`Workbook`.

    Each line is cut into fields at ``options.fields``' starts, as Excel's
    ``Workbooks.OpenText`` with ``DataType:=xlFixedWidth`` cuts it; the spaces at a field's
    edges are dropped (tabs are kept, each one character), a field of spaces makes no cell, and
    each field is read by its type, a ``"general"`` field with a CSV field's conversions (see
    :func:`read_csv`). Excel for Mac and Excel for Windows read it alike
    (capture ``fixed_width``, on both platforms).

    Args:
        source: A path, or a binary file open for reading.
        options: The fields, and how to read them (:class:`FixedWidthOptions`); Excel's
            defaults when ``None``, each line one cell.
        limits: What reading may cost, as for :func:`read_csv`.
        platform: Which Excel opens it, as for :func:`read_csv`; it decides the workbook's
            font. Without an ``encoding`` (or a ``fallback_encoding``), a file is read as
            Windows-1252 on both platforms, a UTF-8 byte order mark dropped, as Excel for Mac
            reads it, so positions in a UTF-8 file count its bytes; with
            ``encoding="utf-8"``, they count characters.
        regional_settings: The regional settings its fields are read by: any object
            with the fields they are read by (``decimal_separator``, ``thousands_separator``,
            ``list_separator``, ``short_date``, ``long_date``, ``am_pm``, ``month_names``,
            ``short_month_names``, ``currency``, ``currency_pattern``,
            ``negative_currency_pattern``, ``two_digit_year_max``), each filled in, as for
            :func:`read_csv`; ``None`` is en-US. Captured under en-US's alone: another region's are
            read by the rules of a CSV field.

    Returns:
        The workbook, built by xlio as :func:`read_csv` builds one.

    Raises:
        LimitError: The file is larger than ``limits.max_text_bytes``.
        TypeError: ``regional_settings`` lacks a field.
        ValueError: ``platform`` is not ``None``, ``"mac"`` or ``"windows"``, nor has such a
            name, or a field of ``regional_settings`` is ``None`` or not of its kind.
    """
    which, rules = _which(platform), rules_of(regional_settings, _which(platform))
    options = options or FixedWidthOptions()
    limits = limits or ReadLimits()
    name, data = _source(source, options, limits)
    text = _decode_fixed(data, options)
    del data
    today = options.today or _fresh.today()
    return _built(_package(_fixed_rows(text, options, today, rules), name, which), limits)
