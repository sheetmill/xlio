"""What a region's settings make of a text: typed, pasted, or a field of a CSV file.

    uv run python -m capture.text_region cases REGION                      # list the inputs
    uv run python -m capture.text_region write ROUTE REGION JOB_ID OUT_DIR  # a Windows job
    uv run python -m capture.text_region read ROUTE REGION JOB_DIR RESULT_DIR
    uv run python -m capture.text_region mac REGION [ROUTE...]    # on the Mac, all or these

Regions (:data:`REGIONS`): ``de``, Germany's settings; ``en``, en-US, the control; ``iso``,
Germany's with the short date ``yyyy-MM-dd`` (Windows only); ``es``, Spain's; ``mx``, Mexico's.
``es`` and ``mx`` have the same inputs, with Spanish names and marks. Those of :data:`ALONE` have
inputs of their own. Times whose mark for the half day holds an ordinary space or either no-break
space: ``spaced``, en-US's settings with the marks ``a. m.`` and ``p. m.``, ordinary spaces in them
(Mac only), and on Windows alone ``ar`` and ``co``, Argentina's and Colombia's with a narrow
no-break space in them, and ``vorm``, Mexico's with the marks ``vorm.`` and ``nachm.``.
Hours alone, months with a year or a day after a slash, and codes that look like them: ``times_en``
and ``times_de``, en-US's settings and Germany's, with ``more_en`` and ``more_mx`` beside them;
what may close a mark: ``ends_en``, ``ends_de`` and ``ends_es``, Spain's. A Windows job names its
region, or single settings, in its manifest ("Regional settings" in the job format, version 1:
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md);
on the Mac, Excel is started under the region by whoever runs this script,
who gives the settings in ``CAPTURE_LOCALE`` (``chart_theme_version.regional_settings`` says how
each is read), copied into the header. The language of Excel stays English.

Routes: ``keys`` types each input into its cell in edit mode, ending with Enter; ``paste`` pastes it
at the cell with Ctrl+V (Command+V); ``csv`` opens files as a person does (``Workbooks.Open`` with
``Local``; ``open workbook`` on the Mac). An entry's workbook is saved as an ``.xlsx`` copy, and
each input's row says what that copy stores in its cell. **Windows writes a currency format's code
in en-US's layout when a job saves the copy, whatever the region**, so the format's id is given
beside its code. Results: ``region_<route>_<region>.tsv``, in ``tests/captures/`` and its
``windows/``.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import os
import re
import sys
import time
from collections.abc import Mapping
from pathlib import Path
from typing import Any

from capture import cli
from capture.chart_theme_version import regional_settings
from capture.csv_job import COLUMNS, REQUIRES, _open_on_the_mac
from capture.csv_job import rows as csv_rows
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import TARGETS, Input, _osascript, _quoted, _stopped, escape

_LATIN = {
    "sList": ";", "sDecimal": ",", "sThousand": ".", "sCurrency": "$", "iCurrency": "2",
    "iNegCurr": "9", "sLongDate": "dddd, d 'de' MMMM 'de' yyyy", "sDate": "/", "iDate": "1",
    "s1159": "a.\u202fm.", "s2359": "p.\u202fm.",
}  # fmt: skip
REGIONS: dict[str, dict[str, object]] = {
    "de": {"region": "de-DE"},
    "en": {},
    "iso": {"region": "de-DE",
            "regional_settings": {"sShortDate": "yyyy-MM-dd", "sDate": "-", "iDate": "2"}},
    "es": {"region": "es-ES"},
    "mx": {"region": "es-MX"},
    "spaced": {},
    "ar": {"regional_settings": {
        "LocaleName": "es-AR", "iCountry": "54", **_LATIN, "sShortDate": "d/M/yyyy",
        "sTimeFormat": "HH:mm:ss", "iFirstDayOfWeek": "0",
    }},
    "co": {"regional_settings": {
        "LocaleName": "es-CO", "iCountry": "57", **_LATIN, "sShortDate": "d/MM/yyyy",
        "sTimeFormat": "h:mm:ss\u202ftt", "iFirstDayOfWeek": "6",
    }},
    "vorm": {"region": "es-MX", "regional_settings": {"s1159": "vorm.", "s2359": "nachm."}},
    "times_en": {},
    "times_de": {"region": "de-DE"},
    "more_en": {},
    "more_mx": {"region": "es-MX"},
    "ends_en": {},
    "ends_de": {"region": "de-DE"},
    "ends_es": {"region": "es-ES"},
}  # fmt: skip
ROUTES = ("keys", "paste", "csv")
GENERAL = [
    # numbers
    "1.5", "1,5", "1.234", "1,234", "1.234,5", "1,234.5", "1.234.567", "1,234,567", "1.23",
    "1,23", "1.2345", "1,2345", "12.34.56", "-1,5", "-1.5", "-1,234", "-1.234", "1,5-", "1.5-",
    "(1,5)", "(1.5)", "(1.234,5)", "(1,234.5)", "+1,5", ",5", ".5", "5,", "5.", "1,5E3", "1.5E3",
    "1 234,5", "1'234,5", "1.0", "2.00", "1 1/2",
    # percentages
    "12,5%", "12.5%", "%12,5", "12,5 %", "1.000%", "1,000%", "-12,5%",
    # currency
    "5 €", "€5", "5€", "€ 5", "-5 €", "-€5", "€-5", "5- €", "5 €-", "(5 €)", "(€5)", "+5 €",
    "1.234 €", "1.234,50 €", "1,234.50 €", "€1.234,50", "€1,234.50", "$5", "$ 5", "5 $", "5$",
    "-$5", "$-5", "($5)", "-$1,234.5", "-5 $", "$1,234.50", "5 EUR", "EUR 5", "£5", "5 £",
    # dates in figures
    "1.2.2026", "13.1.2026", "1/2/2026", "13/1/2026", "1/13/2026", "1-2-2026", "1.2.26", "1.2.3",
    "1.2.", "31.12.", "31.12.2026", "12.31.2026", "2026-02-01", "2026/02/01", "2026.2.1",
    "26-02-01", "1.2/2026", "1.2", "31.12", "12.32", "1/2", "2/13", "13/2", "1/32", "2/00", "2/0",
    "1/0", "2.0", "1/2/49", "1/2/50", "1.2.50", "29.2.1900", "2/29/1900", "30.2.2026",
    # dates with a month's name
    "5. März 2026", "5 März 2026", "5.März.2026", "5. Mrz 2026", "5-Mrz-2026", "5-Mär-26",
    "5-Mrz", "5. Mai", "5 Mai", "5-Mai", "5. Mai 26", "Mai 2026", "Mai 26", "Mai-26", "Mai 5",
    "Mai-5", "Mrz 2026", "Jan-26", "Jan 2", "Jan 2, 2026", "January 2, 2026", "2-Jan-2026",
    "2 January 2026", "2. January 2026", "January 2026", "Januar 2026", "2 Jan", "2. Jan",
    "5-Dez-2026", "5-Dec-2026", "5-Sept-2026", "5-Septe-2026", "5-Ja-2026", "5-Fbr-2026",
    "5-Okto-2026", "5-Octo-2026", "5-Mz-2026", "5-Mrc-2026", "5. Jan. 2026", "2026 Jan 5",
    "Donnerstag, 5. März 2026", "Do, 5. März 2026", "Thursday, March 5, 2026", "5/Jan/2026",
    "5-JAN-2026",
    # times
    "13:45", "1:45 PM", "1:45 p", "13:45:30,5", "13:45:30.5", "13.45", "13:45 Uhr",
    "1.2.2026 13:45", "1.2.2026 1:45 PM", "1/2/2026 13:45", "5. Mai 2026 13:45", "2-Jan 13:45",
    "13:45 1.2.2026",
    # formulas
    "=1,5+1", "=1.5+1", "=SUM(1;2)", "=SUM(1,2)", "=SUM(1,5;2)", "=SUM(1.5,2)", "=SUM(1.5;2)",
    "={1;2}", "={1\\2}", "={1,2}", "={1.2}", "=SUM({1,5;2})", '=TEXT(1,5;"0,0;x")',
    '=TEXT(1.5,"0.0;x")', "=SUM(A1;B1)", "=SUM(A1,B1)", "+1,5+1", "-1,5+1", "-1.5+1", '=1,5&""',
    '=1.5&""', "=-,5+1", "=1.234,5+1", "=SUM((A1;B1))", "=SUM((A1,B1))",
    # logicals and errors
    "TRUE", "WAHR", "#N/A", "#NV", "abc",
]  # fmt: skip
FORMATTED = {
    "percent": ["0,5", "0.5", "50,5", "50.5", "5%", "12abc", "1.2.", "abc", "-0.5", "-0,5", "1.5"],
    "date": ["1.2.2026", "1/2", "13:45", "1,5", "1.5", "5 €"],
    "fixed2": ["1,5", "1.005", "5 €", "1/2", "12,5%"],
    "text": ["1,5", "1.2.2026"],
}
# The same for Spanish: the forms of German with Spain's and Mexico's names, marks and currencies.
SPANISH = [
    # numbers
    "1.5", "1,5", "1.234", "1,234", "1.234,5", "1,234.5", "1.234.567", "1,234,567", "1.23",
    "1,23", "1.2345", "1,2345", "12.34.56", "-1,5", "-1.5", "-1,234", "-1.234", "1,5-", "1.5-",
    "(1,5)", "(1.5)", "(1.234,5)", "(1,234.5)", "+1,5", ",5", ".5", "5,", "5.", "1,5E3", "1.5E3",
    "1 234,5", "1 234.5", "1'234,5", "1.0", "2.00", "1 1/2",
    # percentages
    "12,5%", "12.5%", "%12,5", "%12.5", "12,5 %", "12.5 %", "1.000%", "1,000%", "-12,5%",
    # currency
    "5 €", "€5", "5€", "€ 5", "-5 €", "-€5", "€-5", "5- €", "5 €-", "(5 €)", "(€5)", "+5 €",
    "1.234 €", "1.234,50 €", "1,234.50 €", "€1.234,50", "€1,234.50", "$5", "$ 5", "5 $", "5$",
    "-$5", "$-5", "($5)", "-$1,234.5", "-5 $", "$1,234.50", "$1.234,50", "1,50 €", "$1.50",
    "5 EUR", "EUR 5", "5 MXN", "MXN 5", "$5 MXN", "£5", "5 £", "5 pts",
    # dates in figures
    "1/2/2026", "13/1/2026", "1/13/2026", "1-2-2026", "13-1-2026", "1.2.2026", "13.1.2026",
    "1/2/26", "1/2/3", "1.2.3", "1/2/", "31/12/2026", "12/31/2026", "2026-02-01", "2026/02/01",
    "2026.2.1", "26-02-01", "1-2/2026", "1.2", "31.12", "1/2", "31/12", "2/13", "13/2", "1/32",
    "12/32", "2/00", "2/0", "1/0", "1-2", "2.0", "1/2/49", "1/2/50", "29/2/1900", "2/29/1900",
    "30/2/2026",
    # dates with a month's name
    "5 de marzo de 2026", "5 de marzo", "5 marzo 2026", "5 mar 2026", "5-mar-2026", "5-mar-26",
    "5-mar", "5/mar/2026", "5. marzo 2026", "5.mar.2026", "5 mayo", "5-mayo", "5 mayo 26",
    "mayo 2026", "mayo de 2026", "mayo 26", "mayo-26", "mayo 5", "mayo-5", "mayo 5, 2026",
    "mar 2026", "mar-26", "ene-26", "ene 2", "ene 2, 2026", "Jan-26", "Jan 2, 2026",
    "January 2, 2026", "2-Jan-2026", "2 January 2026", "enero 2026", "January 2026", "2 ene",
    "2 Jan", "5-dic-2026", "5-Dec-2026", "5-abr-2026", "5-Apr-2026", "5-ago-2026", "5-Aug-2026",
    "5-sep-2026", "5-sept-2026", "5-septi-2026", "5-Sept-2026", "5-en-2026", "5-febr-2026",
    "5-octu-2026", "5-setiembre-2026", "5 ene. 2026", "2026 ene 5", "5-ENE-2026",
    "jueves, 5 de marzo de 2026", "jue, 5 mar 2026", "jueves 5 de marzo de 2026",
    "Thursday, March 5, 2026",
    # times
    "13:45", "1:45 PM", "1:45 AM", "1:45 p", "1:45 p. m.", "1:45 p.m.", "1:45 pm",
    "1:45 a. m.", "1:45 a.m.", "1:45 p.\u00a0m.", "1:45 p.\u202fm.", "1:45:30 p. m.",
    "13:45:30,5", "13:45:30.5", "13.45", "13:45 h", "1/2/2026 13:45", "1/2/2026 1:45 PM",
    "1/2/2026 1:45 p. m.", "1/2/2026 1:45 p.m.", "1-2-2026 13:45", "5 mayo 2026 13:45",
    "2-ene 13:45", "13:45 1/2/2026",
    # formulas
    "=1,5+1", "=1.5+1", "=SUM(1;2)", "=SUM(1,2)", "=SUM(1,5;2)", "=SUM(1.5,2)", "=SUM(1.5;2)",
    "={1;2}", "={1\\2}", "={1,2}", "={1.2}", "=SUM({1,5;2})", '=TEXT(1,5;"0,0;x")',
    '=TEXT(1.5,"0.0;x")', "=SUM(A1;B1)", "=SUM(A1,B1)", "+1,5+1", "-1,5+1", "-1.5+1", '=1,5&""',
    '=1.5&""', "=-,5+1", "=1.234,5+1", "=SUM((A1;B1))", "=SUM((A1,B1))",
    # logicals and errors
    "TRUE", "VERDADERO", "FALSO", "#N/A", "#N/D", "#¡VALOR!", "abc",
]  # fmt: skip
SPANISH_FORMATTED = {
    "percent": ["0,5", "0.5", "50,5", "50.5", "5%", "12abc", "1/2", "1/2/2026", "abc", "-0.5",
                "-0,5", "1.5"],
    "date": ["1/2/2026", "1/2", "13:45", "1,5", "1.5", "5 €", "$5", "1:45 p. m."],
    "fixed2": ["1,5", "1.005", "5 €", "$5", "1/2", "12,5%", "12.5%"],
    "text": ["1,5", "1/2/2026"],
}  # fmt: skip
_SPACES = (" ", "\u00a0", "\u202f")
HALF_DAYS = [
    *(f"{form.format(space)}" for form in ("1:45 p.{}m.", "1:45 a.{}m.", "1:45:30 p.{}m.",
                                           "1/2/2026 1:45 p.{}m.") for space in _SPACES),
    "1:45 PM", "1:45 p.m.", *(f"1:45{space}p.{space}m." for space in _SPACES[1:]),
    *(f"1:45{space}PM" for space in _SPACES[1:]),
]  # fmt: skip
"""Times with marks for the half days, by the space in them and before them."""
OTHER_MARKS = ["1:45 nachm.", "1:45 vorm.", "1:45 nachm", "1:45 pm", "1:45 p", "1:45 AM"]
_MARKS = ("AM", "PM", "am", "pm", "a", "p", "P", "a.", "p.", "A.M.", "P.M.")
TIMES = [
    # an hour alone, and codes that look like one
    *(f"2{space}{mark}" for mark in _MARKS for space in (" ", "")),
    "0 AM", "0 PM", "0 a", "12 AM", "12 PM", "12 a", "12 p", "13 PM", "13 p", "24 PM", "24 a",
    "11 p", "02 PM", "012 PM", "2  PM", "5 A", "12 P", "7a", "3 B", "5A", "12P", "10 p", "10p",
    "A 5", "5 a b", "2 P M", "2 x", "1.5 PM", "2,000 PM", "-2 PM", "+2 PM",
    # with minutes
    "2:30 PM", "2:30PM", "2:30pm", "2:30 p", "2:30p", "2:30 P", "2:30 a", "2:30a", "2:30 p.",
    "2:30 p.m.", "2:30 x", "2:30  PM", "2:3 PM", "2:3 p", "2:3p", "2: PM", "2:30:15 PM",
    "2:30:15PM", "2:30:15 p", "2:30:15p", "14:30 PM", "14:30 p", "0:30 PM", "0:30 a", "12:30 a",
]  # fmt: skip
_MONTH_FORMS = [
    "{m}/2026", "{m}/26", "2026/{m}", "26/{m}", "5/{m}", "5/{m}/2026", "5/{m}/26", "{m}/5",
    "{m}/5/2026", "2026/{m}/5", "2026-{m}-5", "{l}/2026", "5/{l}", "5/{l}/2026", "{m} / 2026",
    "5 / {m} / 2026", "5/{m}-2026", "5-{m}/2026", "5/{m} 2026", "5 {m}/2026", "5-{m} 2026",
    "5 {m}-2026", "2026-{m}", "2026 {m}", "{m}/0", "{m}/00", "{m}/1", "{m}/13", "{m}/32", "{m}/99",
    "32/{m}", "5/{m}/2026 14:30", "{m}/2026 14:30",
]  # fmt: skip
_DATED = [
    "{d} 2 PM", "{d} 2PM", "{d} 2 p", "{d} 2p", "{d} 2:30 p", "{d} 2:30p", "{d} 2:30PM",
    "{d} 13 PM", "{d} 2:3", "2 PM {d}", "2PM {d}", "2 p {d}", "2:30 PM {d}", "2:30 p {d}",
    "5-{m}-2026 2 PM", "5/{m}/2026 2 PM", "{m}/2026 2 PM", "2 PM 5-{m}-2026",
]  # fmt: skip


MORE = [
    "Mar-32", "Mar 32", "Mar-0", "Mar 00", "Mar-99", "Mar-5", "Feb/30", "5 - Mar - 2026",
    "5 - Mar", "Mar - 2026", "5 /Mar/ 2026", "1 / 2 / 2026", "1 - 2 - 2026", "1 / 2", "5-Mar 2 PM",
    "5/Mar 14:30", "1/2 2 PM", "2 PM 1/2", "Mar/5 2 PM", "1/2/2026 24 PM", "1/2/2026 14:30 PM",
    "1/2/2026 99 PM", "5-Mar-2026 13 PM", "13 PM 1/2/2026", "1/2/2026 13 p", "1/2/2026 abc",
    "1/2/2026 13", "2:3:4", "2:30:5 PM", "25:3", "24:3", "=2 PM", "=1 2", "=A1 B1", "2 PM 5",
    "2:30 PM 5", "2 AM.", "2 PM.",
]  # fmt: skip
MORE_MX = [
    "2 p. m.", "2 p.m.", "2p. m.", "2:30p. m.", "2:30 p. m.", "2:30:15 p. m.", "2 p", "2 p.",
    "2 a. m.", "0 p. m.", "12 a. m.", "13 p. m.", "1/2/2026 2 p. m.", "2 p. m. 1/2/2026",
    "2:30 p. m. 1/2/2026", "1/2/2026 13 p. m.", "2 PM", "2 pm", "2:30PM", "2:30 p", "2:30 p.",
    "mar/2026", "mar/26", "mar/5", "5/mar", "5 / mar / 2026", "marzo/2026", "mar-32", "ene/2026",
    "2 P. M.",
]  # fmt: skip

# What may stand after a mark for the half day: a point, a comma, at the end or before a date.
_ENDS = [
    "2 PM.", "2 p.", "2:30 p.", "2:30 PM.", "2:30:15 PM.", "2 PM,", "2 p,", "2:30 p,", "2:30 PM,",
    "2:30:15 PM,", "2 PM ,", "2 PM .", "2:30 PM ,", "2:30 PM .", "2 PM..", "2 PM,,", "2 PM.,",
    "2 PM. {d}", "2 PM, {d}", "2:30 PM. {d}", "2:30 PM, {d}", "2 PM , {d}", "{d} 2 PM.",
    "{d} 2 PM,", "{d} 2:30 PM.", "{d} 2:30 PM,", "{d} 2:30 PM ,", "13 PM,", "{d} 13 PM.",
    "{d} 13 PM,", "14:30,", "14:30.", "14:30 ,", "{d} 14:30,", "2 PM;",
]  # fmt: skip
_SPANISH_ENDS = ["2 p. m.", "2 p. m..", "2 p. m.,", "2:30 p. m.,", "2 p. m., {d}", "{d} 2 p. m.,"]


def _times(date: str, short: str, long: str) -> list[str]:
    return [*TIMES, *(x.format(d=date, m=short, l=long) for x in (*_MONTH_FORMS, *_DATED))]


_LIKE_TIMES = {
    "percent": ["2 PM", "2:30PM"], "date": ["2 PM", "2:30PM"], "fixed2": ["2 PM"], "text": ["2 PM"],
}  # fmt: skip
SAVED = ("type", "value", "formula", "format_id", "number_format", "quote_prefix", "box")
"""What a saved copy stores in an input's cell, and whether Excel asked something first."""


ALONE = {
    "spaced": HALF_DAYS,
    **{key: [*HALF_DAYS, *OTHER_MARKS] for key in ("ar", "co", "vorm")},
    "times_en": _times("1/2/2026", "Mar", "March"),
    "times_de": _times("1.2.2026", "Mrz", "März"),
    "more_en": MORE,
    "more_mx": MORE_MX,
    "ends_en": [x.format(d="1/2/2026") for x in _ENDS],
    "ends_de": [x.format(d="1.2.2026") for x in _ENDS],
    "ends_es": [x.format(d="1/2/2026") for x in (*_ENDS, *_SPANISH_ENDS)],
}
"""The regions with inputs of their own, whose CSV route opens these texts alone."""


def general(region: str) -> list[str]:
    """The texts entered into General cells, and the fields of the CSV route's first file."""
    if region in ALONE:
        return ALONE[region]
    return SPANISH if region in ("es", "mx") else GENERAL


def inputs(region: str = "de") -> list[Input]:
    """Every input of a region, its target format and its cell."""
    if region in ALONE:
        formatted = _LIKE_TIMES if region.startswith("times_") else {}
    else:
        formatted = SPANISH_FORMATTED if region in ("es", "mx") else FORMATTED
    pairs = [("general", t) for t in general(region)]
    pairs += [(target, t) for target, texts in formatted.items() for t in texts]
    return [
        Input(f"r{k:03d}", target, text, f"{TARGETS[target][0]}{2 + 2 * k}")
        for k, (target, text) in enumerate(pairs)
    ]


def _field(text: str) -> str:
    return '"' + text.replace('"', '""') + '"' if re.search('[,;"\t]', text) else text


def files(region: str = "de") -> dict[str, tuple[str, bytes]]:
    """Case -> (file name, bytes) of the CSV route."""
    mark = b"\xef\xbb\xbf"
    words = "ä;ö,ß;é\r\n"
    out: dict[str, bytes] = {
        "fields": mark + "".join(_field(t) + "\r\n" for t in general(region)).encode("utf-8"),
        "split": b'a;b,c\td\r\n1,5;2.5\r\n"x;y";"x,y"\r\n"a""b";c\r\n"1,5","2.5"\r\nx"y;z"\r\n',
        "words windows-1252": words.encode("cp1252"),
        "words mac roman": words.encode("mac_roman"),
        "words utf-8": words.encode("utf-8"),
        "words utf-8 mark": mark + words.encode("utf-8"),
        "words utf-16-le mark": b"\xff\xfe" + words.encode("utf-16-le"),
    }
    body = "1,5;2.5|3\t4 5\r\nx;y,z|w\r\n"
    for case, line in {
        "semicolon": "sep=;", "comma": "sep=,", "tab": "sep=\t", "pipe": "sep=|", "space": "sep= ",
        "capitals": "SEP=|", "two": "sep=|;", "trailing": "sep=|||", "quoted": '"sep=|"',
        "none": "sep=", "indented": " sep=|", "spaced": "sep = |", "letter": "sep=x",
        "quote": 'sep="',
    }.items():  # fmt: skip
        out[f"sep {case}"] = f"{line}\r\n{body}".encode()
    out["sep second line"] = f"a|b\r\nsep=|\r\n{body}".encode()
    out["sep twice"] = f"sep=|\r\nsep=;\r\n{body}".encode()
    out["sep line feed"] = f"sep=|\n{body}".encode()
    out["sep return"] = b"sep=|\r1|2\r3|4\r"
    out["sep utf-8 mark"] = mark + f"sep=|\r\n{body}".encode()
    out["sep utf-16-le mark"] = b"\xff\xfe" + f"sep=|\r\n{body}".encode("utf-16-le")
    out["sep alone"] = b"sep=|"
    if region in ALONE:
        out = {"fields": out["fields"]}
    return {case: (f"xlio_region_{k:02d}.csv", data) for k, (case, data) in enumerate(out.items())}


def suite(route: str, region: str) -> str:
    if route not in ROUTES or region not in REGIONS:
        sys.exit(f"the routes are {ROUTES}, the regions {tuple(REGIONS)}")
    return f"region_{route}_{region}"


def entry_steps(
    route: str, name: str, items: list[Input], targets: Mapping[str, tuple[str, str | None]]
) -> list[dict[str, object]]:
    """A job's steps: a new workbook, its columns formatted, each input entered, a copy saved."""
    steps: list[dict[str, object]] = [{"op": "new_workbook"}]
    for column, code in targets.values():
        if code is not None:
            steps.append({"op": "format", "range": f"{column}:{column}", "number_format": code})
    for item in items:
        asks = {"alerts": True} if item.text[0] in "=+-(" else {}
        if route == "keys":
            steps.append({"op": "type_keys", "id": item.key, "range": item.ref,
                          "text": [item.text, {"key": "enter"}], **asks})  # fmt: skip
        else:
            steps.append({"op": "press_keys", "id": item.key, "select": item.ref,
                          "keys": [{"paste": item.text}], **asks})  # fmt: skip
    return [*steps, {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"}]


def manifest(route: str, region: str, job_id: str) -> dict[str, object]:
    """The Windows job of one route under one region."""
    books: list[dict[str, object]] = []
    if route == "csv":
        for k, (name, _) in enumerate(files(region).values()):
            save = {"op": "save_as", "name": f"case{k:02d}.saved.xlsx", "format": "xlsx"}
            books.append({"file": name, "steps": [{"op": "open", "local": True}, save]})
    else:
        books.append({"steps": entry_steps(route, suite(route, region), inputs(region), TARGETS)})
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": f"texts read by a region's settings: route {route}, region {region}",
        "requires": REQUIRES,
        "limits": {"job_seconds": 3000, "step_seconds": 300},
        "audit": False,
        **REGIONS[region],
        "workbooks": books,
    }


def write(route: str, region: str, job_id: str, out: Path) -> Path:
    """A Windows job's folder."""
    suite(route, region)
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    text = json.dumps(manifest(route, region, job_id), indent=1, ensure_ascii=False)
    (folder / "job.json").write_text(text + "\n", encoding="utf-8")
    if route == "csv":
        for name, data in files(region).values():
            (folder / "files" / name).write_bytes(data)
    return folder


def saved(book: object, item: Input) -> list[str]:
    """:data:`SAVED` for ``item``, but the box, from a saved copy."""
    import xlio

    assert isinstance(book, xlio.Workbook)
    row, col = int(item.ref[1:]), ord(item.ref[0]) - 64
    cell = {(c.row, c.column): c for c in book.sheets[0].cells(item.ref)}.get((row, col))
    if cell is None:
        return ["blank", "", "", "", "", ""]
    fmt = book.styles.cell_formats[cell.style]
    return [
        str(cell.type),
        "" if cell.value is None else escape(repr(cell.value)),
        "" if cell.formula is None else escape(cell.formula.text or ""),
        str(fmt.number_format_id),
        escape(fmt.number_format or ""),
        str(int(fmt.quote_prefix)),
    ]


def entry_lines(outcome: dict[str, Any], result: Path, name: str, items: list[Input]) -> list[str]:
    """What a job's saved copy holds of each input, and whether Excel asked something."""
    import xlio

    lines: list[str] = []
    steps = {s.get("id"): s for s in outcome["workbooks"][0]["steps"]}
    copy = (result / "artifacts" / f"{name}.xlsx").read_bytes()
    with xlio.open(io.BytesIO(copy)) as book:
        for item in items:
            step = steps[item.key]
            if step.get("status") != "ok":
                sys.exit(f"{item.key} {item.text!r}: {step.get('status')} {step.get('error')}")
            asked = step["result"].get("dialogs") or step["result"].get("boxes")
            lines.append("\t".join([item.key, item.target, escape(item.text),
                                    *saved(book, item), str(int(bool(asked)))]))  # fmt: skip
    return lines


def _write(route: str, region: str, folder: Path, head: list[str], lines: list[str]) -> Path:
    first = COLUMNS if route == "csv" else ["key", "target", "input", *SAVED]
    out = folder / f"{suite(route, region)}.tsv"
    write_capture(out, [*head, "\t".join(first), *lines])
    return out


def read(route: str, region: str, job: Path, result: Path) -> Path:
    """``tests/captures/windows/region_<route>_<region>.tsv`` and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines: list[str] = []
    if route == "csv":
        for k, case in enumerate(files(region)):
            lines += csv_rows(case, result / "artifacts" / f"case{k:02d}.saved.xlsx")
    else:
        lines = entry_lines(outcome, result, suite(route, region), inputs(region))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = _write(route, region, CAPTURES / "windows", [
        f"# suite: {suite(route, region)}",
        "# generator: capture/text_region.py",
        "# method: the job beside this file, under the region it names; each saved .xlsx copy read",
        "#   for what it stores (a currency format's code is en-US's layout in a job's copy)",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
    ], lines)  # fmt: skip
    out.with_suffix(".job.json").write_bytes((job / "job.json").read_bytes())
    return out


def _typed(text: str) -> list[str]:
    """System Events lines typing ``text``: what a US keyboard lacks is pasted while editing."""
    lines: list[str] = []
    for run in re.split(r"([ -~]+)", text):
        if re.fullmatch(r"[ -~]+", run):
            lines += [f"keystroke {_quoted(run)}", "delay 0.05"]
        elif run:
            lines += [f"set the clipboard to {_quoted(run)}", 'keystroke "v" using command down',
                      "delay 0.15"]  # fmt: skip
    return [*lines, "key code 36"]


def _declined() -> int:
    """Decline what Excel asks and leave the cell's edit: 1 if it asked, else 0.

    An offered correction is answered No, and the box that then says what is wrong OK; a box can
    follow another, so each is looked for again until there is none.
    """
    for asked in range(6):
        pressed = _osascript(
            'delay 0.3\ntell application "System Events" to tell process "Microsoft Excel"\n'
            'set boxes to windows whose subrole is "AXDialog"\n'
            'if (count of boxes) is 0 then return "none"\nset w to item 1 of boxes\n'
            'repeat with b in {"No", "OK"}\nif exists button b of w then\n'
            "click button b of w\nreturn b as text\nend if\nend repeat\nend tell\n"
            'return "neither"'
        ).stdout.strip()
        if pressed not in ("No", "OK"):
            _osascript('tell application "System Events" to key code 53\ndelay 0.3')
        if pressed == "none":
            return int(asked > 0)
    sys.exit("a box does not close")


def mac_entries(
    route: str, name: str, items: list[Input], targets: Mapping[str, tuple[str, str | None]]
) -> list[str]:
    """Every input entered in Excel for Mac, and what the saved copy stores."""
    import xlio

    copy = CONTAINER / f"xlio_{name}.xlsx"
    copy.unlink(missing_ok=True)
    setup = ['tell application "Microsoft Excel"', "set display alerts to true",
             "set enable autocomplete to false", "activate", "make new workbook",
             "delay 1"]  # fmt: skip
    setup += [f'set number format of range "{column}:{column}" of active sheet to '
              f"{_quoted(code.replace('m/d/yyyy', 'm/d/yy'))}"
              for column, code in targets.values() if code is not None]  # fmt: skip
    boxes: dict[str, int] = {}
    try:
        made = _osascript("\n".join([*setup, "end tell"]))
        if made.returncode:
            sys.exit(made.stderr.strip())
        for item in items:
            picked = _osascript(
                'tell application "Microsoft Excel"\nactivate\n'
                f"select range {_quoted(item.ref)} of active sheet\ndelay 0.15\n"
                "return (first row index of active cell) as text\nend tell"
            )
            if picked.stdout.strip() != item.ref[1:]:  # as while a cell is edited
                sys.exit(f"stopped at {item.key}: {picked.stdout} {picked.stderr}")
            if why := _stopped():
                sys.exit(f"stopped at {item.key}: {why}")
            keys = _typed(item.text) if route == "keys" else [
                f"set the clipboard to {_quoted(item.text)}", 'keystroke "v" using command down'
            ]  # fmt: skip
            sent = _osascript('tell application "System Events"\n' + "\n".join(keys)
                              + "\nend tell\ndelay 0.35")  # fmt: skip
            if sent.returncode:
                sys.exit(f"stopped at {item.key}: {sent.stderr.strip()}")
            if item.text[0] in "=+-(":
                boxes[item.key] = _declined()
        _osascript('tell application "Microsoft Excel"\nset display alerts to false\nsave workbook '
                   f"as active workbook filename {_quoted(str(copy))} file format workbook normal "
                   "file format\nend tell")  # fmt: skip
    finally:
        _osascript('tell application "Microsoft Excel"\nset display alerts to false\nclose active '
                   "workbook saving no\nset display alerts to true\nend tell")  # fmt: skip
    with xlio.open(copy) as book:
        lines = ["\t".join([i.key, i.target, escape(i.text), *saved(book, i),
                            str(boxes.get(i.key, 0))]) for i in items]  # fmt: skip
    copy.unlink(missing_ok=True)
    return lines


def _mac_files(region: str) -> list[str]:
    """Every CSV file opened in Excel for Mac, read from its saved copy."""
    lines: list[str] = []
    copy = CONTAINER / "xlio_region_copy.xlsx"
    for case, (name, data) in files(region).items():
        src = CONTAINER / name
        try:
            src.write_bytes(data)
            copy.unlink(missing_ok=True)
            error = _open_on_the_mac(src, copy)
            lines += csv_rows(case, None, error) if error else csv_rows(case, copy)
        finally:
            src.unlink(missing_ok=True)
            copy.unlink(missing_ok=True)
    return lines


def mac(region: str, routes: str) -> None:
    """The routes (all when none is named) in Excel for Mac, already started under ``region``."""
    if region in ("iso", "ar", "co", "vorm") or not os.environ.get("CAPTURE_LOCALE"):
        sys.exit("not a region of the Mac's runs, or no settings given in CAPTURE_LOCALE")
    refuse_open_workbooks()
    version, edition = excel_version(), edition_line()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    for route in routes.split() or ("csv", "paste", "keys"):
        started = time.monotonic()
        lines = (
            _mac_files(region)
            if route == "csv"
            else mac_entries(route, suite(route, region), inputs(region), TARGETS)
        )
        out = _write(route, region, CAPTURES, [
            f"# suite: {suite(route, region)} (capture/text_region.py mac {region}); "
            f"Excel {version} for Mac",
            edition,
            "# locale (the regional settings Excel ran under, as given in CAPTURE_LOCALE): "
            + regional_settings(),
            f"# captured: {datetime.date.today()}; method: route {route} in Excel for Mac in "
            f"{time.monotonic() - started:.0f} s, each saved .xlsx copy read for what it stores",
        ], lines)  # fmt: skip
        print(out.name, len(lines), flush=True)


def cases(region: str) -> None:
    for item in inputs(region):
        print(item.key, item.target, item.ref, json.dumps(item.text, ensure_ascii=False), sep="\t")
    print(f"{len(inputs(region))} inputs, {len(files(region))} files")


if __name__ == "__main__":
    cli.main(__doc__, {
        "cases": (cases, ["region"], "list the inputs"),
        "write": (write, ["route=keys|paste|csv", "region", "job_id",
                          "out:path"],
                  "write a route's Windows job"),
        "read": (read, ["route=keys|paste|csv", "region", "job:path",
                        "result:path"],
                 "read a route's result"),
        "mac": (mac, ["region", "routes*"], "run the routes in Excel for Mac"),
    })  # fmt: skip
