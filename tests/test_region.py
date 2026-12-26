"""Texts read under a region's settings, against what Excel made of them (``text_region``).

The captures: ``region_<route>_<region>.tsv`` in ``tests/captures/`` (Excel for Mac) and in its
``windows/``, typed (``keys``), pasted (``paste``) and opened in CSV files (``csv``), under
Germany's settings (``de``), en-US's (``en``), Spain's (``es``), Mexico's (``mx``) and those of the
other regions of ``capture/text_region.py``, which says what each is. Every row goes through
``convert_text`` or ``read_csv``.
"""

from __future__ import annotations

import ast
import calendar
import datetime
import io
import re
from pathlib import Path
from types import SimpleNamespace

import pytest

import xlio

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.text_region import files, general, inputs

CAPTURES = Path(__file__).parent / "captures"
BOTH = (
    "de",
    "en",
    "es",
    "mx",
    "times_en",
    "times_de",
    "more_en",
    "more_mx",
    "ends_en",
    "ends_de",
    "ends_es",
)
RUNS = [("windows", r) for r in (*BOTH, "iso", "ar", "co", "vorm")]
RUNS += [("mac", r) for r in (*BOTH, "spaced")]
ROUTES = {"keys": "typed", "paste": "pasted"}
CELL = {"general": 0, "text": 49, "fixed2": 2, "date": 14, "percent": 9}
TODAY = datetime.date(2026, 12, 24)  # a day of the captures' year, which a date without one takes
MONTHS = ("Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September",
          "Oktober", "November", "Dezember")  # fmt: skip
SHORT = ["Jan", "Feb", "Mrz", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]

SPANISH = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
           "octubre", "noviembre", "diciembre")  # fmt: skip


def spanish(region: str, platform: str) -> dict[str, object]:
    """What Spain's settings (``es``) or Mexico's (``mx``) are, but for en-US's."""
    windows, short = platform == "windows", [name[:3] for name in SPANISH]
    de = '" de "' if windows else ' "de" '
    fields: dict[str, object] = {
        "long_date": f"dddd, d{de}mmmm{de}yyyy", "month_names": SPANISH, "time": "h:mm:ss",
        "short_date": "dd/mm/yyyy" if windows else "dd/mm/yy", "negative_currency_pattern": "-$n",
        "am_pm": ("a. m.", "p. m.") if windows else ("a.m.", "p.m."),
    }  # fmt: skip
    if region == "es":
        short[8] = "sep" if windows else "sept"
        fields |= {
            "decimal_separator": ",", "thousands_separator": ".", "list_separator": ";",
            "short_date": "dd/mm/yyyy" if windows else "d/m/yy", "currency": "€",
            "currency_pattern": "n $", "negative_currency_pattern": "-n $",
            "am_pm": ("AM", "PM") if windows else ("a.\u202fm.", "p.\u202fm."),
        }  # fmt: skip
    return fields | {"short_month_names": tuple(short)}


def settings(region: str = "en", platform: str = "windows", **changes: object) -> SimpleNamespace:
    """A resolved settings object, as a caller hands one over."""
    fields: dict[str, object] = {
        "decimal_separator": ".", "thousands_separator": ",", "list_separator": ",",
        "short_date": "m/d/yyyy" if platform == "windows" else "m/d/yy",
        "long_date": "dddd, mmmm d, yyyy", "time": "h:mm:ss AM/PM", "am_pm": ("AM", "PM"),
        "month_names": tuple(calendar.month_name[1:]),
        "short_month_names": tuple(calendar.month_abbr[1:]),
        "day_names": tuple(calendar.day_name), "short_day_names": tuple(calendar.day_abbr),
        "currency": "$", "currency_pattern": "$n", "negative_currency_pattern": "($n)",
        "two_digit_year_max": 2049,
    }  # fmt: skip
    region = region.partition("_")[2] or region
    if region in ("es", "mx", "vorm"):  # Mexico's marks stay under vorm., nachm.
        fields |= spanish("es" if region == "es" else "mx", platform)
    elif region in ("ar", "co"):  # Colombia's marks are Windows' own, whatever the settings'
        fields |= spanish("es", platform)
        space = "\u202f" if region == "ar" else "\u00a0"
        fields |= {"am_pm": (f"a.{space}m.", f"p.{space}m."), "currency": "$",
                   "currency_pattern": "$ n", "negative_currency_pattern": "-$ n",
                   "short_date": "d/m/yyyy"}  # fmt: skip
    elif region == "spaced":
        fields["am_pm"] = ("a. m.", "p. m.")
    elif region != "en":
        short = [("Mär" if platform == "mac" and m == "Mrz" else m) for m in SHORT]
        fields |= {
            "decimal_separator": ",", "thousands_separator": ".", "list_separator": ";",
            "short_date": {"iso": "yyyy-mm-dd", "de": "dd.mm.yyyy"}[region],
            "long_date": "dddd, d. mmmm yyyy", "time": "hh:mm:ss", "month_names": tuple(MONTHS),
            "short_month_names": tuple(short), "currency": "€", "currency_pattern": "n $",
            "negative_currency_pattern": "-n $",
        }  # fmt: skip
    return SimpleNamespace(**(fields | changes))


def table(platform: str, route: str, region: str) -> list[dict[str, str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    text = (folder / f"region_{route}_{region}.tsv").read_text(encoding="utf-8")
    lines = [x.split("\t") for x in text.split("\n") if x and not x.startswith("#")]
    return [dict(zip(lines[0], x, strict=True)) for x in lines[1:]]


def unescape(text: str) -> str:
    plain = {"t": "\t", "n": "\n", "r": "\r"}
    return re.sub(r"\\([\\tnr])", lambda m: plain.get(m[1], m[1]), text)


def currency_id(code: str) -> str | int:
    """A code of the region's own currency, or en-US's, as the built-in id it is written beside."""
    if '"€"' in code or '"$"' in code:
        return 8 if ".00" in code else 6
    return code


def stored(row: dict[str, str]) -> tuple[object, ...]:
    """(value or formula, number format) of a cell an entry's saved copy holds."""
    if row["formula"]:
        return "=" + unescape(row["formula"]), 0
    if row["type"] == "blank" or not row["value"]:
        return None, None
    raw = unescape(row["value"])
    value = (getattr(xlio.ErrorCode, raw.split(".")[1]) if raw.startswith("ErrorCode.")
             else ast.literal_eval(raw))  # fmt: skip
    fmt = int(row["format_id"])
    return value, fmt if fmt < 164 else unescape(row["number_format"])


# A sign a US keyboard lacks is pasted into the cell's edit on the Mac: where the text begins with
# one, the cell keeps no format, or loses the sign, which shows the route rather than the reading.
# Two spaces typed on the Mac are a point and a space, which macOS makes of them.
SPACES = {i.text for i in inputs("times_en") if "  " in i.text}
SIGNED = {i.text for r in ("de", "es") for i in inputs(r) if i.text[0] in "€£"}
# AutoCorrect makes a capital of the letter after a point in a text typed: 2p. M.
CAPITALS = {"2p. m.", "2:30p. m."}
# known deviation: An hour, the decimal separator and a date are a text
# Excel makes a number of it that is no date the text means, in format 47 (2 PM. 1/2/2026 in en-US).
NO_DATE = {
    region: {
        i.text for i in inputs(region) if re.fullmatch(rf"2.* ?{re.escape(mark)} \d.*2026", i.text)
    }
    for region, mark in (("ends_en", "."), ("ends_de", ","), ("ends_es", ","))
}
NOT_COMPARED = {("mac", "keys"): SIGNED | SPACES | CAPITALS, ("windows", "keys"): CAPITALS}
ENTRIES = [(p, route, region) for p, region in RUNS for route in ROUTES]


@pytest.mark.parametrize(("platform", "route", "region"), ENTRIES)
def test_each_entry_is_stored_as_excel_stores_it(platform, route, region):
    rows = {r["key"]: r for r in table(platform, route, region)}
    assert set(rows) == {i.key for i in inputs(region)}
    wrong = {}
    for item in inputs(region):
        cell, row = CELL[item.target], rows[item.key]
        got = xlio.convert_text(
            item.text, xlio.ValueOptions(today=TODAY), entry=ROUTES[route], platform=platform,
            cell_format=cell, regional_settings=settings(region, platform),
        )  # fmt: skip
        fmt = cell if got.number_format is None else got.number_format
        mine = (got.value, fmt) if got.formula is None else ("=" + got.formula, 0)
        # Where Excel asked first, the entry was declined: such a text is no formula or number.
        theirs = (item.text, fmt) if row["box"] == "1" else stored(row)
        if item.text in NO_DATE.get(region, ()) and theirs[1] == 47:
            theirs = item.text, 0
        same = mine == theirs and type(mine[0]) is type(theirs[0])
        if not same and item.text not in NOT_COMPARED.get((platform, route), set()):
            wrong[item.target, item.text] = theirs, mine
    assert not wrong


@pytest.mark.parametrize(("platform", "region"), RUNS)
def test_each_file_is_read_as_excel_opens_it(platform, region):
    held: dict[tuple[str, str], tuple[object, object]] = {}
    texts = {f"A{k}": text for k, text in enumerate(general(region), 1)}
    for row in table(platform, "csv", region):
        kind, _, text = row["value"].partition(":")
        code = row["format"]
        fmt = int(code.removeprefix("builtin ")) if code.startswith("builtin") else code
        value: object = unescape(text)
        if kind != "s" and text.startswith("=") and " -> " in text:
            value, fmt = text.rpartition(" -> ")[0], 0
        elif kind in "nb":
            value = float(text) if kind == "n" else text == "1"
        if (written := texts.get(row["cell"])) in NO_DATE.get(region, ()) and fmt == 47:
            value, fmt = written, 0
        held[row["case"], row["cell"]] = value, currency_id(fmt) if isinstance(fmt, str) else fmt
    got = {}
    for case, (_, data) in files(region).items():
        book = xlio.read_csv(
            io.BytesIO(data), xlio.CsvOptions(today=TODAY), platform=platform,
            regional_settings=settings(region, platform),
        )  # fmt: skip
        for cell in book.sheets[0].cells():
            made = book.styles.cell_formats[cell.style]
            fmt = made.number_format or made.number_format_id
            value = "=" + cell.formula.text if cell.formula is not None else cell.value
            value = value.text if isinstance(value, xlio.ErrorCode) else value
            got[case, f"{chr(64 + cell.column)}{cell.row}"] = (
                value,
                currency_id(fmt) if isinstance(fmt, str) else fmt,
            )
    assert {k: (held.get(k), got.get(k)) for k in held.keys() | got.keys()
            if held.get(k) != got.get(k)} == {}  # fmt: skip


FIELDS = ("decimal_separator", "thousands_separator", "list_separator", "short_date", "long_date",
          "am_pm", "month_names", "short_month_names", "currency", "currency_pattern",
          "negative_currency_pattern", "two_digit_year_max")  # fmt: skip


@pytest.mark.parametrize("field", FIELDS)
def test_a_field_not_filled_in_is_refused_by_name(field):
    unresolved = settings("de", **{field: None})
    with pytest.raises(ValueError, match=rf"{field} is None.*filled in: {', '.join(FIELDS)}"):
        xlio.convert_text("1", regional_settings=unresolved)
    with pytest.raises(ValueError, match=field):
        xlio.read_csv(io.BytesIO(b"1"), regional_settings=unresolved)
    with pytest.raises(ValueError, match=field):
        xlio.read_fixed_width(io.BytesIO(b"1"), regional_settings=unresolved)
    lacking = settings("de")
    delattr(lacking, field)
    with pytest.raises(TypeError, match=f"has no {field}"):
        xlio.convert_text("1", regional_settings=lacking)


@pytest.mark.parametrize(
    ("changes", "message"),
    [
        ({"currency_pattern": "$-n"}, "currency_pattern must be one of"),
        ({"month_names": ("Januar",)}, "month_names must be 12 texts"),
        ({"two_digit_year_max": "2049"}, "two_digit_year_max must be a year"),
        ({"list_separator": ""}, "list_separator must be a text"),
        ({"thousands_separator": ","}, "are the same"),
    ],
)
def test_a_field_not_of_its_kind_is_refused(changes, message):
    with pytest.raises(ValueError, match=message):
        xlio.convert_text("1", regional_settings=settings("de", **changes))


def test_fields_that_decide_nothing_are_not_asked_for():
    unread = settings("de", time=None, day_names=None, short_day_names=None)
    assert xlio.convert_text("1,5", regional_settings=unread).value == 1.5


def values(book: xlio.Workbook) -> list[list[object]]:
    out: dict[int, list[object]] = {}
    for cell in book.sheets[0].cells():
        out.setdefault(cell.row, []).append(cell.value)
    return list(out.values())


@pytest.mark.parametrize("held", [" ", "\u00a0", "\u202f"])
def test_the_space_in_a_mark_is_any_on_the_mac_and_its_own_on_windows(held):
    """On Windows only the ordinary space in the settings is captured."""
    given = settings("en", am_pm=(f"a.{held}m.", f"p.{held}m."))
    for platform in ("windows", "mac"):
        for space in (" ", "\u00a0", "\u202f"):
            text = f"1:45 p.{space}m."
            got = xlio.convert_text(text, platform=platform, regional_settings=given).value
            assert got == (13.75 / 24 if platform == "mac" or space == held else text)


def test_a_long_text_costs_no_more_than_its_reading():
    for text in ("1 a" + " " * 30_000 + "x", "1/2/2026" + " " * 30_000 + "13 PM"):
        assert xlio.convert_text(text).value == text


def test_dollars_that_are_not_en_us_have_the_built_in_format_alone():
    """Mexico's differ from en-US's in a negative amount: Excel for Mac writes ``-$5`` for one."""
    given = {}
    for region in ("mx", "en"):
        read = xlio.read_csv(io.BytesIO(b"-$5\r\n"), regional_settings=settings(region))
        (cell,) = read.sheets[0].cells()
        made = read.styles.cell_formats[cell.style]
        given[region] = cell.value, made.number_format_id, made.number_format
    assert given["mx"] == (-5.0, 6, None)
    assert given["en"][0] == -5.0
    assert "($" in given["en"][2].translate({92: None, 34: None})
    codes = {r["format"] for r in table("mac", "csv", "mx") if '"$"' in r["format"]}
    assert codes
    assert not [code for code in codes if "(" in code]


def test_a_stated_delimiter_is_taken_whatever_the_region_and_the_file_say():
    read = xlio.read_csv(io.BytesIO(b"sep=;\r\na,b;c\r\n"), xlio.CsvOptions(delimiter=","),
                         regional_settings=settings("de"))  # fmt: skip
    assert values(read) == [["sep=;"], ["a", "b;c"]]


def test_a_fixed_width_field_is_read_by_the_region():
    options = xlio.FixedWidthOptions.from_widths([6, 10], ["general", "dmy"], today=TODAY)
    read = xlio.read_fixed_width(
        io.BytesIO(b"1,5   1.2.2026"), options, regional_settings=settings("de")
    )
    assert values(read) == [[1.5, 46054.0]]


def test_two_digit_years_turn_at_the_windows_last_year():
    def year(text: str, last: int) -> object:
        given = settings(two_digit_year_max=last)
        return xlio.convert_text(text, regional_settings=given).value

    assert year("1/2/39", 2039) == year("1/2/2039", 2039)
    assert year("1/2/40", 2039) == year("1/2/1940", 2039)


@pytest.mark.parametrize(
    ("text", "formula"),
    [
        ("=SUM(1,5;2)", "SUM(1.5,2)"),
        ('=TEXT(A1;"0,0;x")', 'TEXT(A1,"0,0;x")'),
        ("='a;b'!A1", "'a;b'!A1"),
        ("=SUM(T[[a;b];[c,d]])", "SUM(T[[a;b],[c,d]])"),
        ("=SUM(T[a;b])", "SUM(T[a;b])"),
        ("={1,5\\2;3\\4}", "{1.5,2;3,4}"),
        ("=SUM($5:$6)", "SUM($5:$6)"),
        ("=A1,B1", None),
        ("=SUM(1.5;2)", None),
    ],
)
def test_a_formula_is_stored_in_english(text, formula):
    got = xlio.convert_text(text, regional_settings=settings("de"))
    assert got.formula == formula
    assert got.value == (text if formula is None else None)
