"""``convert_text`` against what Excel stores for a typed or pasted text (``text_entry``).

Each typed or pasted input of the captures (``tests/captures/entry_{keys,paste}.tsv``, Excel for
Mac; ``tests/captures/windows/entry_{keys,keys_currency,paste}.tsv``, Excel for Windows) goes
through ``convert_text`` with its column's format, and the value, formula, number format and
quote prefix must be the saved cell's, and its wrapping. Not compared: a paste Excel spread over
several cells (``convert_text`` takes one field), and on the Mac the inputs ``UNSETTLED`` lists.
"""

from __future__ import annotations

import ast
import datetime
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.text_entry import inputs

import xlio

CAPTURES = Path(__file__).parent / "captures"
FILES = {
    ("typed", "windows"): ["windows/entry_keys.tsv", "windows/entry_keys_currency.tsv"],
    ("pasted", "windows"): ["windows/entry_paste.tsv"],
    ("typed", "mac"): ["entry_keys.tsv"],
    ("pasted", "mac"): ["entry_paste.tsv"],
}
CELL = {"general": 0, "text": 49, "fixed2": 2, "date": 14, "percent": 9}
OPTIONS = xlio.ValueOptions(today=datetime.date(2026, 12, 4))  # the captures' day
# On the Mac the currency signs were pasted while editing (a US keyboard does not type them),
# and the date column holds m/d/yyyy as a code of its own, not the built-in 14 that Windows's
# and convert_text's cell_format name: what those rows show is the method or the column.
UNSETTLED = {"€5", "£5", "¥5", ("date", "13:45"), ("date", "50%")}


def unescape(text: str) -> str:
    out, k = [], 0
    while k < len(text):
        if text[k] == "\\" and k + 1 < len(text):
            out.append({"t": "\t", "n": "\n", "r": "\r"}.get(text[k + 1], text[k + 1]))
            k += 2
        else:
            out.append(text[k])
            k += 1
    return "".join(out)


def rows(entry: str, platform: str) -> dict[str, dict[str, str]]:
    out: dict[str, dict[str, str]] = {}
    for name in FILES[entry, platform]:
        lines = [line.split("\t") for line in (CAPTURES / name).read_text("utf-8").splitlines()
                 if not line.startswith("#")]  # fmt: skip
        out.update({r[0]: dict(zip(lines[0], r, strict=True)) for r in lines[1:]})
    return out


def stored(row: dict[str, str]) -> tuple[object, ...] | None:
    """(value, formula, number format, quote prefix) of a saved cell."""
    code = unescape(row["number_format"])
    fmt: int | str = 14 if code == "m/d/yyyy" else int(code) if code.isdigit() else code
    if row["type"] == "blank":
        return None
    if row["formula"]:
        return None, unescape(row["formula"]), fmt, row["quote_prefix"] == "1"
    raw = unescape(row["value"])
    value = (getattr(xlio.ErrorCode, raw.split(".")[1]) if raw.startswith("ErrorCode.")
             else ast.literal_eval(raw))  # fmt: skip
    return value, None, fmt, row["quote_prefix"] == "1"


CASES = [
    pytest.param(entry, platform, item, id=f"{entry}-{platform}-{item.key}")
    for entry, platform in FILES
    for item in inputs()
    if item.key in rows(entry, platform)
    and rows(entry, platform)[item.key]["spread"] == "1"
    and not (
        platform == "mac" and (item.text in UNSETTLED or (item.target, item.text) in UNSETTLED)
    )
]


@pytest.mark.parametrize(("entry", "platform", "item"), CASES)
def test_each_entry_is_stored_as_excel_stores_it(entry, platform, item):
    cell = CELL[item.target]
    got = xlio.convert_text(item.text, OPTIONS, entry=entry, platform=platform, cell_format=cell)
    mine = None if got.value is None and got.formula is None else (
        got.value, got.formula, cell if got.number_format is None else got.number_format,
        got.quote_prefix,
    )  # fmt: skip
    row = rows(entry, platform)[item.key]
    assert mine == stored(row)
    assert got.wrap == (row["wrap"] == "1")


OPENED = [
    ("50%", (0.5, None, 9, False)),
    ("=1+1", (None, "1+1", 0, False)),
    ("'123", ("'123", None, 0, False)),
    ("#N/A", (xlio.ErrorCode.NA, None, 0, False)),
]


@pytest.mark.parametrize(("text", "expected"), OPENED)
def test_opened_is_read_csv_s_conversion(text, expected):
    assert tuple(xlio.convert_text(text, OPTIONS, entry="opened")) == (*expected, False)


def test_what_is_refused():
    with pytest.raises(ValueError, match="entry must be"):
        xlio.convert_text("1", entry="written")  # type: ignore[arg-type]
    with pytest.raises(ValueError, match="no number format beforehand"):
        xlio.convert_text("1", entry="opened", cell_format=2)
    with pytest.raises(ValueError, match="as Excel converts them only"):
        xlio.convert_text("1", xlio.ValueOptions(conversions="none"))
    with pytest.raises(ValueError, match="platform"):
        xlio.convert_text("1", platform="linux")
