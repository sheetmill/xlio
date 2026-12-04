"""What Excel stores for a text entered into a cell, typed, assigned or pasted (``text_entry``).

The captures: ``tests/captures/windows/entry_{keys,keys_currency,script,paste}.tsv`` (Excel for
Windows) and ``tests/captures/entry_{keys,paste}.tsv`` (Excel for Mac), each input in a cell of
its own in a column formatted for its target. Checked here: each capture holds every input its
route enters, and the two platforms store the same thing for a typed or pasted input but for the
inputs listed in ``PLATFORM``.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.text_entry import CURRENCY, NOT_TYPED, SAVED, inputs

CAPTURES = Path(__file__).parent / "captures"
WINDOWS = {
    "keys": ["entry_keys.tsv", "entry_keys_currency.tsv"],
    "script": ["entry_script.tsv"],
    "paste": ["entry_paste.tsv"],
}
# Typed or pasted inputs the platforms store differently. The currency signs were pasted while
# editing on the Mac (a US keyboard does not type them), typed on Windows. The date column holds
# m/d/yyyy as a format of its own on the Mac and as the built-in short date (14) on Windows, so
# whether the time and the percentage keep the date's format there is the platform or the column.
PLATFORM = {
    "keys": {"€5", "£5", "¥5", ("date", "13:45"), ("date", "50%"), ("percent", "5%")},
    "paste": {("date", "13:45"), ("date", "50%")},
}


def load(*paths: Path) -> dict[str, dict[str, str]]:
    out: dict[str, dict[str, str]] = {}
    for path in paths:
        rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()
                if not line.startswith("#")]  # fmt: skip
        out.update({r[0]: dict(zip(rows[0], r, strict=True)) for r in rows[1:]})
    return out


def saved(row: dict[str, str]) -> tuple[str, ...]:
    """The saved copy's fields, the short date written by id on both platforms."""
    return tuple("14" if k == "number_format" and row[k] == "m/d/yyyy" else row[k] for k in SAVED)


@pytest.mark.parametrize("route", list(WINDOWS))
def test_each_windows_route_holds_every_input_it_enters(route):
    rows = load(*(CAPTURES / "windows" / name for name in WINDOWS[route]))
    keys = {i.key for i in inputs() if not (route == "keys" and i.text in NOT_TYPED)}
    assert set(rows) == keys
    assert all(len(row) == 3 + 5 + len(SAVED) for row in rows.values())


@pytest.mark.parametrize("route", ["keys", "paste"])
def test_the_platforms_store_the_same_but_where_listed(route):
    mac = load(CAPTURES / f"entry_{route}.tsv")
    windows = load(*(CAPTURES / "windows" / name for name in WINDOWS[route]))
    assert set(mac) == set(windows)
    by_key = {i.key: i for i in inputs()}
    differ = set()
    for key in mac:
        if saved(mac[key]) != saved(windows[key]):
            item = by_key[key]
            differ.add(item.text if item.text in CURRENCY else (item.target, item.text))
    assert differ == PLATFORM[route]
