"""Texts entered over the number format a cell has, against what Excel made of them (``over_*``).

The captures: ``over_<route>_<region>.tsv`` in ``tests/captures/`` (Excel for Mac) and in its
``windows/``, typed (``keys``) and pasted (``paste``), under en-US's settings and Germany's:
numbers, percentages, amounts of money, times and dates over built-in and custom formats.
"""

from __future__ import annotations

from pathlib import Path

import pytest

import xlio

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.text_over import FORMATS, inputs

from tests.test_region import ROUTES, TODAY, currency_id, settings, stored

CAPTURES = Path(__file__).parent / "captures"
BUILT_IN = {"date": 14, "date_name": 15, "time": 20, "date_time": 22, "number": 4, "percent": 9,
            "percent_cents": 10, "fraction": 12}  # fmt: skip
RUNS = [(p, route, region) for p in ("windows", "mac") for route in ROUTES
        for region in ("en", "de")]  # fmt: skip


def rows(platform: str, route: str, region: str) -> dict[str, dict[str, str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    text = (folder / f"over_{route}_{region}.tsv").read_text(encoding="utf-8")
    lines = [x.split("\t") for x in text.split("\n") if x and not x.startswith("#")]
    return {x[0]: dict(zip(lines[0], x, strict=True)) for x in lines[1:]}


@pytest.mark.parametrize(("platform", "route", "region"), RUNS)
def test_each_text_takes_or_keeps_the_format_as_in_excel(platform, route, region):
    held, wrong = rows(platform, route, region), {}
    assert set(held) == {i.key for i in inputs(region)}
    # each format as the saved copy writes it, beside a text, which changes none
    own = {r["target"]: stored(r)[1] for r in held.values() if r["input"] == "abc"}
    for item in inputs(region):
        if (platform, route) == ("mac", "keys") and item.text[0] == "€":
            continue  # pasted into the cell's edit, which loses the sign
        cell, row = BUILT_IN.get(item.target, FORMATS[item.target]), held[item.key]
        got = xlio.convert_text(
            item.text, xlio.ValueOptions(today=TODAY), entry=ROUTES[route], platform=platform,
            cell_format=cell, regional_settings=settings(region, platform),
        )  # fmt: skip
        fmt = own[item.target] if got.number_format is None else got.number_format
        mine = (got.value if got.formula is None else "=" + got.formula), fmt
        value, code = stored(row)
        if row["formula"]:  # stored() gives a formula no format
            code = own[item.target]
        theirs = value, currency_id(code) if isinstance(code, str) and code != fmt else code
        if row["box"] == "1":  # declined: such a text is no formula or number
            theirs = item.text, own[item.target]
        if mine != theirs or type(mine[0]) is not type(theirs[0]):
            wrong[item.target, item.text] = theirs, mine
    assert not wrong
