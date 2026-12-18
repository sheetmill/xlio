"""Excel's trendlines, error bars and gradient fills on a series (capture ``chart_additions``):
the two platforms write the same elements for the same change."""

from __future__ import annotations

import re

import pytest
from capture import chart_additions as suite

from tests.test_pivot_refresh import CAPTURES, _rows

_SHARED = [c for c in suite.WINDOWS if c in suite.MAC]
# the same names, other settings: the Windows menu's bars where the Mac's object model gives another
# amount or one direction, and the options opened on a fixed amount
_OTHER = {
    "trend_two": "a logarithmic second line on the Mac, an exponential one on Windows",
    "bars_fixed": "the amount typed on Windows was not taken: Excel's own, 5, not 1.5",
    "bars_plus": "standard error on the Mac, a fixed amount on Windows",
    "bars_minus": "standard error on the Mac, a fixed amount on Windows",
    "bars_no_cap": "standard error on the Mac, a fixed amount on Windows",
    "bars_scatter_both": "a percentage upright on the Mac, standard errors on Windows",
    "bars_plain_column": "the first series on the Mac, both on Windows",
    "bars_plain_scatter": "the first series upright on the Mac, both and both ways on Windows",
}


def _added(folder: str, case: str) -> list[str]:
    """The trendlines and error bars of the case's chart, in order."""
    ((_, _, xml),) = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    return re.findall(r"<c:trendline>.*?</c:trendline>|<c:errBars>.*?</c:errBars>", xml)


@pytest.mark.parametrize("case", [c for c in _SHARED if c not in _OTHER])
def test_both_platforms_write_the_same_elements(case):
    mac, windows = _added("", case), _added("windows", case)
    assert mac == windows
    assert bool(mac) != case.endswith("_removed")


def test_the_captures_hold_every_case():
    for folder, cases in (("", suite.MAC), ("windows", suite.WINDOWS)):
        for case in cases:
            ((kind, _, _),) = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
            assert kind == "part"


@pytest.mark.parametrize("folder", ["", "windows"])
def test_a_chart_without_a_style_part_gets_them_bare(folder):
    for case in (c for c in (suite.WINDOWS if folder else suite.MAC) if "_plain_" in c):
        if not case.startswith("gradient"):
            found = _added(folder, case)
            assert found
            assert not any("<c:spPr>" in x or "<c:txPr>" in x for x in found)
