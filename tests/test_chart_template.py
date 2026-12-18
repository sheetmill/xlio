"""Excel's default chart parts (``xlio.chart_template``) against capture ``chart_template``."""

from __future__ import annotations

import hashlib
import re
from pathlib import Path

import pytest
from capture import chart_template as suite
from capture.clear_ops import _one_line

import xlio
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio import _charts

DATA = Path(xlio.__file__).with_name("data") / "chartTemplates"
PARTS = {"chart": "xl/charts/chart1.xml", "style": "xl/charts/style1.xml",
         "colors": "xl/charts/colors1.xml"}  # fmt: skip
# each chart part as captured: shipped byte for byte (NOTICE)
SHA256 = {
    "barChart_bar/chart.xml": "537f211afc9a5bb57e3049dbec44737737c5f4bc7bbbd870acc31273a1821bb8",
    "barChart_col/chart.xml": "23a4c456082778322c54fd258a504f44fe4aa5e6ef0d54aa49d7b9b8db1249aa",
    "lineChart/chart.xml": "9a6e7893b9cef33ab700d5e34b72e2f3391490495d8ddb3f246d3a51fcecfa44",
    "pieChart/chart.xml": "0b4d304bf1f9afba1c24d796d17c7aae4daf25007b7e2d4fd99d6dbe8d6cc99d",
    "scatterChart/chart.xml": "f32218ffe119bdb6417ba1086e16b14707e8fe823c7a58e003df043891ce5aa0",
}  # fmt: skip
# what differs from one save to the next: the axes' and series' ids Excel draws at random
_RANDOM = re.compile(r'((?:axId|crossAx) val=")\d+"|((?:uniqueId val|id)=")\{[^"]*\}"')


def _template(case: str) -> xlio.ChartTemplate:
    kind, _, bar_dir = case.partition("_")
    return xlio.chart_template(kind, bar_dir=bar_dir or "col")  # type: ignore[arg-type]


def _excel(folder: str, case: str) -> dict[str, str]:
    path = CAPTURES / folder / "chart_template.tsv"
    return {r[1]: r[2] for r in _rows(path, case) if r[0] in ("part", "sha256")}


def test_the_data_is_as_captured_byte_for_byte():
    found = {str(p.relative_to(DATA)): p for p in DATA.rglob("*.xml")}
    assert sorted(found) == sorted(SHA256)
    for name, digest in SHA256.items():
        assert hashlib.sha256(found[name].read_bytes()).hexdigest() == digest, name


@pytest.mark.parametrize("case", list(suite.CASES))
def test_each_template_is_the_parts_excel_for_windows_saved(case):
    template, excel = _template(case), _excel("windows", case)
    assert _one_line(template.chart.decode()) == excel[PARTS["chart"]]
    assert (template.style, template.colors) == (None, None)  # Excel's: not shipped


@pytest.mark.parametrize("case", list(suite.CASES))
def test_excel_for_mac_writes_the_same_parts_but_for_its_random_ids(case):
    template, excel, windows = _template(case), _excel("", case), _excel("windows", case)
    assert excel[PARTS["style"]] == windows[PARTS["style"]]  # their SHA-256
    assert excel[PARTS["colors"]] == windows[PARTS["colors"]]
    ours = _RANDOM.sub(r"\1\2", _one_line(template.chart.decode()))
    assert ours == _RANDOM.sub(r"\1\2", excel[PARTS["chart"]])


@pytest.mark.parametrize(
    ("case", "kind", "bar_dir", "grouping"),
    [("barChart_col", "barChart", "col", "clustered"),
     ("barChart_bar", "barChart", "bar", "clustered"),
     ("lineChart", "lineChart", None, "standard"), ("pieChart", "pieChart", None, None),
     ("scatterChart", "scatterChart", None, None)],
)  # fmt: skip
def test_each_template_reads_as_its_kind(case, kind, bar_dir, grouping):
    chart = _charts.read_chart(_template(case).chart, PARTS["chart"], 10**6)
    (group,) = chart.groups
    assert (group.type, group.bar_dir, group.grouping) == (kind, bar_dir, grouping)
    assert len(group.series) == 1


@pytest.mark.parametrize(
    ("kind", "bar_dir", "message"),
    [("areaChart", "col", "kind is one of"), ("barChart", "row", "col or bar"),
     ("pieChart", "bar", "barChart's")],
)  # fmt: skip
def test_a_wrong_kind_or_direction_is_refused(kind, bar_dir, message):
    with pytest.raises(ValueError, match=message):
        xlio.chart_template(kind, bar_dir=bar_dir)


def test_column_is_the_default():
    assert xlio.chart_template("barChart") == xlio.chart_template("barChart", bar_dir="col")
