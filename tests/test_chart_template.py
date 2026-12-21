"""Excel's default chart parts (``xlio.chart_template``) against capture ``chart_template``."""

from __future__ import annotations

import hashlib
import io
import re
import zipfile
from pathlib import Path

import pytest
from capture import chart_template as suite
from capture.clear_ops import _one_line

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio import _charts

DATA = Path(xlio.__file__).with_name("data") / "chartTemplates"
CHART = "xl/charts/chart1.xml"
# each file as captured: shipped byte for byte (NOTICE)
SHA256 = {
    "barChart_bar/chart.xml": "537f211afc9a5bb57e3049dbec44737737c5f4bc7bbbd870acc31273a1821bb8",
    "barChart_col/chart.xml": "23a4c456082778322c54fd258a504f44fe4aa5e6ef0d54aa49d7b9b8db1249aa",
    "lineChart/chart.xml": "9a6e7893b9cef33ab700d5e34b72e2f3391490495d8ddb3f246d3a51fcecfa44",
    "pieChart/chart.xml": "0b4d304bf1f9afba1c24d796d17c7aae4daf25007b7e2d4fd99d6dbe8d6cc99d",
    "scatterChart/chart.xml": "f32218ffe119bdb6417ba1086e16b14707e8fe823c7a58e003df043891ce5aa0",
    "areaChart/chart.xml": "8ee665ce0384ae4cfe579960472edcf4d6f590aa46c20de7f9b267e5ca326b5f",
    "doughnutChart/chart.xml": "9e355c86e5590c2bacf53a1afe1b532d560e99633742dc4961138e79a2fc1292",
    "radarChart/chart.xml": "5a7211521dcfdfb92b23338a968cd892006d338533c2cce0671cd154b7c40238",
    "stockChart/chart.xml": "685cbe958777b00ad4c27ef7625848ee9c6750e4d45fcd0e3f7317ec32807592",
}  # fmt: skip
# what differs from one save to the next: the axes' and series' ids Excel draws at random
_RANDOM = re.compile(r'((?:axId|crossAx) val=")\d+"|((?:uniqueId val|id)=")\{[^"]*\}"')


def _template(case: str) -> bytes:
    kind, _, bar_dir = case.partition("_")
    return xlio.chart_template(kind, bar_dir=bar_dir or "col")  # type: ignore[arg-type]


def _excel(folder: str, case: str) -> dict[str, str]:
    path = CAPTURES / folder / "chart_template.tsv"
    return {r[1]: r[2] for r in _rows(path, case) if r[0] == "part"}


def test_the_data_is_the_chart_parts_as_captured_byte_for_byte():
    found = {str(p.relative_to(DATA)): p for p in DATA.rglob("*.xml")}
    assert sorted(found) == sorted(SHA256)
    for name, digest in SHA256.items():
        assert hashlib.sha256(found[name].read_bytes()).hexdigest() == digest, name


@pytest.mark.parametrize("case", suite.TEMPLATES)
def test_each_template_is_the_parts_excel_for_windows_saved(case):
    assert _one_line(_template(case).decode()) == _excel("windows", case)[CHART]


@pytest.mark.parametrize("case", suite.TEMPLATES)
def test_excel_for_mac_writes_the_same_parts_but_for_its_random_ids(case):
    ours = _RANDOM.sub(r"\1\2", _one_line(_template(case).decode()))
    assert ours == _RANDOM.sub(r"\1\2", _excel("", case)[CHART])


@pytest.mark.parametrize(
    ("case", "kind", "bar_dir", "grouping"),
    [("barChart_col", "barChart", "col", "clustered"),
     ("barChart_bar", "barChart", "bar", "clustered"),
     ("lineChart", "lineChart", None, "standard"), ("pieChart", "pieChart", None, None),
     ("scatterChart", "scatterChart", None, None)],
)  # fmt: skip
def test_each_template_reads_as_its_kind(case, kind, bar_dir, grouping):
    chart = _charts.read_chart(_template(case), CHART, 10**6)
    (group,) = chart.groups
    assert (group.type, group.bar_dir, group.grouping) == (kind, bar_dir, grouping)
    assert len(group.series) == 1


@pytest.mark.parametrize(
    ("kind", "bar_dir", "message"),
    [("bubbleChart", "col", "kind is one of"), ("barChart", "row", "col or bar"),
     ("pieChart", "bar", "barChart's")],
)  # fmt: skip
def test_a_wrong_kind_or_direction_is_refused(kind, bar_dir, message):
    with pytest.raises(ValueError, match=message):
        xlio.chart_template(kind, bar_dir=bar_dir)


def test_column_is_the_default():
    assert xlio.chart_template("barChart") == xlio.chart_template("barChart", bar_dir="col")


KINDS = list(suite.KINDS)


def _kind_excel(folder: str, case: str) -> dict[str, str]:
    path = CAPTURES / folder / "chart_kinds.tsv"
    return {r[1]: r[2] for r in _rows(path, case) if r[0] == "part"}


@pytest.mark.parametrize("kind", KINDS)
def test_each_other_kind_s_template_is_the_part_excel_for_windows_saved(kind):
    assert _one_line(xlio.chart_template(kind).decode()) == _kind_excel("windows", kind)[CHART]


@pytest.mark.parametrize(
    ("kind", "settings"),
    [("areaChart", {"grouping": "standard", "vary_colors": False}),
     ("doughnutChart", {"first_slice_ang": 0, "hole_size": 75, "vary_colors": True}),
     ("radarChart", {"radar_style": "marker", "vary_colors": False}),
     ("stockChart", {"vary_colors": None})],
)  # fmt: skip
def test_each_other_kind_reads_as_excel_inserts_it(kind, settings):
    chart = _charts.read_chart(xlio.chart_template(kind), CHART, 10**6)
    (group,) = chart.groups
    assert group.type == kind
    assert {k: getattr(group, k) for k in settings} == settings
    assert len(group.series) == (3 if kind == "stockChart" else 1)
    if kind == "stockChart":  # high-low lines, and points without a line
        assert group.hi_low_lines is not None
        assert group.up_down_bars is None
    assert not [u.path for u in chart.unparsed if "Chart/" in u.path and "extLst" not in u.path]


@pytest.mark.parametrize("kind", KINDS)
def test_a_chart_of_another_kind_is_kept_byte_for_byte_by_an_edit_that_leaves_it(kind):
    from tests.test_chart_setters import BOOK, BOX

    with xlio.edit.open(BOOK) as package:
        package.sheet("One").add_chart(xlio.chart_template(kind), box=BOX)
        first = io.BytesIO()
        package.save_to(first)
    with xlio.edit.open(io.BytesIO(first.getvalue())) as package:
        package.sheet("One").set(20, 2, 7)  # an edit elsewhere
        second = io.BytesIO()
        package.save_to(second)
    with zipfile.ZipFile(first) as a, zipfile.ZipFile(second) as b:
        charts = [n for n in a.namelist() if n.startswith("xl/charts/")]
        assert charts
        assert all(a.read(n) == b.read(n) for n in charts)


@pytest.mark.parametrize("kind", KINDS)
def test_excel_for_mac_writes_the_other_kinds_alike_but_for_its_random_ids(kind):
    ours = _RANDOM.sub(r"\1\2", _one_line(xlio.chart_template(kind).decode()))
    if kind == "doughnutChart":  # the Mac's is a pie given the type: its hole is 50 (below)
        ours = ours.replace('<c:holeSize val="75"/>', '<c:holeSize val="50"/>')
    assert ours == _RANDOM.sub(r"\1\2", _kind_excel("", kind)[CHART])


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_pie_given_the_doughnut_type_has_a_hole_of_50_on_both_platforms(folder):
    """Change Chart Type makes the doughnut Excel for Windows inserts, but for its hole: the
    hole follows how the doughnut is made, not the platform (capture chart_kind_changes)."""
    inserted = _one_line(xlio.chart_template("doughnutChart").decode())
    made = inserted.replace('<c:holeSize val="75"/>', '<c:holeSize val="50"/>')
    excel = {r[1]: r[2] for r in _rows(CAPTURES / folder / "chart_kind_changes.tsv",
                                       "pie_doughnut") if r[0] == "part"}[CHART]  # fmt: skip
    assert _RANDOM.sub(r"\1\2", made) == _RANDOM.sub(r"\1\2", excel)
