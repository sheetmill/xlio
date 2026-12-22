"""xlio's chart setters against Excel making the same change (captures ``chart_features`` and
``chart_template_series``, both platforms)."""

from __future__ import annotations

import io
import re
import zipfile

import pytest
from capture.clear_ops import _one_line

import xlio
import xlio.edit
from tests.test_chart_add import BOOK, BOX
from tests.test_pivot_refresh import CAPTURES, _rows

# what differs from one save to the next: the axes' and series' ids Excel draws at random
_RANDOM = re.compile(r'((?:axId|crossAx) val=")\d+"|((?:uniqueId val|id)=")\{[^"]*\}"')


def _excel(suite: str, folder: str, case: str) -> str:
    rows = _rows(CAPTURES / folder / f"{suite}.tsv", case)
    (xml,) = [r[2] for r in rows if r[0] == "part" and r[1] == "xl/charts/chart1.xml"]
    return xml


def _changed(chart: bytes, change) -> str:  # type: ignore[no-untyped-def]
    """Chart part ``chart`` added to a sheet and changed by ``change``, as written."""
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(chart, box=BOX)
        change(package.chart(added.part))
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return _one_line(z.read(added.part).decode())


def _same(ours: str, excel: str) -> bool:
    return _RANDOM.sub(r"\1\2", ours) == _RANDOM.sub(r"\1\2", excel)


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("position", ["r", "b", "t", "l"])
def test_a_legend_is_added_as_excel_adds_it(folder, position):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_legend(position))
    assert _same(ours, _excel("chart_features", folder, f"legend_{position}"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_legend_is_removed_as_excel_removes_it(folder):
    seven = _excel("chart_template_series", folder, "barChart_col_7").encode()
    ours = _changed(seven.replace(b"\\r\\n", b"\r\n"), lambda c: c.set_legend(None))
    assert _same(ours, _excel("chart_features", folder, "legend_none"))


def test_a_legend_the_chart_has_changes_its_position_alone():
    seven = _excel("chart_template_series", "windows", "barChart_col_7").encode()
    seven = seven.replace(b"\\r\\n", b"\r\n")
    ours = _changed(seven, lambda c: c.set_legend("b"))
    assert ours == _one_line(seven.decode()).replace(
        '<c:legendPos val="r"/>', '<c:legendPos val="b"/>'
    )


@pytest.mark.parametrize(("position", "message"), [("x", "r, l, t, b")])
def test_a_position_not_written_is_refused(position, message):
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        with pytest.raises(ValueError, match=message):
            package.chart(added.part).set_legend(position)  # type: ignore[arg-type]


def _seven(folder: str = "windows") -> bytes:
    """Excel's clustered column chart of seven series, as saved (capture chart_template_series)."""
    xml = _excel("chart_template_series", folder, "barChart_col_7")
    return xml.replace("\\r\\n", "\r\n").encode()


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_legend_at_the_top_right_is_written_as_excel_writes_it(folder):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_legend("tr"))
    assert _same(ours, _excel("chart_features", folder, "legend_tr"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_title_is_removed_as_excel_removes_it(folder):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_title())
    assert _same(ours, _excel("chart_features", folder, "title_none"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_title_typed_is_written_as_excel_writes_it(folder):
    ours = _changed(_seven(folder), lambda c: c.set_title(text="Sales"))
    assert _same(ours, _excel("chart_features", folder, "title_text"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_title_of_a_cell_is_written_as_excel_writes_it_its_cache_given(folder):
    def change(chart):  # type: ignore[no-untyped-def]
        chart.set_title(reference="Data!$A$1")
        chart.set_cache("chart/title/tx", xlio.StrCache(1, (xlio.CachePoint(0, "Region"),)))

    assert _same(
        _changed(_seven(folder), change), _excel("chart_features", folder, "title_reference")
    )


@pytest.mark.parametrize(
    ("folder", "case", "settings"),
    [("windows", "grouping_stacked", {"grouping": "stacked", "gap_width": 150, "overlap": 100}),
     ("windows", "grouping_percent", {"grouping": "percentStacked", "gap_width": 150,
                                      "overlap": 100}),
     ("", "grouping_stacked", {"grouping": "stacked", "overlap": 100}),
     ("", "grouping_percent", {"grouping": "percentStacked", "overlap": 100})],
)  # fmt: skip
def test_a_grouping_is_written_as_excel_writes_it(folder, case, settings):
    """Windows inserts the stacked chart from the gallery (gap width 150); the Mac changes the
    clustered chart's type, keeping its gap width."""
    ours = _changed(_seven(folder), lambda c: c.set_group("chart/plotArea/barChart", **settings))
    assert _same(ours, _excel("chart_features", folder, case))


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("case", "axis", "text"),
    [("axis_title_cat", "catAx", "Region"), ("axis_title_val", "valAx", "Units")],
)
def test_an_axis_title_is_added_in_the_look_excel_gives_it(folder, case, axis, text):
    chart = xlio.chart_template("barChart")
    ours = _changed(chart, lambda c: c.set_title(f"chart/plotArea/{axis}", text=text))
    assert _same(ours, _excel("chart_features", folder, case))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_title_is_added_to_a_chart_without_one_in_the_look_excel_gives_it(folder):
    untitled = _excel("chart_features", folder, "title_none").replace("\\r\\n", "\r\n").encode()
    ours = _changed(untitled, lambda c: c.set_title(text="Total"))
    assert _same(ours, _excel("chart_features", folder, "title_added_text"))


def test_a_title_place_or_value_not_written_is_refused():
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        chart = package.chart(added.part)
        with pytest.raises(ValueError, match="the chart's or an axis's"):
            chart.set_title("chart/legend", text="Units")
        with pytest.raises(ValueError, match="not both"):
            chart.set_title(text="a", reference="Data!$A$1")


@pytest.mark.parametrize("case", ["barChart_col", "barChart_bar", "lineChart", "pieChart",
                                  "scatterChart"])  # fmt: skip
def test_the_look_rule_gives_excel_s_title_from_its_style_part(case):
    """The rule set_legend applies to a chart's own style part gives the title Excel wrote,
    from a style part of the values measured of the one Excel saved with the chart (capture
    chart_template)."""
    from capture import chart_template

    from xlio import _charts

    style = chart_template.measured_part(case, "xl/charts/style1.xml")
    sp, tx = _charts.styled(style, "title", _charts._LEGEND_BODY, "en-US")
    kind, _, bar_dir = case.partition("_")
    chart = xlio.chart_template(kind, bar_dir=bar_dir or "col").decode()  # type: ignore[arg-type]
    (title,) = re.findall(r"<c:title>.*?</c:title>", chart)
    assert sp.decode() in title
    assert tx.decode() in title


_BAR, _CAT, _VAL = "chart/plotArea/barChart", "chart/plotArea/catAx", "chart/plotArea/valAx"


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("case", "axis", "settings"),
    [("axis_cat_deleted", _CAT, {"deleted": True}), ("axis_val_deleted", _VAL, {"deleted": True}),
     ("grid_major_none", _VAL, {"major_gridlines": False}),
     ("grid_major_vertical", _CAT, {"major_gridlines": True}),
     ("grid_minor_horizontal", _VAL, {"minor_gridlines": True}),
     ("axis_cat_text", _CAT, {"kind": "text"})],
)  # fmt: skip
def test_an_axis_is_changed_as_excel_changes_it(folder, case, axis, settings):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_axis(axis, **settings))
    assert _same(ours, _excel("chart_features", folder, case))


# Data labels: Add Chart Element on Windows alone, which the Mac's menu bar does not have.
@pytest.mark.parametrize("folder", ["windows"])
@pytest.mark.parametrize(
    ("case", "position"),
    [("labels_center", "ctr"), ("labels_inside_end", "inEnd"), ("labels_inside_base", "inBase"),
     ("labels_outside_end", "outEnd")],
)  # fmt: skip
def test_data_labels_are_added_as_excel_adds_them(folder, case, position):
    ours = _changed(
        xlio.chart_template("barChart"), lambda c: c.set_data_labels(_BAR, position=position)
    )
    assert _same(ours, _excel("chart_features", folder, case))


@pytest.mark.parametrize("folder", ["windows"])
def test_data_labels_are_removed_as_excel_removes_them(folder):
    from xlio import _charts

    shown = _charts.with_data_labels(xlio.chart_template("barChart"), "c", _BAR, "outEnd")
    ours = _changed(shown, lambda c: c.set_data_labels(_BAR, show_val=False))
    assert _same(ours, _excel("chart_features", folder, "labels_none"))


_LINE, _SCATTER = "chart/plotArea/lineChart/ser", "chart/plotArea/scatterChart/ser"


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("case", "kind", "where", "settings"),
    [("line_markers", "lineChart", _LINE, {"marker": "circle"}),
     ("scatter_smooth_markers", "scatterChart", _SCATTER, {"smooth": True, "line": True}),
     ("scatter_smooth", "scatterChart", _SCATTER, {"smooth": True, "line": True,
                                                   "marker": "none"}),
     ("scatter_lines_markers", "scatterChart", _SCATTER, {"line": True}),
     ("scatter_lines", "scatterChart", _SCATTER, {"line": True, "marker": "none"})],
)  # fmt: skip
def test_a_series_is_formatted_as_excel_s_gallery_formats_it(folder, case, kind, where, settings):
    ours = _changed(xlio.chart_template(kind), lambda c: c.set_series(where, **settings))
    assert _same(ours, _excel("chart_features", folder, case))


@pytest.mark.parametrize(
    ("call", "message"),
    [(lambda c: c.set_data_labels(_BAR, show_val=True), "ctr, inEnd"),
     (lambda c: c.set_data_labels(_BAR, position="t"), "ctr, inEnd"),
     (lambda c: c.set_data_labels(_BAR, show_val=False, position="ctr"), "take no position"),
     (lambda c: c.set_data_labels(_BAR, position="ctr", show_percent=True), "show_percent"),
     (lambda c: c.set_data_labels("chart/plotArea/bubbleChart", position="ctr"), "bar, line"),
     (lambda c: c.set_series(_LINE, marker="square"), "square")],
)  # fmt: skip
def test_a_value_not_recorded_is_refused(call, message):
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        with pytest.raises(ValueError, match=message):
            call(package.chart(added.part))


@pytest.mark.parametrize(
    ("kind", "call", "error", "message"),
    [("lineChart", lambda c: c.set_series(_LINE, smooth=True), ValueError, "smooth for a series"),
     ("barChart", lambda c: c.set_axis("chart/plotArea/dateAx", deleted=True), KeyError, "no axis"),
     ("barChart", lambda c: c.set_series(_LINE, marker="none"), KeyError, "no series")],
)  # fmt: skip
def test_a_change_its_chart_cannot_take_is_refused_when_written(kind, call, error, message):
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template(kind), box=BOX)
        call(package.chart(added.part))
        with pytest.raises(error, match=message):
            package.save_to(io.BytesIO())


@pytest.mark.parametrize(("style", "ok"), [("201", True), ("227", True), ("297", False)])
def test_a_new_element_s_look_is_refused_for_a_style_not_recorded(style, ok):
    """Excel's look for gridlines is recorded on Insert > Chart's own styles, 201 and 227 among
    them (capture chart_features)."""
    part = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<cs:chartStyle xmlns:cs="'
        f'http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="{style}"/>'
    ).encode()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX,
                                               style=part)  # fmt: skip
        package.chart(added.part).set_axis(_CAT, major_gridlines=True)
        if ok:
            package.save_to(io.BytesIO())
        else:
            with pytest.raises(ValueError, match="style 297: its look is not modeled"):
                package.save_to(io.BytesIO())


def _plot_area(xml: str) -> str:
    """The plot area, the series' data and the random ids left out."""
    area = re.search(r"<c:plotArea>.*</c:plotArea>", xml)
    assert area is not None
    return _RANDOM.sub(r"\1\2", re.sub(r"<c:(tx|cat|val)>.*?</c:\1>", "", area[0]))


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("secondary", [False, True])
def test_a_series_made_a_line_is_written_as_excel_s_change_chart_type_writes_it(folder, secondary):
    """Windows: Change Chart Type > Combo on a column chart of two series; the Mac's object model
    (its series' chart type and axis group) writes the same but keeps the bar group's overlap."""
    from xlio import _charts

    two = _charts.with_series(xlio.chart_template("barChart"), "c", [_BAR], None)

    def change(chart):  # type: ignore[no-untyped-def]
        group = chart.add_group("lineChart", secondary=secondary)
        assert group == "chart/plotArea/lineChart"
        assert chart.move_series(f"{_BAR}/ser[1]", group) == f"{group}/ser"

    ours = _plot_area(_changed(two, change))
    cases = {("windows", False): "combo_change_line", ("windows", True): "combo_change_secondary",
             ("", False): "combo_line", ("", True): "combo_secondary"}  # fmt: skip
    case = cases[folder, secondary]
    excel = _plot_area(_excel("chart_features", folder, case))
    if folder == "":
        excel = excel.replace('<c:overlap val="-27"/>', "")
    assert ours == excel


@pytest.mark.parametrize(
    ("call", "error", "message"),
    [(lambda c: c.add_group("areaChart"), ValueError, "lineChart only"),
     (lambda c: c.move_series(f"{_BAR}/ser", "chart/plotArea/lineChart"), KeyError, "no line"),
     (lambda c: c.move_series(f"{_LINE}", "chart/plotArea/lineChart"), ValueError, "bar series")],
)  # fmt: skip
def test_a_group_or_move_not_recorded_is_refused(call, error, message):
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        with pytest.raises(error, match=message):
            call(package.chart(added.part))


def _axis_at(chart: bytes, side: str) -> str:
    """The place of the chart's axis whose ``axPos`` is ``side``."""
    from xlio import _charts

    _, places = _charts.spans(chart, "c")
    (place,) = [p for p in places if re.fullmatch(r"chart/plotArea/\w+Ax(?:\[\d+\])?", p)
                and re.search(rb'axPos val="(\w)"', chart[slice(*places[p])])[1] == side.encode()]  # type: ignore[index]  # fmt: skip
    return place


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("kind", "key"),
    [("barChart_bar", "z"), *[(k, g) for k in ("lineChart", "scatterChart") for g in "hvz"]],
)
def test_gridlines_on_insert_s_other_charts_are_toggled_as_excel_toggles_them(folder, kind, key):
    """Add Chart Element > Gridlines' toggles on Excel's own bar, line and scatter charts (their
    styles 216, 227 and 240): horizontal gridlines are the vertical axis's."""
    base = _excel("chart_template", folder, kind).replace("\\r\\n", "\r\n").encode()
    vertical, horizontal = _axis_at(base, "l"), _axis_at(base, "b")
    # the major gridlines Excel's chart shows, horizontal and vertical (toggled by H and V)
    shown = {"barChart_bar": (False, True), "lineChart": (True, False),
             "scatterChart": (True, True)}[kind]  # fmt: skip
    settings = {"h": (vertical, {"major_gridlines": not shown[0]}),
                "v": (horizontal, {"major_gridlines": not shown[1]}),
                "z": (vertical, {"minor_gridlines": True})}[key]  # fmt: skip
    ours = _changed(base, lambda c: c.set_axis(settings[0], **settings[1]))
    assert _same(ours, _excel("chart_features", folder, f"{kind}_grid_{key}"))


@pytest.mark.parametrize(
    ("kind", "group", "case", "position"),
    [("barChart_bar", _BAR, "center", "ctr"), ("barChart_bar", _BAR, "outside_end", "outEnd"),
     ("lineChart", "chart/plotArea/lineChart", "center", "ctr"),
     ("lineChart", "chart/plotArea/lineChart", "right", "r"),
     ("scatterChart", "chart/plotArea/scatterChart", "center", "ctr"),
     ("scatterChart", "chart/plotArea/scatterChart", "right", "r"),
     ("pieChart", "chart/plotArea/pieChart", "center", "ctr"),
     ("pieChart", "chart/plotArea/pieChart", "outside_end", "outEnd")],
)  # fmt: skip
def test_labels_on_insert_s_other_charts_are_added_as_excel_adds_them(kind, group, case, position):
    """Add Chart Element > Data Labels on Excel's own bar, line, scatter and pie charts (Windows;
    their styles 216, 227, 240 and 251)."""
    base = _excel("chart_template", "windows", kind).replace("\\r\\n", "\r\n").encode()
    ours = _changed(base, lambda c: c.set_data_labels(group, position=position))
    assert _same(ours, _excel("chart_features", "windows", f"{kind}_labels_{case}"))


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("case", "grouping"),
    [("grouping_bar_stacked", "stacked"), ("grouping_bar_percent", "percentStacked")],
)
def test_a_stacked_bar_chart_takes_the_overlap_excel_writes(folder, case, grouping):
    """Excel's stacked bar chart (Windows: the gallery's; the Mac: a bar chart's type changed)
    made clustered without its overlap, then set back: the overlap goes after the gap width."""
    excel = _excel("chart_features", folder, case)
    gap = re.search(r'<c:gapWidth val="(\d+)"/>', excel)
    assert gap is not None
    assert '<c:overlap val="100"/>' in excel
    base = (excel.replace('<c:overlap val="100"/>', "")
            .replace(f'<c:grouping val="{grouping}"/>', '<c:grouping val="clustered"/>')
            .replace('formatCode="0%"', 'formatCode="General"')
            .replace("\\r\\n", "\r\n").encode())  # fmt: skip
    settings = {"grouping": grouping, "gap_width": int(gap[1]), "overlap": 100}
    ours = _changed(base, lambda c: c.set_group(_BAR, **settings))
    assert _same(ours, excel)


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("case", "axis", "settings"),
    [("axis_cat_date", _CAT, {"kind": "date"}), ("axis_cat_reversed", _CAT, {"reversed": True}),
     ("axis_val_min", _VAL, {"min": 5}), ("axis_val_max", _VAL, {"max": 30}),
     ("axis_val_major", _VAL, {"major_unit": 4}), ("axis_val_minor", _VAL, {"minor_unit": 1}),
     ("axis_val_format", _VAL, {"number_format": "0.0"})],
)  # fmt: skip
def test_an_axis_s_scale_is_set_as_excel_sets_it(folder, case, axis, settings):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_axis(axis, **settings))
    assert _same(ours, _excel("chart_features", folder, case))


def test_both_bounds_go_in_the_schema_s_order():
    def change(chart):  # type: ignore[no-untyped-def]
        chart.set_axis(_VAL, min=5, max=30.5)

    ours = _changed(xlio.chart_template("barChart"), change)
    assert '<c:orientation val="minMax"/><c:max val="30.5"/><c:min val="5"/>' in ours


# Excel's charts over ranges without names or categories
DATA_RULE = ("chart_data_rule_mac.tsv", "windows/chart_data_rule.tsv")


@pytest.mark.parametrize("name", DATA_RULE)
@pytest.mark.parametrize(
    ("case", "removed"),
    [("column_numbers_only", ["tx", "cat"]), ("column_one_row", ["tx", "cat"]),
     ("column_one_column", ["tx", "cat"]), ("column_number_headers", ["tx"]),
     ("column_numbers_first", ["cat"]), ("scatter_one_row", ["tx", "xVal"]),
     ("scatter_one_column", ["tx", "xVal"]), ("scatter_numbers_only", ["tx"])],
)  # fmt: skip
def test_a_series_holds_the_data_elements_excel_s_does(name, case, removed):
    """A template's series, ``removed`` taken out, holds the name, categories and values
    Excel's series over the case's range holds, and no other."""
    rows = [
        line.split("\t") for line in (CAPTURES / "drawings" / name).read_text("utf-8").split("\n")
    ]
    elements = ("tx", "cat", "val", "xVal", "yVal")
    excel = {r[4] for r in rows if r[0] == case and r[3:4] == ["ser0"] and r[4] in elements}
    kind = "scatterChart" if case.startswith("scatter") else "barChart"

    def change(chart):  # type: ignore[no-untyped-def]
        for element in removed:
            chart.remove_data(f"chart/plotArea/{kind}/ser/{element}")

    (series,) = re.findall(r"<c:ser>.*?</c:ser>", _changed(xlio.chart_template(kind), change))
    assert {e for e in elements if f"<c:{e}>" in series} == excel


def test_a_removal_of_another_element_or_of_one_absent_is_refused():
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        chart = package.chart(added.part)
        with pytest.raises(ValueError, match="tx, cat or xVal"):
            chart.remove_data("chart/plotArea/barChart/ser/val")
        chart.remove_data("chart/plotArea/barChart/ser/xVal")
        with pytest.raises(KeyError, match="nothing at"):
            package.save_to(io.BytesIO())


def test_a_pivot_chart_s_source_name_is_set_alone():
    from tests.test_pivot_chart_unlink import FILES

    path = FILES / "basic.xlsx"
    with zipfile.ZipFile(path) as z:
        before = z.read("xl/charts/chart1.xml")
    out = io.BytesIO()
    with xlio.edit.open(path) as package:
        package.chart("xl/charts/chart1.xml").set_pivot_source("[grow.xlsx]Pivot!PT")
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        after = z.read("xl/charts/chart1.xml")
    old = re.search(rb"<c:pivotSource><c:name>[^<]*</c:name>", before)
    assert old is not None
    assert after == before.replace(old[0], b"<c:pivotSource><c:name>[grow.xlsx]Pivot!PT</c:name>")


def test_a_source_name_for_a_chart_that_is_no_pivot_chart_is_refused():
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        package.chart(added.part).set_pivot_source("[a.xlsx]P!PT")
        with pytest.raises(KeyError, match="not a pivot chart"):
            package.save_to(io.BytesIO())


@pytest.mark.parametrize("folder", ["windows", ""])
def test_colors_are_varied_by_point_as_excel_varies_them(folder):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_group(_BAR, vary_colors=True))
    assert _same(ours, _excel("chart_features", folder, "vary_colors"))


def test_varied_colors_count_the_points_the_same_edit_gives():
    def change(chart):  # type: ignore[no-untyped-def]
        chart.set_group(_BAR, vary_colors=True)
        points = tuple(xlio.CachePoint(k, str(k)) for k in range(5))
        chart.set_data(f"{_BAR}/ser/val", "numRef", reference="One!$B$2:$B$6",
                       cache=xlio.NumCache("General", 5, points))  # fmt: skip

    assert _changed(xlio.chart_template("barChart"), change).count("<c:dPt>") == 5


@pytest.mark.parametrize(
    ("kind", "change", "message"),
    [("bubbleChart", lambda c: c.add_series("chart/plotArea/bubbleChart"), "doughnut chart"),
     ("doughnutChart", lambda c: c.set_series("chart/plotArea/doughnutChart/ser", color="FF0000"),
      "not recorded")],
)  # fmt: skip
def test_a_change_not_recorded_for_another_kind_is_refused(kind, change, message):
    chart = xlio.chart_template("lineChart").replace(b"lineChart>", kind.encode() + b">")
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(chart, box=BOX)
        with pytest.raises(ValueError, match=message):  # noqa: PT012 - refused at once or at the save
            change(package.chart(added.part))
            package.save_to(io.BytesIO())


# The other kinds (capture chart_kind_changes); the Mac's doughnut is a pie given the type. On
# Windows the job's keys typed nothing into the stock chart's new title (Excel added it, the text
# was lost to the keys' timing): Excel refused nothing there
_MISSED = {("windows", "stockChart_title")}
_KIND_CHANGES = {
    "legend_b": lambda c: c.set_legend("b"),
    "title": lambda c: c.set_title("chart", text="Sales"),
    "grid": lambda c: c.set_axis("chart/plotArea/valAx", major_gridlines=False),
}


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("change", list(_KIND_CHANGES))
@pytest.mark.parametrize("kind", ["areaChart", "doughnutChart", "radarChart", "stockChart"])
def test_the_other_kinds_are_changed_as_excel_changes_them(kind, change, folder):
    case = f"{kind}_{change}"
    if case == "doughnutChart_grid":
        pytest.skip("a doughnut has no axes")
    if (folder, case) in _MISSED:
        pytest.skip("the keys' text did not land")
    ours = _changed(xlio.chart_template(kind), _KIND_CHANGES[change])  # type: ignore[arg-type]
    if kind == "doughnutChart" and not folder:
        ours = ours.replace('<c:holeSize val="75"/>', '<c:holeSize val="50"/>')
    assert _same(ours, _excel("chart_kind_changes", folder, case))


def _series_looks(xml: str) -> list[str]:
    """Each series without its data, the random ids aside."""
    return [_RANDOM.sub(r"\1\2", re.sub(r"<c:(tx|cat|val)>.*?</c:\1>", "", s))
            for s in re.findall(r"<c:ser>.*?</c:ser>", xml)]  # fmt: skip


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("kind", ["areaChart", "radarChart"])
def test_series_added_to_an_area_or_radar_chart_are_formatted_as_excel_formats_them(kind, folder):
    def change(chart):  # type: ignore[no-untyped-def]
        for _ in range(6):
            chart.add_series(f"chart/plotArea/{kind}")

    ours = _changed(xlio.chart_template(kind), change)
    assert _series_looks(ours) == _series_looks(_excel("chart_kind_changes", folder, f"{kind}_7"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_an_area_chart_is_stacked_as_excel_stacks_it(folder):
    def change(chart):  # type: ignore[no-untyped-def]
        chart.set_group("chart/plotArea/areaChart", grouping="stacked")

    ours = _changed(xlio.chart_template("areaChart"), change)
    assert _same(ours, _excel("chart_kind_changes", folder, "area_stacked"))


# Data labels on the other kinds (capture chart_kind_labels): Add Chart Element > Data Labels >
# Show on Windows, at Excel's own place. The Mac's object model writes them without leader lines,
# not the ribbon's form, so Windows is the twin compared, as for chart_features' labels
@pytest.mark.parametrize("kind", ["areaChart", "radarChart", "stockChart"])
def test_data_labels_are_shown_on_the_other_kinds_as_excel_shows_them(kind):
    def change(chart):  # type: ignore[no-untyped-def]
        chart.set_data_labels(f"chart/plotArea/{kind}", show_val=True)

    ours = _changed(xlio.chart_template(kind), change)
    assert _same(ours, _excel("chart_kind_labels", "windows", f"{kind}_show"))


def test_a_doughnut_s_labels_are_removed_as_excel_removes_them():
    from xlio import _charts

    shown = _charts.with_data_labels(xlio.chart_template("doughnutChart"), "c",
                                     "chart/plotArea/doughnutChart", "")  # fmt: skip
    ours = _changed(shown, lambda c: c.set_data_labels("chart/plotArea/doughnutChart",
                                                       show_val=False))  # fmt: skip
    assert _same(ours, _excel("chart_kind_labels", "windows", "doughnutChart_none"))
    with pytest.raises(ValueError, match="how Excel shows them"):
        _changed(shown, lambda c: c.set_data_labels("chart/plotArea/doughnutChart",
                                                    show_val=True))  # fmt: skip
