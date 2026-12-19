"""What Excel writes when a chart that has formatting of its own is changed, one thing at a time.

    uv run python -m capture.chart_change write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_change read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_change mac                      # <suite>_mac.tsv
    uv run python -m capture.chart_change formatted OUT           # the workbook, by Excel for Mac

``tests/files/drawings/chart_change_base.xlsx`` holds a sheet ``Data`` of seven regions and three
quarters, four rows of numbers, and eight charts, none with a style part: ``Columns``, ``Lines``,
``Points`` (a scatter chart), ``Share`` (a pie), ``Bare`` (columns without a title or a legend),
``Auto`` (columns with Excel's automatic title), ``Bars`` and ``Fixed`` (columns with fixed bounds
and units, reversed categories, data labels and a title read from a cell). Excel for Mac gave them
formatting through AppleScript's object model (``FORMATS``: colors, font sizes, a plot area moved)
and saved the workbook (``formatted``), kept without the names and the path it wrote into it as
``chart_change_excel_mac.xlsx``; each case opens that file. On the Mac (``CASES``) it makes one
change to one chart through the object model and saves. On Windows (``WINDOWS``): titles, legends,
gridlines and data labels by Chart Design > Add Chart Element's key tips on the chart selected, and
an axis's scale, order and kind by the job format's ``chart_axis``, in the version that lists it:
https://github.com/sheetmill/sheetmill/blob/54814f77946210b81d79a36259a3caa10d8d5632/docs/capture-jobs.md

Recorded per case: the changed chart's part as saved, whole, or that the chart is gone, or the error
where Excel refused a statement. ``none`` changes nothing. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

from capture import chart_template, cli, drawing_books
from capture.excel import refuse_open_workbooks
from capture.probe import CONTAINER

SUITE = "chart_change"
BASE = drawing_books.FILES / "chart_change_base.xlsx"
BOOK = drawing_books.FILES / "chart_change_excel_mac.xlsx"
COLUMNS = "chart\tkind\tvalue"
VALUE = "(get axis c axis type value axis which axis primary axis)"
CATEGORY = "(get axis c axis type category axis which axis primary axis)"
_SERIES = "=SERIES({},{},{},{})"
# each chart's formatting, as statements on its chart ``c``
_TEXT = (
    "set font size of font object of chart title of c to 18\n"
    "set color of font object of chart title of c to {{192, 0, 0}}\n"
)
FORMATS = {
    "Columns": _TEXT.format() + "set color of interior object of series 1 of c to {0, 112, 192}\n"
    f"set font size of font object of tick labels of {VALUE} to 11\n"
    f"set color of border of major gridlines of {VALUE} to {{0, 176, 80}}\n"
    "set font size of font object of legend object of c to 12\n"
    "set top of plot area object of c to 40\n",
    "Lines": _TEXT.format() + "set color of border of series 1 of c to {0, 112, 192}\n",
    "Points": _TEXT.format(),
    "Share": _TEXT.format(),
    "Auto": "set font size of font object of chart title of c to 18\n",
    "Bars": "set color of interior object of series 1 of c to {0, 112, 192}\n",
    "Bare": "set color of interior object of series 1 of c to {255, 192, 0}\n",
    "Fixed": _TEXT.format() + "set color of interior object of series 2 of c to {112, 48, 160}\n",
}


def _formula(name: str, categories: str, values: str, order: int) -> str:
    return '"' + _SERIES.format(name, categories, values, order).replace('"', '\\"') + '"'


_CAT, _V1, _V2, _V3 = ("Data!$A$2:$A$8", "Data!$B$2:$B$8", "Data!$C$2:$C$8", "Data!$D$2:$D$8")
_FIRST = '"First"'
# case: the chart, and the statements on its chart ``c`` (its chart object ``o``)
CASES: dict[str, tuple[str, str]] = {
    "none": ("Columns", ""),
    "title_text": ("Columns", 'set chart title text of chart title of c to "Total"\n'),
    "title_reference": ("Columns", 'set formula of chart title of c to "=Data!$A$1"\n'),
    "title_none": ("Columns", "set has title of c to false\n"),
    "title_text_over_reference": (
        "Fixed", 'set chart title text of chart title of c to "Total"\n',
    ),
    "auto_title_text": ("Auto", 'set chart title text of chart title of c to "Total"\n'),
    "auto_title_reference": ("Auto", 'set formula of chart title of c to "=Data!$A$1"\n'),
    "bars_reversed": ("Bars", f"set reverse plot order of {CATEGORY} to true\n"),
    "bars_min": ("Bars", f"set minimum scale of {VALUE} to 5\n"),
    "bars_stacked": ("Bars", "set chart type of c to bar stacked\n"),
    "bars_gap": ("Bars", "set gap width of chart group 1 of c to 50\n"),
    "title_added": (
        "Bare", 'set has title of c to true\nset chart title text of chart title of c to "Total"\n',
    ),
    "legend_top": ("Columns", "set position of legend object of c to legend position top\n"),
    "legend_none": ("Columns", "set has legend of c to false\n"),
    "legend_added": (
        "Bare",
        "set has legend of c to true\n"
        "set position of legend object of c to legend position right\n",
    ),
    "val_min": ("Columns", f"set minimum scale of {VALUE} to 5\n"),
    "val_max": ("Columns", f"set maximum scale of {VALUE} to 40\n"),
    "val_units": (
        "Columns", f"set major unit of {VALUE} to 10\nset minor unit of {VALUE} to 2.5\n",
    ),
    "val_min_fixed": ("Fixed", f"set minimum scale of {VALUE} to 2\n"),
    "val_bounds_auto": (
        "Fixed",
        f"set minimum scale is auto of {VALUE} to true\n"
        f"set maximum scale is auto of {VALUE} to true\n",
    ),
    "val_units_auto": (
        "Fixed",
        f"set major unit is auto of {VALUE} to true\nset minor unit is auto of {VALUE} to true\n",
    ),
    "val_number_format": (
        "Columns", f'set number format of tick labels of {VALUE} to "0.0"\n',
    ),
    "val_log": ("Columns", f"set scale type of {VALUE} to scale logarithmic\n"),
    "val_reversed": ("Columns", f"set reverse plot order of {VALUE} to true\n"),
    "val_deleted": (
        "Columns",
        "set has axis c axis exists false axis type value axis axis group primary axis\n",
    ),
    "val_title": (
        "Columns",
        f'set has title of {VALUE} to true\nset caption of axis title of {VALUE} to "Units"\n',
    ),
    "cat_reversed": ("Columns", f"set reverse plot order of {CATEGORY} to true\n"),
    "cat_reversed_off": ("Fixed", f"set reverse plot order of {CATEGORY} to false\n"),
    "cat_text": ("Columns", f"set category type of {CATEGORY} to category scale\n"),
    "cat_date": ("Columns", f"set category type of {CATEGORY} to time scale\n"),
    "grid_major_off": ("Columns", f"set has major gridlines of {VALUE} to false\n"),
    "grid_minor_on": ("Columns", f"set has minor gridlines of {VALUE} to true\n"),
    "grid_category_on": ("Columns", f"set has major gridlines of {CATEGORY} to true\n"),
    "x_bounds": (
        "Points", f"set minimum scale of {CATEGORY} to 5\nset maximum scale of {CATEGORY} to 50\n",
    ),
    "gap_width": ("Columns", "set gap width of chart group 1 of c to 50\n"),
    "overlap": ("Columns", "set overlap of chart group 1 of c to 20\n"),
    "vary_colors": ("Bare", "set vary by categories of chart group 1 of c to true\n"),
    "stacked": ("Columns", "set chart type of c to column stacked\n"),
    "percent_stacked": ("Columns", "set chart type of c to column stacked 100\n"),
    "labels_added": (
        "Columns", "repeat with k from 1 to 2\nset has data labels of series k of c to true\n"
        "end repeat\n",
    ),
    "labels_none": (
        "Fixed", "repeat with k from 1 to 2\nset has data labels of series k of c to false\n"
        "end repeat\n",
    ),
    "series_values": (
        "Columns", f"set formula of series 2 of c to {_formula('Data!$C$1', _CAT, _V3, 2)}\n",
    ),
    "series_shorter": (
        "Columns",
        "set formula of series 1 of c to "
        + _formula("Data!$B$1", "Data!$A$2:$A$5", "Data!$B$2:$B$5", 1) + "\n",
    ),
    "series_name_text": (
        "Columns", f"set formula of series 1 of c to {_formula(_FIRST, _CAT, _V1, 1)}\n",
    ),
    "series_name_none": (
        "Columns", f"set formula of series 1 of c to {_formula('', _CAT, _V1, 1)}\n",
    ),
    "series_categories_none": (
        "Columns", f"set formula of series 1 of c to {_formula('Data!$B$1', '', _V1, 1)}\n",
    ),
    "series_added": (
        "Columns",
        "make new series at c\n"
        f"set formula of series 3 of c to {_formula('Data!$D$1', _CAT, _V3, 3)}\n",
    ),
    "series_longer": (
        "Columns",
        "set formula of series 1 of c to "
        + _formula("Data!$B$1", "Data!$A$2:$A$9", "Data!$B$2:$B$9", 1) + "\n",
    ),
    "series_later_start": (
        "Columns",
        "set formula of series 1 of c to "
        + _formula("Data!$B$1", "Data!$A$4:$A$8", "Data!$B$4:$B$8", 1) + "\n",
    ),
    "series_other_cells": (
        "Columns",
        "set formula of series 1 of c to "
        + _formula("Data!$B$1", _CAT, "Data!$D$2:$D$8", 1) + "\n",
    ),
    "series_name_cell": (
        "Columns", f"set formula of series 1 of c to {_formula('Data!$D$1', _CAT, _V1, 1)}\n",
    ),
    "series_second_categories": (
        "Columns", f"set formula of series 2 of c to {_formula('Data!$C$1', _V3, _V2, 2)}\n",
    ),
    "series_first_categories": (
        "Columns", f"set formula of series 1 of c to {_formula('Data!$B$1', _V3, _V1, 1)}\n",
    ),
    "x_values_other": (
        "Points", "set formula of series 1 of c to "
        + _formula("Data!$B$12", "Data!$C$13:$C$16", "Data!$B$13:$B$16", 1) + "\n",
    ),
    "data_longer": (
        "Columns", 'set source data c source range "A1:C9" of worksheet "Data" of active workbook '
        "plot by by columns\n",
    ),
    "legend_top_right": (
        "Columns", "set position of legend object of c to legend position corner\n",
    ),
    "markers_line_none": ("Lines", "set marker style of series 1 of c to marker style none\n"),
    "series_removed": ("Columns", "delete series 2 of c\n"),
    "series_first_removed": ("Columns", "delete series 1 of c\n"),
    "series_color": ("Columns", "set color of interior object of series 2 of c to {255, 0, 0}\n"),
    "markers_one": ("Lines", "set marker style of series 1 of c to marker style circle\n"),
    "markers_none": ("Points", "set marker style of series 1 of c to marker style none\n"),
    "smooth_one": ("Points", "set smooth of series 1 of c to true\n"),
    "data_wider": (
        "Columns", 'set source data c source range "A1:D8" of worksheet "Data" of active workbook '
        "plot by by columns\n",
    ),
    "data_narrower": (
        "Columns", 'set source data c source range "A1:B8" of worksheet "Data" of active workbook '
        "plot by by columns\n",
    ),
    "data_shorter": (
        "Columns", 'set source data c source range "A1:C5" of worksheet "Data" of active workbook '
        "plot by by columns\n",
    ),
    "data_rows": (
        "Columns", 'set source data c source range "A1:C3" of worksheet "Data" of active workbook '
        "plot by by rows\n",
    ),
    "deleted": ("Columns", "delete o\n"),
}  # fmt: skip


# Windows: the same file, the changes a person makes by the Chart Design tab's key tips on a chart
# selected by Ctrl+Alt+5 (the sheet's first object) and Tab, and the axis's by ``chart_axis``
_W = {"wait": 1}
_PLACES = ("Columns", "Lines", "Points", "Share", "Bare", "Fixed", "Auto", "Bars")


def _design(chart: str, *keys: object) -> list[dict[str, Any]]:
    select: list[object] = [{"chord": ["ctrl", "alt", "5"]}, _W]
    select += [{"key": "tab"}, _W] * _PLACES.index(chart)
    add = [{"key": "alt"}, "JC", _W, "A", _W]
    return [{"op": "press_keys", "sheet": "Data", "select": "A20",
             "keys": [*select, *add, *keys, _W, {"key": "escape"}]}]  # fmt: skip


def _scale(chart: str, axis: str = "value", **given: object) -> list[dict[str, Any]]:
    return [{"op": "chart_axis", "sheet": "Data", "chart": chart, "axis": axis, **given}]


WINDOWS: dict[str, tuple[str, list[dict[str, Any]]]] = {
    "none": ("Columns", []),
    "ribbon_title_added": ("Bare", _design("Bare", "C", _W, "A")),
    "ribbon_title_none": ("Columns", _design("Columns", "C", _W, "N")),
    "ribbon_legend_added": ("Bare", _design("Bare", "L", _W, "R")),
    "ribbon_legend_top": ("Columns", _design("Columns", "L", _W, "T")),
    "ribbon_legend_none": ("Columns", _design("Columns", "L", _W, "N")),
    "ribbon_grid_minor_on": ("Columns", _design("Columns", "G", _W, "Z")),
    "ribbon_grid_category_on": ("Columns", _design("Columns", "G", _W, "V")),
    "ribbon_grid_major_off": ("Columns", _design("Columns", "G", _W, "H")),
    "ribbon_labels_added": ("Columns", _design("Columns", "D", _W, "O")),
    "ribbon_labels_none": ("Fixed", _design("Fixed", "D", _W, "N")),
    "ribbon_labels_moved": ("Fixed", _design("Fixed", "D", _W, "C")),
    "val_min": ("Columns", _scale("Columns", minimum_scale=5)),
    "val_max": ("Columns", _scale("Columns", maximum_scale=40)),
    "val_units": ("Columns", _scale("Columns", major_unit=10, minor_unit=2.5)),
    "val_min_fixed": ("Fixed", _scale("Fixed", minimum_scale=2)),
    "val_number_format": ("Columns", _scale("Columns", number_format="0.0")),
    "val_reversed": ("Columns", _scale("Columns", reverse_plot_order=True)),
    "cat_reversed": ("Columns", _scale("Columns", "category", reverse_plot_order=True)),
    "cat_reversed_off": ("Fixed", _scale("Fixed", "category", reverse_plot_order=False)),
    "cat_text": ("Columns", _scale("Columns", "category", category_type="category")),
    "cat_date": ("Columns", _scale("Columns", "category", category_type="time")),
}


def charts(path: Path) -> dict[str, str]:
    """Each chart of the workbook's one drawing: its object's name, and its part on one line."""
    with zipfile.ZipFile(path) as z:
        rels = dict(re.findall(
            r'Id="(rId\d+)"[^>]*Target="\.\./charts/([^"]+)"',
            z.read("xl/drawings/_rels/drawing1.xml.rels").decode(),
        ))  # fmt: skip
        frames = re.findall(
            r'<xdr:cNvPr id="\d+" name="([^"]+)".*?<c:chart [^>]*r:id="(rId\d+)"',
            z.read("xl/drawings/drawing1.xml").decode(), re.S,
        )  # fmt: skip
        return {
            name: re.sub(r"[\r\n]+", " ", z.read(f"xl/charts/{rels[rid]}").decode()).strip()
            for name, rid in frames
        }


def _chart(case: str) -> str:
    return (CASES | WINDOWS)[case][0]


def rows(case: str, path: Path) -> list[str]:
    """The changed chart's part, or that the chart is gone."""
    chart, found = _chart(case), charts(path)
    if chart in found:
        return [f"{chart}\tpart\t{found[chart]}"]
    return [f"{chart}\tgone\t{' '.join(found)}"]


def _label(case: str) -> str:
    return f"{_chart(case)}\t"


def workbooks() -> list[Any]:
    """The Windows job's workbooks."""
    return drawing_books.workbooks({c: s for c, (_, s) in WINDOWS.items()}, lambda _: BOOK.name)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: what changes to a formatted chart write"
    return drawing_books.write(job_id, out, purpose, workbooks(), [BOOK])


def windows_read(job: Path, result: Path) -> Path:
    """The Windows job's result, recorded."""
    return drawing_books.read(SUITE, COLUMNS, list(WINDOWS), rows, job, result, _label)


def _change(chart: str, statements: str) -> None:
    """The statements on the chart ``c`` (its chart object ``o``), each told by itself."""
    head = (f'set o to chart object "{chart}" of worksheet "Data" of active workbook\n'
            "set c to chart of o\n")  # fmt: skip
    for statement in [statements] if "repeat" in statements else statements.splitlines():
        drawing_books.tell(head + statement)


def mac() -> Path:
    """The Mac capture."""
    return drawing_books.mac(
        SUITE, COLUMNS, list(CASES), lambda _: BOOK.read_bytes(),
        lambda case: _change(*CASES[case]), rows,
        f"one chart of {BOOK.name} changed through AppleScript's object model", _label,
    )  # fmt: skip


def formatted(out: Path) -> Path:
    """``BASE`` with its charts formatted (``FORMATS``), as Excel for Mac saves it."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / f"xlio_{SUITE}_formatted.xlsx"
    path.write_bytes(BASE.read_bytes())
    try:
        drawing_books.tell(
            f'set display alerts to false\nopen workbook workbook file name "{path}"'
        )
        for chart, statements in FORMATS.items():
            _change(chart, statements)
        drawing_books.tell("save active workbook")
        out.write_bytes(path.read_bytes())
    finally:
        chart_template._close(path)
        path.unlink(missing_ok=True)
    return out


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "formatted": (formatted, ["out:path"], "format the charts in Excel for Mac and save"),
    })  # fmt: skip
