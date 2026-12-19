"""What Excel takes a chart's settings for where its part leaves them out, by chart type.

    uv run python -m capture.chart_left_out write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_left_out read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_left_out mac                      # <suite>.tsv

``CHARTS`` are chart parts written by hand with no setting but the ones a chart cannot be drawn
without: no ``varyColors``, ``grouping``, ``gapWidth``, ``overlap``, ``marker``, ``smooth``,
``autoTitleDeleted``, ``overlay``, ``legendPos``, ``plotVisOnly`` or ``dispBlanksAs``, no
``orientation``, ``sourceLinked``, ``dispRSqr``, ``dispEq`` or ``noEndCap``; the cases named for a
setting hold that one. Each is put in two workbooks, ``axis_missing``'s of XlsxWriter, which says
Excel 2007 saved it, and of openpyxl, which says another program did (``2007_`` and ``other_``).
Excel opens each and saves an ``.xlsx`` copy; on Windows its window is pictured, and on the Mac
the chart's object model is asked for each setting (``ASKED``), kept in columns ``Y`` and ``Z``.
Recorded: the copy's chart part whole, and those cells. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, axis_missing, cli, pivot_totals
from capture.pivot_load import _one_line, anonymous

SUITE = "chart_left_out"
WRITERS = {"2007": "xlsxwriter", "other": "openpyxl"}
PART = "xl/charts/chart1.xml"
_HEAD = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c='
    '"http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a='
    '"http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>'
)
_TITLE = "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx>"
_AXES = '<c:axId val="10"/><c:axId val="20"/>'


def _ser(k: int, inner: str = "", *, scatter: bool = False, after: str = "") -> str:
    """Series ``k``: column B, then column A, over column A's rows."""
    x, y = ("xVal", "yVal") if scatter else ("cat", "val")
    column = "BA"[k]
    return (
        f'<c:ser><c:idx val="{k}"/><c:order val="{k}"/>{inner}'
        f"<c:{x}><c:numRef><c:f>One!$A$1:$A$3</c:f></c:numRef></c:{x}>"
        f"<c:{y}><c:numRef><c:f>One!${column}$1:${column}$3</c:f></c:numRef></c:{y}>{after}</c:ser>"
    )


def _axis(name: str, own: int, other: int, pos: str, more: str = "") -> str:
    return (
        f'<c:{name}><c:axId val="{own}"/><c:scaling/><c:delete val="0"/><c:axPos val="{pos}"/>'
        f'{more}<c:crossAx val="{other}"/></c:{name}>'
    )


def _chart(
    groups: str, *, first: str = "catAx", title: str = "", legend: str = "<c:legend/>",
    number: str = "",
) -> str:  # fmt: skip
    axes = "" if "axId" not in groups else (
        _axis(first, 10, 20, "b") + _axis("valAx", 20, 10, "l", number))  # fmt: skip
    return f"{_HEAD}{title}<c:plotArea>{groups}{axes}</c:plotArea>{legend}</c:chart></c:chartSpace>"


def _bars(inner: str, more: str = "", *, count: int = 2, direction: str = "col") -> str:
    series = "".join(_ser(k) for k in range(count))
    return f'<c:barChart><c:barDir val="{direction}"/>{inner}{series}{more}{_AXES}</c:barChart>'


def _lines(series: str, more: str = "", inner: str = "") -> str:
    return f"<c:lineChart>{inner}{series}{more}{_AXES}</c:lineChart>"


def _points(series: str, style: str = "lineMarker") -> str:
    return f'<c:scatterChart><c:scatterStyle val="{style}"/>{series}{_AXES}</c:scatterChart>'


_CIRCLE = '<c:marker><c:symbol val="circle"/></c:marker>'
_EMPTY_MARKER = "<c:marker/>"
_TREND = '<c:trendline><c:trendlineType val="linear"/></c:trendline>'
_BARS = (
    '<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/>'
    '<c:val val="1"/></c:errBars>'
)
CHARTS: dict[str, str] = {
    "column": _chart(_bars("", count=1)),
    "columns": _chart(_bars("")),
    "bars": _chart(_bars("", direction="bar")),
    "stacked": _chart(_bars('<c:grouping val="stacked"/>')),
    "percent": _chart(_bars('<c:grouping val="percentStacked"/>')),
    "stacked_overlap": _chart(_bars('<c:grouping val="stacked"/>', '<c:overlap val="100"/>')),
    "line": _chart(_lines(_ser(0))),
    "lines": _chart(_lines(_ser(0) + _ser(1))),
    "line_group_marker": _chart(_lines(_ser(0) + _ser(1), '<c:marker val="1"/>')),
    "line_group_bare_marker": _chart(_lines(_ser(0) + _ser(1), "<c:marker/>")),
    "line_group_no_marker": _chart(_lines(_ser(0) + _ser(1), '<c:marker val="0"/>')),
    "line_series_marker": _chart(_lines(_ser(0, _CIRCLE) + _ser(1))),
    "line_empty_marker": _chart(_lines(_ser(0, _EMPTY_MARKER) + _ser(1), '<c:marker val="1"/>')),
    "line_smooth_bare": _chart(_lines(_ser(0, after="<c:smooth/>") + _ser(1))),
    "line_group_smooth": _chart(_lines(_ser(0) + _ser(1), '<c:smooth val="1"/>')),
    "scatter": _chart(_points(_ser(0, scatter=True)), first="valAx"),
    "scatter_smooth": _chart(_points(_ser(0, scatter=True), "smoothMarker"), first="valAx"),
    "scatter_line": _chart(_points(_ser(0, scatter=True), "line"), first="valAx"),
    "scatter_marker": _chart(_points(_ser(0, scatter=True), "marker"), first="valAx"),
    "scatter_none": _chart(_points(_ser(0, scatter=True), "none"), first="valAx"),
    "scatters": _chart(_points(_ser(0, scatter=True) + _ser(1, scatter=True)), first="valAx"),
    "added": _chart(_points(_ser(0, _TREND + _BARS, scatter=True)), first="valAx"),
    "pie": _chart(f"<c:pieChart>{_ser(0)}</c:pieChart>"),
    "doughnut": _chart(f"<c:doughnutChart>{_ser(0)}</c:doughnutChart>"),
    "areas": _chart(f"<c:areaChart>{_ser(0)}{_ser(1)}{_AXES}</c:areaChart>"),
    "radar": _chart(f'<c:radarChart><c:radarStyle val="marker"/>{_ser(0)}{_AXES}</c:radarChart>'),
    "combo": _chart(_bars("", count=1) + _lines(_ser(1))),
    "titled": _chart(_bars("", count=1), title=f"{_TITLE}</c:title>"),
    "title_auto": _chart(_bars("", count=1), title="<c:title/>"),
    "title_kept": _chart(_bars("", count=1), title='<c:autoTitleDeleted val="0"/>'),
    "title_deleted": _chart(_bars("", count=1), title='<c:autoTitleDeleted val="1"/>'),
    "number_format": _chart(_bars("", count=1), number='<c:numFmt formatCode="0.00"/>'),
}
CASES = {f"{said}_{name}": (said, name) for name in CHARTS for said in WRITERS}
# a setting by its place in the model, and what the Mac's object model calls it
_GROUP = "chart group 1 of c"
_SERIES = "series 1 of c"
ASKED: dict[str, str] = {
    "has title": "has title of c",
    "title overlay": "include in layout of chart title of c",
    "legend overlay": "include in layout of legend object of c",
    "legend position": "position of legend object of c",
    "varied": f"vary by categories of {_GROUP}",
    "gap": f"gap width of {_GROUP}",
    "overlap": f"overlap of {_GROUP}",
    "type": f"chart type of {_SERIES}",
    "marker": f"marker style of {_SERIES}",
    "marker size": f"marker size of {_SERIES}",
    "smooth": f"smooth of {_SERIES}",
    "inverted": f"invert if negative of {_SERIES}",
    "blanks": "display blanks as of c",
    "visible only": "plot visible only of c",
    "equation": f"display equation of trendline 1 of {_SERIES}",
    "squared": f"display R squared of trendline 1 of {_SERIES}",
    "caps": f"end style of error bars of {_SERIES}",
}


def base(case: str) -> bytes:
    """The case's workbook: the writer's, its chart part replaced."""
    said, name = CASES[case]
    return book(said, CHARTS[name])


def book(said: str, chart: str) -> bytes:
    """The workbook that says ``said`` saved it, its chart part ``chart``."""
    out = io.BytesIO()
    made = io.BytesIO(axis_missing.written(WRITERS[said], "column", {}))
    with zipfile.ZipFile(made) as z, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as new:
        for part in z.namelist():
            new.writestr(part, chart.encode() if part == PART else z.read(part))
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """The copy's chart part whole, and what Excel for Mac told of its settings."""
    import xlio

    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        out = [["part", n, _one_line(z.read(n).decode())] for n in sorted(z.namelist())
               if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]  # fmt: skip
    with xlio.open(io.BytesIO(data)) as book:
        cells = {(c.row, c.column): str(c.value) for c in book["One"].cells() if c.column >= 25}
    return out + [["told", cells[row, 25], cells[row, 26]] for row, column in sorted(cells)
                  if column == 25]  # fmt: skip


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "press_keys", "sheet": "One", "select": "A10",
                    "keys": [{"picture": case.replace("_", "")}]}] for case in CASES}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open a chart that leaves its settings out, and save an .xlsx copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {case: folder / f"{case}.xlsx" for case in CASES}
    for case, path in paths.items():
        path.write_bytes(base(case))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_left_out.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each case's workbook (a chart part that leaves",
        "  its settings out, in a workbook of openpyxl's or XlsxWriter's:",
        "  capture/chart_left_out.py), pictures Excel's window and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_left_out.py", method, job, result, _steps(),
                          records, refusals=True)  # fmt: skip


def asking() -> str:
    """The statements that ask Excel for Mac for each setting of the chart (``ASKED``)."""
    body = 'set c to chart of chart object 1 of worksheet "One" of wb\n'
    for row, (name, what) in enumerate(ASKED.items(), start=1):
        cell = f'range "{{}}{row}" of worksheet "One" of wb'
        body += (f'set value of {cell.format("Y")} to "{name}"\ntry\nset told to ({what}) as text\n'
                 'on error\nset told to "error"\nend try\n'
                 f'set value of {cell.format("Z")} to told\n')  # fmt: skip
    return body


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_left_out.tsv``."""
    method = (
        "each case's workbook (a chart part that leaves its settings out, in a workbook of "
        "openpyxl's or XlsxWriter's: capture/chart_left_out.py) opened, the chart asked for each "
        "setting through AppleScript's object model, and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/chart_left_out.py", list(CASES), base, lambda _: None, method, records,
        body=lambda _: asking(),
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
