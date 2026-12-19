"""What Excel takes a chart's setting for where its element is there without a value.

    uv run python -m capture.chart_bare_values write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_bare_values read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_bare_values mac                      # <suite>.tsv

``chart_left_out``'s charts, written by hand without their settings, each given one or two of them
as an empty element (``<c:varyColors/>``): every flag the chart model reads, and the settings that
are no flags. Each is put in the same two workbooks, XlsxWriter's, which says Excel 2007 saved it,
and openpyxl's, which says another program did (``2007_`` and ``other_``), and opened, asked,
saved and recorded as ``chart_left_out``'s are. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, chart_left_out, cli, pivot_totals
from capture.chart_left_out import _bars, _chart, _lines, _points, _ser

SUITE = "chart_bare_values"
_TITLE = chart_left_out._TITLE
_FITTED = (
    '<c:trendline><c:trendlineType val="linear"/><c:dispRSqr/><c:dispEq/></c:trendline>'
    '<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/>'
    '<c:noEndCap/><c:val val="1"/></c:errBars>'
)
CHARTS: dict[str, str] = {
    "delete": _chart(_bars("")).replace('<c:delete val="0"/>', "<c:delete/>"),
    "varied_column": _chart(_bars("<c:varyColors/>", count=1)),
    "varied_columns": _chart(_bars("<c:varyColors/>")),
    "varied_line": _chart(_lines(_ser(0), inner="<c:varyColors/>")),
    "varied_pie": _chart(f"<c:pieChart><c:varyColors/>{_ser(0)}</c:pieChart>"),
    "title_overlay": _chart(_bars(""), title=f"{_TITLE}<c:overlay/></c:title>"),
    "legend_overlay": _chart(_bars(""), legend="<c:legend><c:overlay/></c:legend>"),
    "legend_overlay_one": _chart(_bars("", count=1), legend="<c:legend><c:overlay/></c:legend>"),
    "legend_overlay_one_on": _chart(
        _bars("", count=1), legend='<c:legend><c:overlay val="1"/></c:legend>'
    ),
    "title_deleted": _chart(_bars("", count=1), title="<c:autoTitleDeleted/>"),
    "title_deleted_titled": _chart(
        _bars("", count=1), title=f"{_TITLE}</c:title><c:autoTitleDeleted/>"
    ),
    "visible_only": _chart(_bars(""), legend="<c:legend/><c:plotVisOnly/>"),
    "smooth_line": _chart(_lines(_ser(0, after="<c:smooth/>"))),
    "smooth_scatter": _chart(_points(_ser(0, scatter=True, after="<c:smooth/>")), first="valAx"),
    "fitted": _chart(_points(_ser(0, _FITTED, scatter=True)), first="valAx"),
    "inverted": _chart(_bars("", count=1).replace("<c:cat>", "<c:invertIfNegative/><c:cat>")),
    # no flags
    "grouping": _chart(_bars("<c:grouping/>")),
    "gap_width": _chart(_bars("", "<c:gapWidth/>")),
    "overlap": _chart(_bars("", "<c:overlap/>")),
    "legend_position": _chart(_bars(""), legend="<c:legend><c:legendPos/></c:legend>"),
    "blanks": _chart(_bars(""), legend="<c:legend/><c:dispBlanksAs/>"),
    "orientation": _chart(_bars("")).replace(
        "<c:scaling/>", "<c:scaling><c:orientation/></c:scaling>"
    ),
    "marker_size": _chart(
        _lines(_ser(0, '<c:marker><c:symbol val="circle"/><c:size/></c:marker>'))
    ),
}
CASES = {f"{said}_{name}": (said, name) for name in CHARTS for said in chart_left_out.WRITERS}


def base(case: str) -> bytes:
    """The case's workbook."""
    said, name = CASES[case]
    return chart_left_out.book(said, CHARTS[name])


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "press_keys", "sheet": "One", "select": "A10",
                    "keys": [{"picture": case.replace("_", "")}]}] for case in CASES}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open a chart whose settings have no value, and save an .xlsx copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {case: folder / f"{case}.xlsx" for case in CASES}
    for case, path in paths.items():
        path.write_bytes(base(case))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_bare_values.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each case's workbook (a chart part with settings",
        "  written without a value, in a workbook of openpyxl's or XlsxWriter's:",
        "  capture/chart_bare_values.py), pictures Excel's window and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_bare_values.py", method, job, result, _steps(),
                          chart_left_out.records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_bare_values.tsv``."""
    method = (
        "each case's workbook (a chart part with settings written without a value, in a workbook "
        "of openpyxl's or XlsxWriter's: capture/chart_bare_values.py) opened, the chart asked for "
        "each setting through AppleScript's object model, and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/chart_bare_values.py", list(CASES), base, lambda _: None, method,
        chart_left_out.records, body=lambda _: chart_left_out.asking(),
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
