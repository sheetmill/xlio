"""Insert > Chart over categories of each kind: the category axis Excel builds, a pie's rings.

    uv run python -m capture.chart_insert_axis write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_insert_axis read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_insert_axis mac                      # <suite>.tsv
    uv run python -m capture.chart_insert_axis units_write JOB_ID OUT_DIR  # chart_insert_units
    uv run python -m capture.chart_insert_axis units_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_insert_axis units_mac
    uv run python -m capture.chart_insert_axis gaps_write JOB_ID OUT_DIR   # chart_insert_gaps
    uv run python -m capture.chart_insert_axis gaps_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_insert_axis gaps_mac
    uv run python -m capture.chart_insert_axis more_write JOB_ID OUT_DIR   # chart_insert_more
    uv run python -m capture.chart_insert_axis more_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_insert_axis more_mac
    uv run python -m capture.chart_insert_axis percent_write JOB_ID OUT_DIR  # chart_insert_percent
    uv run python -m capture.chart_insert_axis percent_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_insert_axis percent_mac
    uv run python -m capture.chart_insert_axis bare_write JOB_ID OUT_DIR   # chart_insert_bare
    uv run python -m capture.chart_insert_axis bare_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_insert_axis bare_mac

The base (``base``, written by XlsxWriter): sheet ``Data`` holds blocks of a category column and
two number columns under a header row (``BLOCKS``): dates a day apart (``m/d/yyyy``), a month
apart (``mmm-yy``), a year apart (``yyyy``), at irregular spacing (``yyyy-mm-dd``), date-times
hours apart (``m/d/yyyy h:mm``), dates with a text cell among them, dates with a blank cell,
numbers under a blank top-left cell (``General``, and ``0.0``); ten text rows of two series (the
pie and the doughnut); and a stock chart's dates, high, low and close. Each case selects a block
and inserts a chart as a person does, the first of the kind's gallery: a column, bar, line and area
chart over each date and number block, a pie and a doughnut over the ten rows, a stock chart and a
line chart over the stock block. The ``_aptos`` cases insert the stock and line chart over a copy
of the base whose theme part is that of ``tests/files/excel/aptos_base.xlsx`` (Excel's own
workbook of the Aptos theme), all else alike: which setting decides a stock chart's line width.
On Windows by the ribbon's key tips, on the Mac by the menu bar's Insert > Chart, as
``capture/chart_template.py`` inserts them (its routes; the Mac's doughnut is the Pie item's chart
given the type). Recorded per case as ``chart_template`` records: the parts' names, the drawing
and chart parts whole, the style and colors parts measured. Nothing here drives Excel unless told
to.

The suite ``chart_insert_units`` (``UNITS``) inserts a column chart over dates on the 15th of each
month, thirty days apart, on the 15th of June of each year, on the first of months two apart,
a week apart, over times of day alone (``h:mm``) and over one date: what decides a date axis's
base unit. The suite ``chart_insert_gaps`` (``GAPS``) inserts a column chart over four dates at
each of nine gaps, 14 to 364 days: where that unit changes. The suite ``chart_insert_more``
(``MORE``, over the main base with a stock chart's block by day names below it) inserts a radar
chart over dates and over numbers under a blank top-left cell, a column, area and radar chart over
numbers alone (no categories), and a stock chart over day names. The suite
``chart_insert_percent`` (``PERCENT``, over the main base) inserts the area gallery's third item,
a 100% stacked area chart, over four text rows and over four dates of two series (on the Mac the
Area item's chart given the type ``area stacked 100``, as ``capture/chart_kind_changes.py`` makes
its stacked area). The suite ``chart_insert_bare`` (``BARE``, over the main base with two stock
blocks by numbers below it) inserts a stock chart over high, low and close alone, with and without
their header row, and over a column of numbers under a blank top-left cell and under a header, and
a pie and a doughnut over numbers alone, of two series and of one.
"""

from __future__ import annotations

import datetime
import io
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.chart_template import (
    _CHART,
    _MAC_AFTER,
    CASES,
    _charts,
    _close,
    _open,
    _run,
    records,
)
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "chart_insert_axis"
UNITS_SUITE = "chart_insert_units"
ROOT = Path(__file__).resolve().parent.parent
APTOS = ROOT / "tests" / "files" / "excel" / "aptos_base.xlsx"
_D = datetime.datetime
# block: its top-left row (1-based), the categories' number format and the categories (None blank)
BLOCKS: dict[str, tuple[int, str | None, list[object]]] = {
    "daily": (1, "m/d/yyyy", [_D(2026, 1, 5 + k) for k in range(4)]),
    "monthly": (7, "mmm-yy", [_D(2026, 1 + k, 1) for k in range(4)]),
    "yearly": (13, "yyyy", [_D(2023 + k, 1, 1) for k in range(4)]),
    "irregular": (19, "yyyy-mm-dd", [_D(2026, 1, 5), _D(2026, 1, 7), _D(2026, 1, 20),
                                     _D(2026, 2, 3)]),
    "times": (25, "m/d/yyyy h:mm", [_D(2026, 1, 5, 9 + 3 * k) for k in range(4)]),
    "text_among": (31, "m/d/yyyy", [_D(2026, 1, 5), _D(2026, 1, 6), "n/a", _D(2026, 1, 8)]),
    "blank_date": (37, "m/d/yyyy", [_D(2026, 1, 5), _D(2026, 1, 6), None, _D(2026, 1, 8)]),
    "numbers": (43, None, [1, 2, 3, 4]),
    "numbers_format": (49, "0.0", [1, 2, 3, 4]),
}  # fmt: skip
# the suite chart_insert_units: what decides a date axis's base unit, on column charts
UNITS: dict[str, tuple[int, str | None, list[object]]] = {
    "mid_months": (1, "m/d/yyyy", [_D(2026, 1 + k, 15) for k in range(4)]),
    "thirty_days": (7, "m/d/yyyy", [_D(2026, 1, 1), _D(2026, 1, 31), _D(2026, 3, 2),
                                    _D(2026, 4, 1)]),
    "mid_years": (13, "m/d/yyyy", [_D(2023 + k, 6, 15) for k in range(4)]),
    "months_gap": (19, "m/d/yyyy", [_D(2026, 1, 1), _D(2026, 3, 1), _D(2026, 4, 1),
                                   _D(2026, 6, 1)]),
    "weekly": (25, "m/d/yyyy", [_D(2026, 1, 5 + 7 * k) for k in range(4)]),
    "times_only": (31, "h:mm", [_D(1899, 12, 31, 9 + 3 * k) for k in range(4)]),
    "one_date": (37, "m/d/yyyy", [_D(2026, 1, 5)]),
}  # fmt: skip
# the suite chart_insert_gaps: the gaps between dates at which the base unit changes
GAPS_SUITE = "chart_insert_gaps"
GAPS = (14, 21, 27, 28, 29, 59, 180, 300, 364)
# the suite chart_insert_more: the main base with a stock chart's block by day names (A73:D77)
MORE_SUITE = "chart_insert_more"
MORE = {
    "radar_daily": ("A1:C5", "radarChart"),
    "radar_numbers": ("A43:C47", "radarChart"),
    "column_values_only": ("B44:C47", "barChart_col"),
    "area_values_only": ("B44:C47", "areaChart"),
    "radar_values_only": ("B44:C47", "radarChart"),
    "stock_days": ("A73:D77", "stockChart"),
}
# the suite chart_insert_percent: Insert > Chart's 100% stacked area (the area gallery's third
# item; the Mac's Area item given the type), over the main base's text rows and its dates
PERCENT_SUITE = "chart_insert_percent"
PERCENT = {
    "area_percent": ("A55:C59", "areaPercent"),
    "area_percent_dates": ("A1:C5", "areaPercent"),
}
_AREA_KEYS = CASES["areaChart"][1]
# the suite chart_insert_bare: stock charts without categories or over plain numbers, and pies and
# doughnuts of values alone; the main base with two stock blocks by numbers below it (A79:D83, its
# top-left cell blank; A85:D89, headed "Day")
BARE_SUITE = "chart_insert_bare"
BARE = {
    "stock_values_only": ("B68:D71", "stockChart"),
    "stock_values_headed": ("B67:D71", "stockChart"),
    "stock_numbers": ("A79:D83", "stockChart"),
    "stock_numbers_headed": ("A85:D89", "stockChart"),
    "pie_values_only": ("B44:C47", "pieChart"),
    "doughnut_values_only": ("B44:C47", "doughnutChart"),
    "pie_one_column": ("B44:B47", "pieChart"),
    "doughnut_one_column": ("B44:B47", "doughnutChart"),
}
ROUTES: dict[str, tuple[list[object], str, str]] = {
    "areaPercent": ([*_AREA_KEYS[:-1], {"key": "right"}, {"wait": 1}, {"key": "right"},
                     {"wait": 1}, _AREA_KEYS[-1]], "Area",
                    "set chart type of c to area stacked 100\n"),
}  # fmt: skip
PIE_ROW = 55  # ten text rows of two series, A55:C65
STOCK_ROW = 67  # a stock chart's block, A67:D71
STOCK = [(12, 8, 10), (14, 9, 13), (13, 10, 11), (15, 11, 14)]  # high, low, close by day
# kind: the template case of capture/chart_template.py whose keys and menu item it takes
KINDS = {"column": "barChart_col", "bar": "barChart_bar", "line": "lineChart", "area": "areaChart"}


def _blocks(suite: str) -> dict[str, tuple[int, str | None, list[object]]]:
    if suite == GAPS_SUITE:
        start = _D(2026, 1, 5)
        return {f"gap_{g}": (1 + 6 * k, "m/d/yyyy",
                             [start + datetime.timedelta(days=g * j) for j in range(4)])
                for k, g in enumerate(GAPS)}  # fmt: skip
    return BLOCKS if suite == SUITE else UNITS


def _route(route: str) -> tuple[list[object], str, str]:
    """A route's Windows keys after Alt, N, its Mac menu item and what AppleScript does after."""
    if route in ROUTES:
        return ROUTES[route]
    return list(CASES[route][1]), CASES[route][2], _MAC_AFTER.get(route, "")


def cases(suite: str = SUITE) -> dict[str, tuple[str, str]]:
    """Each case's range and the ``chart_template`` case whose route inserts it."""
    out = {}
    if suite == MORE_SUITE:
        return dict(MORE)
    if suite == PERCENT_SUITE:
        return dict(PERCENT)
    if suite == BARE_SUITE:
        return dict(BARE)
    if suite != SUITE:
        return {f"column_{name}": (f"A{row}:C{row + len(values)}", "barChart_col")
                for name, (row, _, values) in _blocks(suite).items()}  # fmt: skip
    for name, (row, _, values) in BLOCKS.items():
        cells = f"A{row}:C{row + len(values)}"
        out.update({f"{kind}_{name}": (cells, route) for kind, route in KINDS.items()})
    pie = f"A{PIE_ROW}:C{PIE_ROW + 10}"
    stock = f"A{STOCK_ROW}:D{STOCK_ROW + len(STOCK)}"
    out.update({"pie_rings": (pie, "pieChart"), "doughnut_rings": (pie, "doughnutChart")})
    for end in ("", "_aptos"):
        out.update({f"stock{end}": (stock, "stockChart"), f"line_stock{end}": (stock, "lineChart")})
    return out


def base(theme: bytes | None = None, suite: str = SUITE) -> bytes:
    """The data the charts are inserted over; with ``theme``, that theme part in place of
    XlsxWriter's."""
    import xlsxwriter  # type: ignore[import-untyped]

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True})
    sheet = wb.add_worksheet("Data")
    for name, (row, fmt, values) in _blocks(
        SUITE if suite in (MORE_SUITE, PERCENT_SUITE, BARE_SUITE) else suite
    ).items():
        r = row - 1
        if name.startswith("numbers"):  # a blank top-left cell
            sheet.write_row(r, 1, ["S1", "S2"])
        else:
            sheet.write_row(r, 0, ["When", "S1", "S2"])
        style = wb.add_format({"num_format": fmt}) if fmt else None
        for k, value in enumerate(values):
            if isinstance(value, datetime.datetime):
                sheet.write_datetime(r + 1 + k, 0, value, style)
            elif value is not None:
                sheet.write(r + 1 + k, 0, value, style)
            sheet.write_row(r + 1 + k, 1, [10 + k, 20 + 3 * k])
    if suite not in (SUITE, MORE_SUITE, PERCENT_SUITE, BARE_SUITE):
        wb.close()
        return out.getvalue()
    r = PIE_ROW - 1
    sheet.write_row(r, 0, ["Region", "Q1", "Q2"])
    for k in range(10):
        sheet.write_row(r + 1 + k, 0, [f"R{k + 1}", 10 + k, 20 + k])
    r = STOCK_ROW - 1
    sheet.write_row(r, 0, ["Date", "High", "Low", "Close"])
    day = wb.add_format({"num_format": "yyyy-mm-dd"})
    for k, prices in enumerate(STOCK):
        sheet.write_datetime(r + 1 + k, 0, _D(2026, 1, 5 + k), day)
        sheet.write_row(r + 1 + k, 1, prices)
    if suite == MORE_SUITE:
        sheet.write_row(72, 0, ["Day", "High", "Low", "Close"])
        for k, prices in enumerate(STOCK):
            sheet.write_row(73 + k, 0, [["Mon", "Tue", "Wed", "Thu"][k], *prices])
    if suite == BARE_SUITE:
        sheet.write_row(78, 1, ["High", "Low", "Close"])
        sheet.write_row(84, 0, ["Day", "High", "Low", "Close"])
        for k, prices in enumerate(STOCK):
            sheet.write_row(79 + k, 0, [k + 1, *prices])
            sheet.write_row(85 + k, 0, [k + 1, *prices])
    wb.close()
    data = out.getvalue()
    if theme is None:
        return data
    swapped = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as z, zipfile.ZipFile(swapped, "w") as w:
        for info in z.infolist():
            body = theme if info.filename == "xl/theme/theme1.xml" else z.read(info)
            w.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return swapped.getvalue()


def _aptos_theme() -> bytes:
    with zipfile.ZipFile(APTOS) as z:
        return z.read("xl/theme/theme1.xml")


def _base_for(case: str, suite: str = SUITE) -> bytes:
    return base(_aptos_theme()) if case.endswith("_aptos") else base(suite=suite)


def _steps(suite: str = SUITE) -> dict[str, list[dict[str, object]]]:
    return {
        case: [{"op": "press_keys", "sheet": "Data", "select": cells,
                "keys": [{"key": "alt"}, "N", *_route(route)[0], {"wait": 1}]}]
        for case, (cells, route) in cases(suite).items()
    }  # fmt: skip


def windows_write(job_id: str, out: Path, suite: str = SUITE) -> Path:
    """The Windows job's folder."""
    purpose = f"{suite}: insert charts over categories of each kind by the ribbon's key tips"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    plain, aptos = folder / "base.xlsx", folder / "base_aptos.xlsx"
    plain.write_bytes(base(suite=suite))
    aptos.write_bytes(base(_aptos_theme()))
    bases = {case: aptos if case.endswith("_aptos") else plain for case in cases(suite)}
    return apply_job.write(job_id, out, purpose, _steps(suite), bases)


def windows_read(job: Path, result: Path, suite: str = SUITE) -> Path:
    """``tests/captures/windows/<suite>.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base (capture/chart_insert_axis.py),",
        "  selects a range and inserts a chart by the Insert tab's key tips (press_keys), and",
        "  saves an .xlsx copy",
    ]
    return apply_job.read(suite, "capture/chart_insert_axis.py", method, job, result,
                          _steps(suite), records, refusals=suite == BARE_SUITE)  # fmt: skip


def mac(suite: str = SUITE) -> Path:
    """The Mac capture: ``tests/captures/<suite>.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (cells, route)) in enumerate(cases(suite).items()):
        _, item, after = _route(route)
        src = CONTAINER / f"xlio_{suite}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{suite}_out{k}.xlsx"
        src.write_bytes(_base_for(case, suite))
        out.unlink(missing_ok=True)
        try:
            _open(src, cells)
            _run('tell application "System Events" to tell process "Microsoft Excel"\n'
                 f"click menu item {_quoted(item)} of {_CHART}\nend tell\ndelay 2")  # fmt: skip
            way = "menu"
            if not _charts():  # a gallery: its first item
                _run('tell application "System Events" to key code 36\ndelay 2')
                way = "menu, Return"
            if after:
                _run('tell application "Microsoft Excel"\nset c to chart of chart object 1 of '
                     f"active sheet\n{after}end tell\ndelay 1")  # fmt: skip
                way += ", " + after.strip()
            _run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines.append("\t".join([case, "route", "", way]))
            lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:300]]))
        finally:
            _close(src, out)
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
    method = (
        "the base (capture/chart_insert_axis.py) opened, a range selected and a chart inserted "
        "by the menu bar's Insert > Chart through System Events, its gallery's first item by "
        "Return where it opens one, and an .xlsx copy saved"
    )
    action = {SUITE: "mac", UNITS_SUITE: "units_mac", MORE_SUITE: "more_mac",
              PERCENT_SUITE: "percent_mac", BARE_SUITE: "bare_mac"}.get(
                  suite, "gaps_mac")  # fmt: skip
    head = [f"# suite: {suite} (capture/chart_insert_axis.py {action}); "
            f"Excel {excel_version()} for Mac, en_US",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            "case\tkind\tindex\txml"]  # fmt: skip
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "units_write": (lambda j, o: windows_write(j, o, UNITS_SUITE), ["job_id", "out:path"],
                        "the base units' Windows job"),
        "units_read": (lambda j, r: windows_read(j, r, UNITS_SUITE), ["job:path", "result:path"],
                       "read the base units' result"),
        "units_mac": (lambda: mac(UNITS_SUITE), [], "the base units on the Mac"),
        "gaps_write": (lambda j, o: windows_write(j, o, GAPS_SUITE), ["job_id", "out:path"],
                       "the gaps' Windows job"),
        "gaps_read": (lambda j, r: windows_read(j, r, GAPS_SUITE), ["job:path", "result:path"],
                      "read the gaps' result"),
        "gaps_mac": (lambda: mac(GAPS_SUITE), [], "the gaps on the Mac"),
        "more_write": (lambda j, o: windows_write(j, o, MORE_SUITE), ["job_id", "out:path"],
                       "the other kinds' Windows job"),
        "more_read": (lambda j, r: windows_read(j, r, MORE_SUITE), ["job:path", "result:path"],
                      "read the other kinds' result"),
        "more_mac": (lambda: mac(MORE_SUITE), [], "the other kinds on the Mac"),
        "percent_write": (lambda j, o: windows_write(j, o, PERCENT_SUITE), ["job_id", "out:path"],
                          "the 100% stacked area's Windows job"),
        "percent_read": (lambda j, r: windows_read(j, r, PERCENT_SUITE),
                         ["job:path", "result:path"], "read the 100% stacked area's result"),
        "percent_mac": (lambda: mac(PERCENT_SUITE), [], "the 100% stacked area on the Mac"),
        "bare_write": (lambda j, o: windows_write(j, o, BARE_SUITE), ["job_id", "out:path"],
                       "the bare stock, pie and doughnut charts' Windows job"),
        "bare_read": (lambda j, r: windows_read(j, r, BARE_SUITE), ["job:path", "result:path"],
                      "read the bare charts' result"),
        "bare_mac": (lambda: mac(BARE_SUITE), [], "the bare charts on the Mac"),
    })  # fmt: skip
