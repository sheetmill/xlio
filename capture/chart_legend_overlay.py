"""When Excel shows a chart's legend over the plot area: by its entries, varied colors and program.

    uv run python -m capture.chart_legend_overlay write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_legend_overlay read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_legend_overlay mac                      # <suite>.tsv

``chart_left_out``'s charts, written by hand, with ``varyColors`` 0 or 1 and the legend's
``overlay`` left out, 0 or 1 (``_none``, ``_0``, ``_1``): a column chart of one series and of two, a
line and a pie of one, and a scatter of one with a trendline. Each is put in the same two
workbooks, one that says Excel 2007 saved it and one that does not (``2007_`` and ``other_``), and
opened, asked, saved and recorded as ``chart_left_out``'s are. Nothing here drives Excel unless
told to.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, chart_left_out, cli, pivot_totals
from capture.chart_left_out import _TREND, _bars, _chart, _lines, _points, _ser

SUITE = "chart_legend_overlay"


def _of(kind: str, varied: int, overlay: str) -> str:
    vary = f'<c:varyColors val="{varied}"/>'
    said = "" if overlay == "none" else f'<c:overlay val="{overlay}"/>'
    legend = f"<c:legend>{said}</c:legend>"
    if kind == "trend":
        points = _points(_ser(0, _TREND, scatter=True))
        points = points.replace('val="lineMarker"/>', f'val="lineMarker"/>{vary}')
        return _chart(points, first="valAx", legend=legend)
    groups = {
        "one": _bars(vary, count=1),
        "two": _bars(vary),
        "line": _lines(_ser(0), inner=vary),
        "pie": f"<c:pieChart>{vary}{_ser(0)}</c:pieChart>",
    }
    return _chart(groups[kind], legend=legend)


CHARTS = {
    f"{kind}_{'varied' if varied else 'plain'}_{overlay}": _of(kind, varied, overlay)
    for kind, overlays in (("one", ("none", "0", "1")), ("two", ("1",)), ("line", ("none", "1")),
                           ("pie", ("none", "1")), ("trend", ("none", "1")))
    for varied in (0, 1) for overlay in overlays
}  # fmt: skip
CASES = {f"{said}_{name}": (said, name) for name in CHARTS for said in chart_left_out.WRITERS}


def base(case: str) -> bytes:
    """The case's workbook."""
    said, name = CASES[case]
    return chart_left_out.book(said, CHARTS[name])


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open a chart with a legend over its plot area, and save an .xlsx copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {case: folder / f"{case}.xlsx" for case in CASES}
    for case, path in paths.items():
        path.write_bytes(base(case))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_legend_overlay.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each case's workbook (a chart part with a legend,",
        "  in a workbook of openpyxl's or XlsxWriter's: capture/chart_legend_overlay.py) and saves",
        "  an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_legend_overlay.py", method, job, result, _steps(),
                          chart_left_out.records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_legend_overlay.tsv``."""
    method = (
        "each case's workbook (a chart part with a legend, in a workbook of openpyxl's or "
        "XlsxWriter's: capture/chart_legend_overlay.py) opened, the chart asked for each setting "
        "through AppleScript's object model, and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/chart_legend_overlay.py", list(CASES), base, lambda _: None, method,
        chart_left_out.records, body=lambda _: chart_left_out.asking(),
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
