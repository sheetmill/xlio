"""Whether Excel opens a workbook a chart was added to by ``Sheet.add_chart``, and what it saves.

    uv run python -m capture.chart_add write JOB_ID OUT_DIR TEMPLATES  # the Windows job
    uv run python -m capture.chart_add read JOB_DIR RESULT_DIR         # windows/<suite>.tsv
    uv run python -m capture.chart_add mac TEMPLATES                   # <suite>.tsv
    uv run python -m capture.chart_add pictures OUT                    # the Mac: pictures only

Each case (``CASES``) is a workbook Excel saved with Excel's own chart part
(``tests/files/excel/drawings.xlsx``'s) added to a sheet by xlio: ``drawing``, beside the pictures,
chart and text box of ``drawings.xlsx``'s sheet; ``no_drawing``, on sheet ``One`` of
``book_base.xlsx``, which has no drawing, its reference set to that sheet's cells; and each chart
template (``xlio.chart_template``) with the style and colors parts Excel saved with it on that
sheet, its references moved from ``Data`` to ``One`` (``template_<kind>``), and the same without its
style and colors parts (``bare_<kind>``); and ``chart_sheet``, the chart of ``no_drawing`` on a new
chart sheet (``Package.add_chart_sheet``). The templates are pictured (on Windows by the job, on the
Mac by ``screencapture`` into ``capture/build/chart_add_mac``); ``TEMPLATES`` is the result folder
of capture ``chart_template``'s Windows job, whose saved workbooks hold those parts (not in this
repository). Each is opened with Excel's alerts off, so that a file Excel would repair is refused,
and saved as an ``.xlsx`` copy. Recorded per case as for ``pivot_chart_unlink``: the parts, the
drawings and the chart parts whole. ``pictures`` sets, on the Mac, each chart Excel inserts beside
xlio's template of the kind without style and colors parts, both over capture ``chart_template``'s
data, and pictures the screen for each, Excel's window maximized; it saves nothing. Nothing here
drives Excel unless told to.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from capture import apply_job, chart_template, cli, pivot_chart_unlink, pivot_totals
from capture.excel import refuse_open_workbooks
from capture.probe import CONTAINER
from capture.text_entry import _quoted

SUITE = "chart_add"
EXCEL = Path(__file__).resolve().parent.parent / "tests" / "files" / "excel"
PICTURES = Path(__file__).resolve().parent / "build" / "chart_add_mac"  # the Mac's pictures
CASES = {"drawing": ("drawings.xlsx", "Drawings"), "no_drawing": ("book_base.xlsx", "One")}
# each of the first five chart templates, with its style and colors, on a sheet without a drawing
TEMPLATES = ["barChart_col", "barChart_bar", "lineChart", "pieChart", "scatterChart"]
CASES.update({f"template_{t}": ("book_base.xlsx", "One") for t in TEMPLATES})
# each of the first five chart templates without its style and colors parts
CASES.update({f"bare_{t}": ("book_base.xlsx", "One") for t in TEMPLATES})
# the same chart on a new chart sheet (Package.add_chart_sheet)
CASES["chart_sheet"] = ("book_base.xlsx", "One")
# capture chart_template's Windows result folder, which holds Excel's style and colors parts
RESULT: list[Path] = []


def base(case: str) -> bytes:
    """The case's workbook, the chart added."""
    import xlio
    import xlio.edit
    from xlio._drawing import Anchor, Marker

    with zipfile.ZipFile(EXCEL / "drawings.xlsx") as z:
        chart = z.read("xl/charts/chart1.xml")
    with xlio.open(EXCEL / "drawings.xlsx") as book:
        (reference,) = book["Drawings"].charts[0].references
    file, sheet = CASES[case]
    box = xlio.edit.DrawingBox(
        Anchor("twoCell", from_=Marker(10, 0, 2, 0), to=Marker(17, 0, 17, 0)), 0, 0, 0, 0
    )
    out = io.BytesIO()
    with xlio.edit.open(EXCEL / file) as package:
        if case.startswith(("template_", "bare_")):
            name = case.partition("_")[2]
            kind, _, bar_dir = name.partition("_")
            chart = xlio.chart_template(kind, bar_dir=bar_dir or "col")  # type: ignore[arg-type]
            style = colors = None
            if case.startswith("template_"):  # with the parts Excel saved
                style = chart_template.excel_part(name, "xl/charts/style1.xml", RESULT[0])
                colors = chart_template.excel_part(name, "xl/charts/colors1.xml", RESULT[0])
            added = package.sheet(sheet).add_chart(chart, box=box, style=style, colors=colors)
            for ref in xlio._charts.read_chart(chart, added.part, 10**6).references:
                package.chart(added.part).set_reference(
                    ref.where, ref.text.replace("Data!", "One!")
                )
        else:
            if case == "chart_sheet":
                added = package.add_chart_sheet(chart, name="Chart1")
            else:
                added = package.sheet(sheet).add_chart(chart, box=box)
            if sheet != "Drawings":
                package.chart(added.part).set_reference(reference.where, f"{sheet}!$A$1:$A$4")
        package.save_to(out)
    return out.getvalue()


def _steps() -> dict[str, list[dict[str, object]]]:
    """Nothing but a picture of the sheet, on Windows, for a template with and without its
    style and colors parts."""
    picture = [{"op": "press_keys", "sheet": "One", "select": "A1", "keys": [{"picture": "sheet"}]}]
    return {case: picture if case.startswith(("template_", "bare_")) else [] for case in CASES}


def windows_write(job_id: str, out: Path, templates: Path) -> Path:
    """The Windows job's folder."""
    RESULT[:] = [templates]
    purpose = f"{SUITE}: open a workbook a chart was added to, alerts off, and save an .xlsx copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {}
    for case in CASES:
        paths[case] = folder / f"{case}.xlsx"
        paths[case].write_bytes(base(case))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_add.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each case's workbook (one Excel saved, a chart",
        "  added by xlio: capture/chart_add.py) with alerts off, a file Excel would repair",
        "  refused, and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_add.py", method, job, result, _steps(),
                          pivot_chart_unlink.records, refusals=True)  # fmt: skip


def mac(templates: Path) -> Path:
    """The Mac capture: ``tests/captures/chart_add.tsv``."""
    RESULT[:] = [templates]
    method = (
        "each case's workbook (one Excel saved, a chart added by xlio: capture/chart_add.py) "
        "opened through AppleScript with alerts off, a file Excel would repair refused, and an "
        ".xlsx copy saved"
    )
    PICTURES.mkdir(parents=True, exist_ok=True)

    def body(case: str) -> str:
        """A picture of the screen, the workbook in front, for a template with and without its
        parts; taken outside Excel, whose sandbox writes only in its container."""
        if not case.startswith(("template_", "bare_")):
            return ""
        shot = str(PICTURES / f"{case}.png").replace('"', '\\"')
        return (
            f'activate\nend tell\ndelay 3\ndo shell script "screencapture -x \\"{shot}\\""\n'
            'tell application "Microsoft Excel"\n'
        )

    return pivot_totals.mac_refreshes(SUITE, "capture/chart_add.py", list(CASES), base,
                                      lambda _: None, method, pivot_chart_unlink.records,
                                      body=body)  # fmt: skip


# where xlio's template goes in ``pictures``: K3 to R18, beside the data
_BOX_FROM, _BOX_TO = (10, 2), (17, 17)
_SHOW = (
    'tell application "Microsoft Excel"\nactivate\n'
    "set window state of active window to window state maximized\n"
    'select range "A1" of active sheet\nset scroll row of active window to 1\n'
    "set scroll column of active window to 1\nend tell\ndelay 3"
)


def pictures(out: Path) -> Path:
    """The Mac's drawing of each of the first five chart templates against Excel's: pictures only.

    For each of them (``TEMPLATES``), capture ``chart_template``'s base twice: once with the chart
    Excel for Mac inserts by the menu bar's Insert > Chart (its own style and colors parts with
    it), once with ``xlio.chart_template``'s part added at ``K3:R18`` without style or colors
    parts. Each is opened, Excel's window maximized, ``A1`` selected and scrolled into view (both
    charts lie inside the window), and the screen pictured into ``OUT`` (``excel_<kind>.png``,
    ``xlio_<kind>.png``), taken outside Excel, whose sandbox writes only in its container. Saves
    nothing.
    """
    import xlio
    import xlio.edit
    from xlio._drawing import Anchor, Marker

    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    out = out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    box = xlio.edit.DrawingBox(
        Anchor("twoCell", from_=Marker(_BOX_FROM[0], 0, _BOX_FROM[1], 0),
               to=Marker(_BOX_TO[0], 0, _BOX_TO[1], 0)), 0, 0, 0, 0
    )  # fmt: skip
    for name in TEMPLATES:
        cells, _, item = chart_template.CASES[name]
        kind, _, bar_dir = name.partition("_")
        ours = io.BytesIO()
        with xlio.edit.open(io.BytesIO(chart_template.base())) as package:
            chart = xlio.chart_template(kind, bar_dir=bar_dir or "col")  # type: ignore[arg-type]
            package.sheet("Data").add_chart(chart, box=box)
            package.save_to(ours)
        for who, data in (("excel", chart_template.base()), ("xlio", ours.getvalue())):
            src = CONTAINER / f"xlio_{SUITE}_{who}_{name}.xlsx"
            src.write_bytes(data)
            try:
                chart_template._open(src, cells)
                if who == "excel":
                    chart_template._run(
                        'tell application "System Events" to tell process "Microsoft Excel"\n'
                        f"click menu item {_quoted(item)} of "
                        f"{chart_template._CHART}\nend tell\ndelay 2"
                    )
                    if not chart_template._charts():  # a gallery: its first item
                        chart_template._run(
                            'tell application "System Events" to key code 36\ndelay 2'
                        )
                chart_template._run(_SHOW)
                shot = str(out / f"{who}_{name}.png").replace('"', '\\"')
                chart_template._run(f'do shell script "screencapture -x \\"{shot}\\""')
            finally:
                chart_template._close(src)
                src.unlink(missing_ok=True)
    return out


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path", "templates:path"],
                  "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, ["templates:path"], "run the capture in Excel for Mac"),
        "pictures": (pictures, ["out:path"], "picture Excel's charts beside xlio's, on the Mac"),
    })  # fmt: skip
