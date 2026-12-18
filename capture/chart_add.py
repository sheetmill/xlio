"""Whether Excel opens a workbook a chart was added to by ``Sheet.add_chart``, and what it saves.

    uv run python -m capture.chart_add write JOB_ID OUT_DIR TEMPLATES  # the Windows job
    uv run python -m capture.chart_add read JOB_DIR RESULT_DIR         # windows/<suite>.tsv
    uv run python -m capture.chart_add mac TEMPLATES                   # <suite>.tsv

Each case (``CASES``) is a workbook Excel saved with Excel's own chart part
(``tests/files/excel/drawings.xlsx``'s) added to a sheet by xlio: ``drawing``, beside the
pictures, chart and text box of ``drawings.xlsx``'s sheet; ``no_drawing``, on sheet ``One`` of
``book_base.xlsx``, which has no drawing, its reference set to that sheet's cells; and each chart
template (``xlio.chart_template``) with the style and colors parts Excel saved with it on that
sheet, its references moved from ``Data`` to ``One`` (``template_<kind>``), and the same without
its style and colors parts (``bare_<kind>``), each of these pictured (on Windows by the job, on the
Mac by ``screencapture`` into ``capture/build/chart_add_mac``); ``TEMPLATES`` is the result folder
of capture ``chart_template``'s Windows job, whose saved workbooks hold those parts (not in this
repository). Each is opened
with Excel's alerts off, so that a file Excel would repair is refused, and saved as an ``.xlsx``
copy. Recorded per case as for ``pivot_chart_unlink``: the parts, the drawings and the chart parts
whole. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from capture import apply_job, chart_template, cli, pivot_chart_unlink, pivot_totals

SUITE = "chart_add"
EXCEL = Path(__file__).resolve().parent.parent / "tests" / "files" / "excel"
PICTURES = Path(__file__).resolve().parent / "build" / "chart_add_mac"  # the Mac's pictures
CASES = {"drawing": ("drawings.xlsx", "Drawings"), "no_drawing": ("book_base.xlsx", "One")}
# each chart template, with its style and colors, on a sheet without a drawing
TEMPLATES = ["barChart_col", "barChart_bar", "lineChart", "pieChart", "scatterChart"]
CASES.update({f"template_{t}": ("book_base.xlsx", "One") for t in TEMPLATES})
# each chart template without its style and colors parts
CASES.update({f"bare_{t}": ("book_base.xlsx", "One") for t in TEMPLATES})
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


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path", "templates:path"],
                  "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, ["templates:path"], "run the capture in Excel for Mac"),
    })  # fmt: skip
