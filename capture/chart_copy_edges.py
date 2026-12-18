"""Which charts go with a block of cells Excel copies or cuts, and what it writes of them.

    uv run python -m capture.chart_copy_edges write JOB_ID OUT_DIR TEMPLATES  # the Windows job
    uv run python -m capture.chart_copy_edges read JOB_DIR RESULT_DIR         # windows/<suite>.tsv
    uv run python -m capture.chart_copy_edges mac TEMPLATES                   # <suite>.tsv

Each case (``CASES``) is ``tests/files/excel/book_base.xlsx`` with a column chart
(``xlio.chart_template``) added to sheet ``One``: over ``D3:J16``, its bottom right corner exactly
at the corner of ``J16``, one EMU past it (``beyond``) or inside it (``inside``), moved and sized
with its cells unless the case says otherwise, or anchored to one cell or to the sheet alone; with
the style and colors parts Excel saves with such a chart in the ``styled`` cases, from
``TEMPLATES``, the result folder of capture ``chart_template``'s Windows job (not in this
repository). ``named`` has a chart of the same name on sheet ``Two`` too. A block is then copied
or cut, through the object model, to the same sheet or to ``Two``, and an ``.xlsx`` copy saved.
Recorded per case as for ``pivot_chart_unlink``: the parts, the drawings and the chart parts
whole. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
from pathlib import Path

from capture import apply_job, chart_template, cli, pivot_chart_unlink, pivot_totals

SUITE = "chart_copy_edges"
BOOK = (Path(__file__).resolve().parent.parent / "tests" / "files" / "excel"
        / "book_base.xlsx")  # fmt: skip
_ALL, _THERE, _ACROSS = "One!D3:J16", "One!P30", "Two!P30"
_SIZE = (4_000_000, 2_500_000)  # within D3:J16, in EMU
# case: the chart's anchor, what is done (copy or cut), the block and where it goes
CASES: dict[str, tuple[str, str, str, str]] = {
    "exact": ("exact", "copy", _ALL, _THERE),
    "beyond": ("beyond", "copy", _ALL, _THERE),
    "inside": ("inside", "copy", _ALL, _THERE),
    "short_column": ("exact", "copy", "One!D3:I16", _THERE),
    "short_row": ("exact", "copy", "One!D3:J15", _THERE),
    "late_column": ("exact", "copy", "One!E3:J16", _THERE),
    "move_only": ("move_only", "copy", _ALL, _THERE),
    "fixed": ("fixed", "copy", _ALL, _THERE),
    "one_cell": ("one_cell", "copy", _ALL, _THERE),
    "one_cell_across": ("one_cell", "copy", _ALL, _ACROSS),
    "absolute": ("absolute", "copy", "One!A1:Z60", "One!AB80"),
    "styled": ("exact", "copy", _ALL, _THERE),
    "styled_across": ("exact", "copy", _ALL, _ACROSS),
    "styled_cut_across": ("exact", "cut", _ALL, _ACROSS),
    "named_across": ("exact", "copy", _ALL, _ACROSS),
    "named_cut_across": ("exact", "cut", _ALL, _ACROSS),
    "cut_short": ("exact", "cut", "One!D3:I16", _ACROSS),
    # how much of the chart (seven columns, fourteen rows) a block must hold
    **{
        f"part_{block.replace(':', '_')}": ("exact", "copy", f"One!{block}", _THERE)
        for block in (
            "D3:H16",
            "D3:G16",
            "D3:F16",
            "D3:J10",
            "D3:J9",
            "D3:J8",
            "F3:J16",
            "G3:J16",
            "H3:J16",
            "D9:J16",
            "D10:J16",
            "D11:J16",
            "E4:I15",
            "F6:H12",
            "G9:G9",
            "D3:H12",
            "D3:G9",
        )
    },
}
RESULT: list[Path] = []


def base(case: str) -> bytes:
    """The case's workbook, the chart added."""
    import xlio
    import xlio.edit
    from xlio._drawing import Anchor, Marker

    start, name = Marker(3, 0, 2, 0), "barChart_col"
    anchors = {
        "exact": Anchor("twoCell", from_=start, to=Marker(10, 0, 16, 0)),
        "beyond": Anchor("twoCell", from_=start, to=Marker(10, 1, 16, 1)),
        "inside": Anchor("twoCell", from_=start, to=Marker(9, 300_000, 15, 100_000)),
        "move_only": Anchor("twoCell", from_=start, to=Marker(10, 0, 16, 0), edit_as="oneCell"),
        "fixed": Anchor("twoCell", from_=start, to=Marker(10, 0, 16, 0), edit_as="absolute"),
        "one_cell": Anchor("oneCell", from_=start, ext=_SIZE),
        "absolute": Anchor("absolute", pos=(2_000_000, 400_000), ext=_SIZE),
    }
    box = xlio.edit.DrawingBox(anchors[CASES[case][0]], 0, 0, 0, 0)
    chart = xlio.chart_template("barChart")
    style = colors = None
    if case.startswith("styled"):
        style = chart_template.excel_part(name, "xl/charts/style1.xml", RESULT[0])
        colors = chart_template.excel_part(name, "xl/charts/colors1.xml", RESULT[0])
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        for sheet in ("One", "Two") if case.startswith("named") else ("One",):
            added = package.sheet(sheet).add_chart(chart, box=box, style=style, colors=colors)
            for ref in xlio._charts.read_chart(chart, added.part, 10**6).references:
                moved = ref.text.replace("Data!", f"{sheet}!")
                package.chart(added.part).set_reference(ref.where, moved)
        package.save_to(out)
    return out.getvalue()


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": f"{act}_range", "range": block, "destination": to}]
            for case, (_, act, block, to) in CASES.items()}  # fmt: skip


def windows_write(job_id: str, out: Path, templates: Path) -> Path:
    """The Windows job's folder."""
    RESULT[:] = [templates]
    purpose = f"{SUITE}: copy or cut a block of cells under a chart, and save an .xlsx copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {}
    for case in CASES:
        paths[case] = folder / f"{case}.xlsx"
        paths[case].write_bytes(base(case))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_copy_edges.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each case's workbook (one Excel saved, a chart",
        "  added by xlio: capture/chart_copy_edges.py), copies or cuts a block of its cells",
        "  through the object model (Range.Copy and Range.Cut with a destination), and saves an",
        "  .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_copy_edges.py", method, job, result, _steps(),
                          pivot_chart_unlink.records, refusals=True)  # fmt: skip


def mac(templates: Path) -> Path:
    """The Mac capture: ``tests/captures/chart_copy_edges.tsv``."""
    RESULT[:] = [templates]
    method = (
        "each case's workbook (one Excel saved, a chart added by xlio: "
        "capture/chart_copy_edges.py) opened, a block of its cells copied (copy range, with a "
        "destination) or cut (cut range, then paste worksheet) through AppleScript, and an .xlsx "
        "copy saved"
    )

    def body(case: str) -> str:
        _, act, block, to = CASES[case]
        (a, b), (c, d) = block.split("!"), to.split("!")
        source = f'(range "{b}" of worksheet "{a}" of wb)'
        target = f'(range "{d}" of worksheet "{c}" of wb)'
        if act == "copy":
            return f"copy range {source} destination {target}\n"
        return f'cut range {source}\npaste worksheet (worksheet "{c}" of wb) destination {target}\n'

    return pivot_totals.mac_refreshes(SUITE, "capture/chart_copy_edges.py", list(CASES), base,
                                      lambda _: None, method, pivot_chart_unlink.records,
                                      body=body)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path", "templates:path"],
                  "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, ["templates:path"], "run the capture in Excel for Mac"),
    })  # fmt: skip
