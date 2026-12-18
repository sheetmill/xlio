"""Whether Excel opens drawings and charts of openpyxl and XlsxWriter that xlio edited.

    uv run python -m capture.other_writers write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.other_writers read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.other_writers mac                      # <suite>.tsv

``book`` writes one workbook with each: sheet ``One`` holds a small table, two pictures (a one-cell
and a two-cell anchor) and two column charts (likewise; XlsxWriter's anchors are all two-cell, moved
and sized with their cells, moved alone, and one picture fixed to the sheet), sheet ``Two`` nothing.
Each case (``CASES``) is one edit of it by xlio: the block copied on its sheet or to the other, or
moved there, a chart added beside them, one removed, and each chart setter. ``none`` is the file
as written. Excel opens each with alerts off, where a file it would repair fails to open, and saves
an ``.xlsx`` copy. Recorded per case: the drawing and chart parts of Excel's copy whole. Nothing
here drives Excel unless told to.
"""

from __future__ import annotations

import io
import re
import struct
import tempfile
import zipfile
import zlib
from collections.abc import Callable
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_totals
from capture.pivot_load import _one_line, anonymous

SUITE = "other_writers"
CHART = "xl/charts/chart1.xml"
_GROUP = "chart/plotArea/barChart"
_SER, _CAT, _VAL = f"{_GROUP}/ser", "chart/plotArea/catAx", "chart/plotArea/valAx"
_ROWS = [("Region", "Sales"), ("East", 3), ("North", 5), ("West", 4)]


def _png() -> bytes:
    def chunk(kind: bytes, body: bytes) -> bytes:
        return (
            struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body))
        )

    head = struct.pack(">IIBBBBB", 40, 40, 8, 2, 0, 0, 0)
    rows = (b"\0" + b"\xc0\x20\x20" * 40) * 40
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", head) + chunk(b"IDAT", zlib.compress(rows))
            + chunk(b"IEND", b""))  # fmt: skip


def _openpyxl() -> bytes:
    import openpyxl
    from openpyxl.chart import BarChart, Reference
    from openpyxl.drawing.image import Image
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor

    class Picture(Image):  # openpyxl's own asks for Pillow to measure it
        def __init__(self) -> None:
            self.format, self.width, self.height, self.anchor = "png", 40, 40, "D3"

        def _data(self) -> bytes:
            return _png()

    def chart() -> Any:
        made = BarChart()
        made.add_data(Reference(one, min_col=2, min_row=1, max_row=4), titles_from_data=True)
        made.set_categories(Reference(one, min_col=1, min_row=2, max_row=4))
        made.width, made.height = 10, 5
        return made

    def box(left: int, top: int, right: int, bottom: int) -> Any:
        return TwoCellAnchor(_from=AnchorMarker(left, 0, top, 0),
                             to=AnchorMarker(right, 0, bottom, 0))  # fmt: skip

    book = openpyxl.Workbook()
    one = book.active
    one.title = "One"
    for row in _ROWS:
        one.append(row)
    book.create_sheet("Two")
    second, over = Picture(), chart()
    second.anchor, over.anchor = box(3, 8, 5, 11), box(7, 20, 12, 30)
    one.add_image(Picture())
    one.add_image(second)
    one.add_chart(chart(), "H3")
    one.add_chart(over)
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


def _xlsxwriter() -> bytes:
    import xlsxwriter

    out = io.BytesIO()
    book = xlsxwriter.Workbook(out, {"in_memory": True})
    one = book.add_worksheet("One")
    book.add_worksheet("Two")
    for k, row in enumerate(_ROWS):
        one.write_row(k, 0, row)
    with tempfile.TemporaryDirectory() as folder:
        image = Path(folder) / "red.png"
        image.write_bytes(_png())
        for how, cell in ((1, "D3"), (2, "D9"), (3, "D15")):
            one.insert_image(cell, str(image), {"object_position": how})
        for how, cell in ((1, "H3"), (2, "H20")):
            chart = book.add_chart({"type": "column"})
            chart.add_series({"name": "=One!$B$1", "categories": "=One!$A$2:$A$4",
                              "values": "=One!$B$2:$B$4"})  # fmt: skip
            one.insert_chart(cell, chart, {"object_position": how})
        book.close()
    return out.getvalue()


def book(writer: str) -> bytes:
    """The workbook as ``writer`` (``openpyxl``, ``xlsxwriter``) writes it."""
    return _openpyxl() if writer == "openpyxl" else _xlsxwriter()


def size(sheet: str, line: int) -> float:
    """Each column's width and row's height, in points: 48 and 15."""
    return 48.0


def _block(name: str, target: str, rows: int, columns: int) -> Callable[[Any], object]:
    def run(package: Any) -> object:
        sheet = package.sheet(target)
        return getattr(sheet, f"{name}_drawings")(
            "One", "A1:T40", rows=rows, columns=columns, column_width=size,
            row_height=lambda _, line: 15.0)  # fmt: skip

    return run


def _chart(change: Callable[[Any], object]) -> Callable[[Any], object]:
    return lambda package: change(package.chart(CHART))


def _added(package: Any) -> None:
    import xlio
    import xlio.edit

    anchor = xlio.Anchor("twoCell", from_=xlio.Marker(1, 0, 42, 0), to=xlio.Marker(6, 0, 55, 0))
    box = xlio.edit.DrawingBox(anchor, 0, 0, 0, 0)
    added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=box)
    for k in xlio._charts.read_chart(package.read(added.part), added.part, 10**6).references:
        package.chart(added.part).set_reference(k.where, k.text.replace("Data!", "One!"))


def _cache(*values: str) -> Any:
    import xlio

    return xlio.NumCache(
        "General", len(values), tuple(xlio.CachePoint(k, v) for k, v in enumerate(values))
    )


def _second(chart: Any) -> None:
    where = chart.add_series(_GROUP)
    chart.set_data(f"{where}/val", "numRef", reference="One!$B$2:$B$4", cache=_cache("3", "5", "4"))
    chart.remove_data(f"{where}/tx")
    chart.remove_data(f"{where}/cat")


# case: the edit of the workbook
CASES: dict[str, Callable[[Any], object]] = {
    "none": lambda _: None,
    "copy_here": _block("copy", "One", 40, 0),
    "copy_across": _block("copy", "Two", 2, 1),
    "move_across": _block("move", "Two", 2, 1),
    "added": _added,
    "removed": lambda package: package.sheet("One").remove_chart(part=CHART),
    "chart_reference": _chart(lambda c: c.set_reference(f"{_SER}/val/numRef/f", "One!$B$2:$B$3")),
    "chart_cache": _chart(lambda c: c.set_cache(f"{_SER}/val", _cache("1", "2"))),
    "chart_data": _chart(lambda c: c.set_data(f"{_SER}/val", "numRef", reference="One!$B$2:$B$3",
                                              cache=_cache("3", "5"))),
    "chart_series": _chart(_second),
    "chart_legend": _chart(lambda c: c.set_legend("b")),
    "chart_title": _chart(lambda c: c.set_title("chart", text="Total & more")),
    "chart_axis_title": _chart(lambda c: c.set_title(_VAL, text="Units")),
    "chart_group": _chart(lambda c: c.set_group(_GROUP, gap_width=80, overlap=10)),
    "chart_stacked": _chart(lambda c: c.set_group(_GROUP, grouping="stacked", overlap=100)),
    "chart_percent": _chart(lambda c: c.set_group(_GROUP, grouping="percentStacked", overlap=100)),
    "chart_varied": _chart(lambda c: c.set_group(_GROUP, vary_colors=True)),
    "chart_bounds": _chart(lambda c: c.set_axis(_VAL, min=1, max=9, major_unit=2, minor_unit=1,
                                                number_format="0.0", major_tick_mark="out")),
    "chart_grid": _chart(lambda c: c.set_axis(_VAL, major_gridlines=False, minor_gridlines=True)),
    "chart_reversed": _chart(lambda c: c.set_axis(_CAT, reversed=True)),
    "chart_hidden": _chart(lambda c: c.set_axis(_CAT, deleted=True)),
    "chart_text_axis": _chart(lambda c: c.set_axis(_CAT, kind="text")),
    "chart_log": _chart(lambda c: c.set_axis(_VAL, log_base=10)),
    "chart_labels": _chart(lambda c: c.set_data_labels(_GROUP, position="outEnd")),
    "chart_color": _chart(lambda c: c.set_series(_SER, color="C00000")),
    "chart_no_names": _chart(lambda c: c.remove_data(f"{_SER}/cat")),
    "chart_line": _chart(lambda c: c.add_group("lineChart", secondary=True)),
}  # fmt: skip
WRITERS = ("openpyxl", "xlsxwriter")
NAMES = [f"{writer}_{case}" for writer in WRITERS for case in CASES]


def base(name: str) -> bytes:
    """The case's workbook, edited by xlio."""
    import xlio.edit

    writer, _, case = name.partition("_")
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(book(writer))) as package:
        CASES[case](package)
        package.save_to(out)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """The drawing and chart parts of Excel's copy, whole."""
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        return [["part", n, _one_line(z.read(n).decode())] for n in sorted(z.namelist())
                if re.fullmatch(r"xl/(?:drawings/drawing|charts/chart)\d+\.xml", n)]  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open a workbook xlio edited, and save an .xlsx copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {name: folder / f"{name}.xlsx" for name in NAMES}
    for name, path in paths.items():
        path.write_bytes(base(name))
    return apply_job.write(job_id, out, purpose, {name: [] for name in NAMES}, paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/other_writers.tsv`` and its job."""
    method = [
        "method: the job beside this file opens, alerts off, each workbook openpyxl or XlsxWriter",
        "  wrote and xlio edited (capture/other_writers.py), and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/other_writers.py", method, job, result,
                          {name: [] for name in NAMES}, records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/other_writers.tsv``."""
    method = (
        "each workbook openpyxl or XlsxWriter wrote and xlio edited (capture/other_writers.py) "
        "opened, alerts off, and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/other_writers.py", NAMES, base, lambda _: None, method, records,
        body=lambda _: "",
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
