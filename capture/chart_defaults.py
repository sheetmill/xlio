"""What Excel takes a chart's setting for where the file leaves its element out.

    uv run python -m capture.chart_defaults write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_defaults read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_defaults mac                      # <suite>_mac.tsv

Two workbooks (``tests/files/drawings/``), as a script using the library writes them: openpyxl
3.1.5's (``chart_openpyxl_base.xlsx``) and XlsxWriter 3.3.5's (``chart_xlsxwriter_base.xlsx``). Both
hold the same cells and charts: on sheet ``Data`` seven regions over three quarters and a table of
sizes, with a column, a bar, a line, a pie and a scatter chart, and a line on a secondary axis over
columns, each with two series (the pie one), a title and axis titles; on sheet ``Other`` a column
chart of ``Data``. The ``delete`` of openpyxl's axes is taken out, as openpyxl writes them unless
asked, so that both leave the same elements out. Excel takes them otherwise in the two, by what the
workbook says wrote it: ``cases`` are XlsxWriter's file with every pair of a ``fileVersion``
(``EDITED``, by its ``lastEdited``) and a ``docProps/app.xml`` (``APPS``, by ``Application`` and
``AppVersion``; or no such part), and each file as written (``as_written``), with the other's chart
parts (``other_charts``), and with its pie chart, of one series, without a title (``untitled``).
Excel opens each, repairs refused, and saves it. Recorded of each chart (``rows``): ``delete`` by
axis, whether it has a title, and each other setting the files leave out. Nothing here drives Excel
unless told to.
"""

from __future__ import annotations

import io
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from capture import cli, drawing_books

SUITE = "chart_defaults"
COLUMNS = "chart\tgroups\tdelete by axis\ttitle\tother settings"
WRITERS = ("openpyxl", "xlsxwriter")
EXCEL, OTHER = "Microsoft Excel", "Other"
# what the workbook part says last edited it, and its build; none
EDITED = {"none": None, "4": 4505, "5": 9303, "7": 28526}
# the part's Application and AppVersion; none
APPS: dict[str, tuple[str, str] | None] = {
    "none": None, "excel_12": (EXCEL, "12.0000"), "excel_3": (EXCEL, "3.1"),
    "excel_14": (EXCEL, "14.0300"), "excel_16": (EXCEL, "16.0300"), "excel": (EXCEL, ""),
    "other_12": (OTHER, "12.0000"), "other_16": (OTHER, "16.0300"),
}  # fmt: skip
FLAGS = ("autoTitleDeleted", "varyColors", "smooth", "roundedCorners", "overlay",
         "noMultiLvlLbl", "invertIfNegative")  # fmt: skip
_APP, _BOOK, _PIE = "docProps/app.xml", "xl/workbook.xml", "xl/charts/chart4.xml"
_FILE_VERSION = '<fileVersion appName="xl" lastEdited="%d" lowestEdited="%d" rupBuild="%d"/>'
Parts = dict[str, bytes]


def _of(writer: str) -> Parts:
    with zipfile.ZipFile(drawing_books.FILES / f"chart_{writer}_base.xlsx") as z:
        parts = {n: z.read(n) for n in z.namelist()}
    if writer == "openpyxl":
        for name, data in parts.items():
            if name.startswith("xl/charts/chart"):
                parts[name] = data.replace(b'<delete val="0" />', b"")
    return parts


def _app(parts: Parts, application: str, version: str) -> Parts:
    """The parts with what ``docProps/app.xml`` says wrote the file (``version`` empty: none)."""
    app = parts[_APP]
    for tag, value in (("Application", application), ("AppVersion", version)):
        new = f"<{tag}>{value}</{tag}>".encode() if value else b""
        app, count = re.subn(rf"<{tag}>[^<]*</{tag}>".encode(), new, app)
        assert count == 1, tag
    return {**parts, _APP: app}


def _without_app(parts: Parts) -> Parts:
    out = {n: d for n, d in parts.items() if n != _APP}
    for name, pattern in (
        ("[Content_Types].xml", rb'<Override [^>]*PartName="/docProps/app\.xml"[^>]*>'),
        ("_rels/.rels", rb'<Relationship [^>]*Target="/?docProps/app\.xml"[^>]*>'),
    ):
        out[name], count = re.subn(pattern, b"", out[name])
        assert count == 1, name
    return out


def _edited(parts: Parts, last: int | None, build: int = 0) -> Parts:
    """The parts with the ``fileVersion`` the workbook part holds (``None``: without one)."""
    book = re.sub(rb"<fileVersion [^>]*>", b"", parts[_BOOK])
    if last is not None:
        tag = (_FILE_VERSION % (last, last, build)).encode()
        book, count = re.subn(rb"(<workbook [^>]*>)", rb"\g<1>" + tag, book)
        assert count == 1
    return {**parts, _BOOK: book}


def _untitled(parts: Parts) -> Parts:
    pie, count = re.subn(rb"<(c:)?title>.*?</(c:)?title>", b"", parts[_PIE], count=1, flags=re.S)
    assert count == 1
    return {**parts, _PIE: pie}


def cases() -> dict[str, Parts]:
    held = {writer: _of(writer) for writer in WRITERS}
    out: dict[str, Parts] = {}
    for writer, parts in held.items():
        (other,) = (p for w, p in held.items() if w != writer)
        charts = {n: d for n, d in other.items() if n.startswith("xl/charts/chart")}
        out[f"{writer}-as_written"] = parts
        out[f"{writer}-other_charts"] = {**parts, **charts}
        out[f"{writer}-untitled"] = _untitled(parts)
    for edited, build in EDITED.items():
        for app, says in APPS.items():
            made = _edited(held["xlsxwriter"], None if build is None else int(edited), build or 0)
            out[f"edited_{edited}-app_{app}"] = (
                _without_app(made) if says is None else _app(made, *says)
            )
    return out


def book(parts: Parts) -> bytes:
    """A case's workbook."""
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for part, data in parts.items():
            z.writestr(zipfile.ZipInfo(part, (1980, 1, 1, 0, 0, 0)), data)
    return out.getvalue()


def _values(name: str, text: str) -> str:
    return ",".join(sorted(set(re.findall(rf'<c:{name} val="(\d)"', text))))


def rows(case: str, path: Path) -> list[str]:
    """A row for each chart of a workbook: its part, ``delete`` by axis, and the settings."""
    out = []
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]
        for name in sorted(names):
            text = z.read(name).decode()
            kinds = re.findall(r"<c:(\w+Chart)>", text)
            axes = re.findall(r"<c:((?:cat|val|date)Ax)>(.*?)</c:\1>", text, re.S)
            deleted = [f"{k}={_values('delete', t)}" for k, t in axes]
            chart = text[text.index("<c:chart>") : text.index("<c:plotArea>")]
            flags = [f"{f}={_values(f, text)}" for f in FLAGS]
            title = "title" if "<c:title>" in chart else "no title"
            out.append("\t".join([
                name.rpartition("/")[2], "+".join(kinds), " ".join(deleted), title,
                " ".join(f for f in flags if not f.endswith("=")),
            ]))  # fmt: skip
    return out


def workbooks() -> list[Any]:
    """The Windows job's workbooks."""
    steps: dict[str, list[dict[str, Any]]] = {case: [] for case in sorted(cases())}
    return drawing_books.workbooks(steps, lambda case: f"{case}.xlsx", repair=False)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: settings a file leaves out, as Excel reads them"
    with tempfile.TemporaryDirectory() as folder:
        files = []
        for case, parts in cases().items():
            files.append(Path(folder) / f"{case}.xlsx")
            files[-1].write_bytes(book(parts))
        return drawing_books.write(job_id, out, purpose, workbooks(), files)


def windows_read(job: Path, result: Path) -> Path:
    """The Windows job's result, recorded."""
    return drawing_books.read(SUITE, COLUMNS, list(cases()), rows, job, result)


def mac() -> Path:
    """The Mac capture."""
    held = cases()
    return drawing_books.mac(
        SUITE, COLUMNS, list(held), lambda case: book(held[case]), lambda _: None, rows,
        "each workbook of capture/chart_defaults.py opened and saved through AppleScript",
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
