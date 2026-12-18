"""Whether Excel shows a chart's axis that has no ``delete`` element, and how it shows one again.

    uv run python -m capture.axis_missing write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.axis_missing read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.axis_missing mac                      # <suite>.tsv

``base`` writes a workbook of one sheet, ``One``, with one chart (column, line or scatter), by
openpyxl or XlsxWriter: neither writes ``delete`` in its axes. ``CASES`` vary what the file says
of the program that wrote it: ``AppVersion`` (and the part, ``docProps/app.xml``, left out) and
``Application`` in it, and the workbook's ``fileVersion`` and its ``appName``; or the axes'
``delete`` itself. Excel opens each and saves an ``.xlsx`` copy, after adding back the axes the
case names: on Windows by keys, the chart selected, Chart Design > Add Chart Element > Axes >
Primary Horizontal or Primary Vertical, and pictured; on the Mac through AppleScript (``set has
axis``), where ``get has axis`` then tells each axis, kept in cells ``Z1`` and ``Z2``. Recorded:
the copy's chart part whole, and those cells. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, chart_features, cli, pivot_totals
from capture.pivot_load import _one_line, anonymous

SUITE = "axis_missing"
_ROWS = [(1, 3), (2, 5), (3, 4)]
_BOTH = ("category", "value")
# case: the writer, the chart, what its file says otherwise, the axes added back
CASES: dict[str, tuple[str, str, dict[str, str], tuple[str, ...]]] = {
    **{f"{writer}_{kind}": (writer, kind, {}, ())
       for writer in ("openpyxl", "xlsxwriter") for kind in ("column", "line", "scatter")},
    # the version the file names, the rest as each writes it
    **{f"openpyxl_app_{v.partition('.')[0]}": ("openpyxl", "column", {"version": v}, ())
       for v in ("11.0000", "12.0000", "13.0000", "14.0300", "15.0300", "16.0300")},
    **{f"xlsxwriter_app_{v.partition('.')[0]}": ("xlsxwriter", "column", {"version": v}, ())
       for v in ("3.1", "14.0300", "16.0300")},
    "openpyxl_app_none": ("openpyxl", "column", {"version": ""}, ()),
    "xlsxwriter_app_none": ("xlsxwriter", "column", {"version": ""}, ()),
    "openpyxl_app_excel": ("openpyxl", "column", {"application": "Microsoft Excel"}, ()),
    "xlsxwriter_app_other": ("xlsxwriter", "column", {"application": "Other"}, ()),
    # the program each names: ``Application``, and ``fileVersion``'s ``appName``
    **{f"openpyxl_app_{n}": ("openpyxl", "column", {"application": name}, ())
       for n, name in (("mac", "Microsoft Macintosh Excel"), ("online", "Microsoft Excel Online"),
                       ("lower", "microsoft excel"), ("calc", "LibreOffice/7.4"),
                       ("word", "Microsoft Office Word"), ("empty", ""))},
    "openpyxl_file_4": ("openpyxl", "column", {"file": "4"}, ()),
    "openpyxl_file_calc": ("openpyxl", "column", {"file": "4", "name": "Calc"}, ()),
    "openpyxl_file_upper": ("openpyxl", "column", {"file": "4", "name": "XL"}, ()),
    "openpyxl_file_alone": ("openpyxl", "column", {"version": "", "file": "4"}, ()),
    "xlsxwriter_neither": ("xlsxwriter", "column", {"application": "Other", "file": ""}, ()),
    "xlsxwriter_nothing": ("xlsxwriter", "column", {"version": "", "file": ""}, ()),
    "xlsxwriter_file_calc": ("xlsxwriter", "column", {"application": "Other", "file": "4",
                                                      "name": "Calc"}, ()),
    "xlsxwriter_file_7": ("xlsxwriter", "column", {"file": "7"}, ()),
    "xlsxwriter_file_none": ("xlsxwriter", "column", {"file": ""}, ()),
    # the element there
    "openpyxl_kept": ("openpyxl", "column", {"delete": ' val="0"'}, ()),
    "openpyxl_bare": ("openpyxl", "column", {"delete": ""}, ()),
    "xlsxwriter_deleted": ("xlsxwriter", "column", {"delete": ' val="1"'}, ()),
    # shown again
    "openpyxl_column_category": ("openpyxl", "column", {}, ("category",)),
    "openpyxl_column_value": ("openpyxl", "column", {}, ("value",)),
    "openpyxl_column_both": ("openpyxl", "column", {}, _BOTH),
    "openpyxl_line_both": ("openpyxl", "line", {}, _BOTH),
    "openpyxl_scatter_both": ("openpyxl", "scatter", {}, _BOTH),
    "xlsxwriter_deleted_both": ("xlsxwriter", "column", {"delete": ' val="1"'}, _BOTH),
    "xlsxwriter_app_16_both": ("xlsxwriter", "column", {"version": "16.0300"}, _BOTH),
}  # fmt: skip


def _openpyxl(kind: str) -> bytes:
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, Reference, ScatterChart, Series

    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "One"
    for row in _ROWS:
        sheet.append(row)
    chart = {"column": BarChart, "line": LineChart, "scatter": ScatterChart}[kind]()
    names = Reference(sheet, min_col=1, min_row=1, max_row=3)
    values = Reference(sheet, min_col=2, min_row=1, max_row=3)
    if kind == "scatter":
        chart.series.append(Series(values, names))
    else:
        chart.add_data(values)
        chart.set_categories(names)
    sheet.add_chart(chart, "D2")
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


def _xlsxwriter(kind: str) -> bytes:
    import xlsxwriter

    out = io.BytesIO()
    book = xlsxwriter.Workbook(out, {"in_memory": True})
    sheet = book.add_worksheet("One")
    for k, row in enumerate(_ROWS):
        sheet.write_row(k, 0, row)
    chart = book.add_chart({"type": kind})
    chart.add_series({"categories": "=One!$A$1:$A$3", "values": "=One!$B$1:$B$3"})
    sheet.insert_chart("D2", chart)
    book.close()
    return out.getvalue()


def base(case: str) -> bytes:
    """The case's workbook."""
    return written(*CASES[case][:3])


def written(writer: str, kind: str, says: dict[str, str]) -> bytes:
    """The writer's workbook of a chart of ``kind``, saying otherwise what ``says`` names."""
    data = _openpyxl(kind) if writer == "openpyxl" else _xlsxwriter(kind)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        parts = {i.filename: z.read(i).decode("latin-1") for i in z.infolist()}

    def changed(part: str, pattern: str, new: str) -> None:
        parts[part], n = re.subn(pattern, lambda _: new, parts[part])
        assert n, f"{pattern} not in {part}"

    for what, value in says.items():
        if what == "name":  # fileVersion's
            continue
        if what == "version" and not value:  # the part left out
            del parts["docProps/app.xml"]
            changed("[Content_Types].xml", r'<Override [^>]*"/docProps/app.xml"[^>]*>', "")
            changed("_rels/.rels", r'<Relationship [^>]*docProps/app.xml"[^>]*>', "")
        elif what in ("version", "application"):
            tag = "AppVersion" if what == "version" else "Application"
            changed("docProps/app.xml", rf"<{tag}>[^<]*</{tag}>", f"<{tag}>{value}</{tag}>")
        elif what == "file":
            name = says.get("name", "xl")
            made = (f'<fileVersion appName="{name}" lastEdited="{value}" '
                    f'lowestEdited="{value}"/>')  # fmt: skip
            old = r"<fileVersion [^>]*>" if writer == "xlsxwriter" else r"(?=<workbookPr )"
            changed("xl/workbook.xml", old, made if value else "")
        else:  # an axis' delete, after its scaling
            c = "" if writer == "openpyxl" else "c:"
            end = f"</{c}scaling>"
            changed("xl/charts/chart1.xml", end, f"{end}<{c}delete{value}/>")
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, text.encode("latin-1"))
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """The copy's chart part whole, and what Excel for Mac told of the axes."""
    import xlio

    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        out = [["part", n, _one_line(z.read(n).decode())] for n in sorted(z.namelist())
               if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]  # fmt: skip
    with xlio.open(io.BytesIO(data)) as book:
        told = {c.row: c.value for c in book["One"].cells() if c.column == 26}
    return out + [["shown", _BOTH[row - 1], str(value)] for row, value in sorted(told.items())]


def _steps() -> dict[str, list[dict[str, object]]]:
    wait = {"wait": 1}
    out: dict[str, list[dict[str, object]]] = {}
    for case, (_, _, _, axes) in CASES.items():
        keys: list[object] = [{"picture": case.replace("_", "") + "a"}]
        if axes:
            keys += [{"chord": ["ctrl", "alt", "5"]}, wait]
            for axis in axes:
                keys += [*chart_features._ADD, "X", wait, "H" if axis == "category" else "V", wait]
            keys += [{"picture": case.replace("_", "") + "b"}, {"key": "escape"}]
        out[case] = [{"op": "press_keys", "sheet": "One", "select": "A10", "keys": keys}]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open a chart whose axes have no delete element, add them back, and save"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {case: folder / f"{case}.xlsx" for case in CASES}
    for case, path in paths.items():
        path.write_bytes(base(case))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/axis_missing.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each case's workbook (openpyxl's or XlsxWriter's:",
        "  capture/axis_missing.py), adds back the axes the case names by the Chart Design tab's",
        "  key tips (press_keys), and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/axis_missing.py", method, job, result, _steps(),
                          records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/axis_missing.tsv``."""
    method = (
        "each case's workbook (openpyxl's or XlsxWriter's: capture/axis_missing.py) opened, the "
        "axes the case names added back (set has axis) and each axis asked for (get has axis) "
        "through AppleScript, and an .xlsx copy saved"
    )

    def body(case: str) -> str:
        said = 'set c to chart of chart object 1 of worksheet "One" of wb\n'
        for axis in CASES[case][3]:
            said += (f"set has axis c axis exists true axis type {axis} axis axis group primary "
                     "axis\n")  # fmt: skip
        for row, axis in enumerate(_BOTH, start=1):
            said += (f"set h to get has axis c axis type {axis} axis axis group primary axis\n"
                     f'set value of range "Z{row}" of worksheet "One" of wb to (h as text)\n'
                     )  # fmt: skip
        return said

    return pivot_totals.mac_refreshes(
        SUITE, "capture/axis_missing.py", list(CASES), base, lambda _: None, method, records,
        body=body,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
