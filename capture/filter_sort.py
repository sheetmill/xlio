"""What Excel writes for a sheet's AutoFilter with criteria, and for a sort of a range.

    uv run python -m capture.filter_sort write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.filter_sort read JOB_DIR RESULT_DIR  # windows/filter_sort.tsv
    uv run python -m capture.filter_sort mac                      # filter_sort.tsv

Each case's base (XlsxWriter's, sheet ``Data``, the list A1:C7: ``Name``, ``Qty``, ``Grade``)
takes a filter or a sort through the object model: on Windows the job format's ``autofilter``
(``Range.AutoFilter`` with a field, an operator and criteria) and ``sort`` (``Worksheet.Sort``),
operations of the format's version after the one ``capture/apply_job.py`` cites; on the Mac
AppleScript's ``autofilter range`` and ``sort``. Cases (:data:`CASES`): the filter's drop-downs
alone; a comparison; two comparisons joined by or; values; the top two items; above average; two
columns filtered; a sort by one column descending; a sort of the filtered list. Recorded per case:
the sheet's ``autoFilter`` and ``sortState`` whole, the workbook's ``_xlnm._FilterDatabase``, and
the rows hidden.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "filter_sort"
LIST = "Data!A1:C7"
ROWS = [["Name", "Qty", "Grade"], ["b", 5, "Low"], ["a", 12, "High"], ["c", 1, "Medium"],
        ["d", 8, "Low"], ["e", 3, "High"], ["f", 20, "Medium"]]  # fmt: skip


def _filter(**args: object) -> dict[str, object]:
    return {"op": "autofilter", "range": LIST, **args}


def _sort(**args: object) -> dict[str, object]:
    return {"op": "sort", "range": LIST, "header": "yes", **args}


_DESC = {"keys": [{"key": "B2", "order": "descending"}]}
# case -> (Windows steps, Mac AppleScript statements on the list ``r``)
CASES: dict[str, tuple[list[dict[str, object]], list[str]]] = {
    "on": ([_filter()], ["autofilter range r"]),
    "greater": ([_filter(field=2, operator="and", criteria1=">5")],
                ['autofilter range r field 2 criteria1 ">5"']),
    "or": ([_filter(field=2, operator="or", criteria1="<3", criteria2=">10")],
           ['autofilter range r field 2 criteria1 "<3" operator autofilter or criteria2 ">10"']),
    "values": ([_filter(field=3, operator="values", values=["Low", "High"])],
               ['autofilter range r field 3 criteria1 {"Low", "High"} operator filter values']),
    "top two": ([_filter(field=2, operator="top10_items", criteria1=2)],
                ['autofilter range r field 2 criteria1 "2" operator top10 items']),
    "above average": ([_filter(field=2, operator="dynamic", dynamic="above_average")],
                      ["autofilter range r field 2 criteria1 filter above average operator "
                       "filter dynamic"]),
    "two columns": ([_filter(field=2, operator="and", criteria1=">2"),
                     _filter(field=3, operator="values", values=["Low"])],
                    ['autofilter range r field 2 criteria1 ">2"',
                     'autofilter range r field 3 criteria1 {"Low"} operator filter values']),
    "sorted": ([_sort(**_DESC)],
               ['sort r key1 (range "B2" of active sheet) order1 sort descending header '
                "header yes"]),
    "filtered sorted": ([_filter(field=2, operator="and", criteria1=">2"), _sort(**_DESC)],
                        ['autofilter range r field 2 criteria1 ">2"',
                         'sort r key1 (range "B2" of active sheet) order1 sort descending '
                         "header header yes"]),
}  # fmt: skip


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r, row in enumerate(ROWS):
        ws.write_row(r, 0, row)
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "filter_sort_base.xlsx"
    _book(path)
    return dict.fromkeys(CASES, path)


def records(data: bytes) -> list[list[str]]:
    """``autoFilter``, ``sortState``, the filter's name, the hidden rows."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        book = z.read("xl/workbook.xml").decode()
    out = []
    for name in ("autoFilter", "sortState"):
        found = [m[0] for m in re.finditer(rf"<{name}\b[^>]*/>|<{name}\b.*?</{name}>", sheet, re.S)]
        out.append(["sheet", name, " | ".join(_one_line(x) for x in found) or "absent"])
    m = re.search(r"<definedName\b[^>]*_xlnm\._FilterDatabase[^>]*>.*?</definedName>", book)
    out.append(["book", "_FilterDatabase", m[0] if m else "absent"])
    hidden = re.findall(r'<row r="(\d+)"[^>]*\bhidden="1"', sheet)
    out.append(["rows", "hidden", " ".join(hidden) or "none"])
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: steps for case, (steps, _) in CASES.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: open a workbook, filter or sort a list through the object model, and "
               "save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/filter_sort.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base (built by",
              "  capture/filter_sort.py), filters or sorts the list (autofilter, sort) and saves",
              "  an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/filter_sort.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/filter_sort.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "filter_sort_bases")
    lines = []
    for k, (case, (_, statements)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_filter_in{k}.xlsx", CONTAINER / f"xlio_filter_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        try:
            body = "\n".join(statements)
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\nset r to range "A1:C7" of worksheet "Data" '
                f"of active workbook\n{body}\nend tell",
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format",
            ]
            why = ""
            for script in scripts:
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/filter_sort.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/filter_sort.py, "
        "the list filtered or sorted through AppleScript (autofilter range, sort), and an .xlsx "
        "copy saved",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
