"""How Excel for Windows writes a defined name's comment.

    uv run python -m capture.name_comment write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.name_comment read JOB_DIR RESULT_DIR  # .../windows/name_comment.tsv

Each case opens a copy of ``tests/files/excel/book_base.xlsx`` (``capture/book_apply.py``) and
defines names with comments through the job format's ``defined_name`` with ``comment`` (version 1,
as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
``Names.Add``, then ``Name.Comment``), then saves (:data:`WINDOWS_CASES`): a name for the
workbook and one for a sheet, a comment holding quotes, an ampersand, angle brackets and a line
break, a comment given to a name the workbook holds, and that name defined again without one.
Recorded: what ``capture/book_apply.py`` records. Excel's AppleScript has no comment for a name:
there is no Mac twin.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli
from capture.book_apply import BASE, records

SUITE = "name_comment"


def _name(name: str, refers: str, comment: str | None = None, sheet: str | None = None):
    step: dict[str, object] = {"op": "defined_name", "name": name, "refers_to": refers}
    if comment is not None:
        step["comment"] = comment
    if sheet is not None:
        step["sheet"] = sheet
    return step


WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    "book": [_name("Total", "=Two!$A$1:$A$3", "Sum of two")],
    "sheet": [_name("Here", "=One!$B$2", "here", "One")],
    "escaped": [_name("Odd", "=One!$A$1", 'He said "hi" & <ok>\nnext line')],
    "existing": [_name("Rate", "=One!$B$1", "the rate")],
    "again without": [_name("Rate", "=One!$B$1", "the rate"), _name("Rate", "=One!$B$2")],
}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("name_comment: open a workbook, define names with comments and save an .xlsx "
               "copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/name_comment.tsv`` and its job."""
    import zipfile

    with zipfile.ZipFile(BASE) as z:
        base = set(z.namelist())
    method = ["method: the job beside this file opens a copy of tests/files/excel/book_base.xlsx",
              "  per case, defines names with comments and saves an .xlsx copy, read as",
              "  capture/book_apply.py reads its saves"]  # fmt: skip
    return apply_job.read(SUITE, "capture/name_comment.py", method, job, result, WINDOWS_CASES,
                          lambda data: records(data, base))  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
