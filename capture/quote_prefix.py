"""How Excel writes the quote prefix of a text entered with a leading apostrophe.

    uv run python -m capture.quote_prefix write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.quote_prefix read JOB_DIR RESULT_DIR  # .../windows/quote_prefix.tsv

Each case opens a copy of ``tests/files/excel/style_base.xlsx`` (the base ``capture/style_apply.py``
had Excel save; not saved again here) in Excel for Windows, assigns texts with a leading
apostrophe through the job format's ``set_text`` (version 1, as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md)
and saves an ``.xlsx`` copy, recording what
``style_apply`` records: every record of ``styles.xml`` and the cells' ``s``.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli
from capture.style_apply import BASE, records

SUITE = "quote_prefix"


def _text(cell: str, text: str) -> dict[str, object]:
    return {"op": "set_text", "range": cell, "text": [[text]]}


CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    "formula text": [_text("B2", "'=A1")],
    "number text": [_text("B2", "'123")],
    "plain text": [_text("B2", "'abc")],
    "on a format": [_text("A3", "'=A1")],
    "two cells": [_text("B2", "'=A1"), _text("B3", "'=A1")],
    "text over it": [_text("B2", "'=A1"), _text("B2", "abc")],
}
"""The cases: a formula's, a number's and a plain text after an apostrophe, on B2 (no format) and
on A3 (a fill); on two cells; and a text without an apostrophe assigned over one."""


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("quote_prefix: open a workbook Excel saved, assign texts with a leading "
               "apostrophe to cells and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/quote_prefix.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/style_base.xlsx",
              "  per case through the object model, assigns texts to cells (set_text) and saves",
              "  an .xlsx copy, read as capture/style_apply.py reads its saves"]  # fmt: skip
    return apply_job.read(SUITE, "capture/quote_prefix.py", method, job, result, CASES, records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
