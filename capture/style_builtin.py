"""How Excel writes a built-in number format given to a cell: by its id, with no format record.

    uv run python -m capture.style_builtin write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.style_builtin read JOB_DIR RESULT_DIR  # .../windows/style_builtin.tsv

Each case opens a copy of ``tests/files/excel/style_base.xlsx`` (the base ``capture/style_apply.py``
had Excel save; not saved again here) in Excel for Windows, sets B2's number format through the
job format's ``format`` to the code Excel for en-US shows for one of its built-in formats
(:data:`CODES`: the dates and times, 14 to 22 and 45 to 47, the currency, number and accounting
formats 5 to 8 and 37 to 44; and ECMA-376's ``mmss.0`` for 47)
and saves an ``.xlsx`` copy, recording
what ``style_apply`` records: every record of ``styles.xml`` and the cells' ``s``.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli
from capture.style_apply import BASE, records

SUITE = "style_builtin"
CODES = {
    14: "m/d/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yyyy h:mm", 45: "mm:ss",
    46: "[h]:mm:ss", 47: "mm:ss.0",
    5: '"$"#,##0_);\\("$"#,##0\\)', 6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
    7: '"$"#,##0.00_);\\("$"#,##0.00\\)', 8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
    37: "#,##0_);(#,##0)", 38: "#,##0_);[Red](#,##0)", 39: "#,##0.00_);(#,##0.00)",
    40: "#,##0.00_);[Red](#,##0.00)",
    41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
}  # fmt: skip
"""Excel's built-in date and time formats, and its currency, number and accounting formats that
depend on the locale, as Excel for en-US shows them, by id (ECMA-376 Part 1, 18.8.30)."""

CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    **{f"id {k}": [{"op": "format", "range": "B2", "number_format": code}]
       for k, code in CODES.items()},
    "code mmss.0": [{"op": "format", "range": "B2", "number_format": "mmss.0"}],
}  # fmt: skip
"""One case per id, and the code ECMA-376's table gives for 47 (``mmss.0``)."""


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("style_builtin: open a workbook Excel saved, give a cell a built-in date or time "
               "number format and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/style_builtin.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/style_base.xlsx",
              "  per case through the object model, sets B2's number format (format) and saves",
              "  an .xlsx copy, read as capture/style_apply.py reads its saves"]  # fmt: skip
    return apply_job.read(SUITE, "capture/style_builtin.py", method, job, result, CASES, records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
