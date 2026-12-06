"""Whether Excel fills a row added to a table whose calculated column xlio wrote.

    uv run python -m capture.table_grow mac                      # captures/table_grow.tsv
    uv run python -m capture.table_grow write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.table_grow read JOB_DIR RESULT_DIR  # windows/table_grow.tsv

Each case's base is ``table_calc``'s (a table at B2:E7, ``Total`` empty), written again by
``xlio.patch``: for the calculated cases, each data cell of ``Total`` given the formula in its
own row's form and the column made calculated (``calculated_formulas``), an A1 formula or a
structured one; for ``plain``, unchanged. Excel opens it and a text is typed into B8, the row
below the table, as a person adds a row (Excel's option to include new rows in a table on, its
default); typed and recorded as ``table_calc`` types and records them.
"""

from __future__ import annotations

from pathlib import Path

from capture import cli, table_calc

SUITE = "table_grow"
GENERATOR = "capture/table_grow.py"
ADD_ROW: table_calc.Action = ("type", "B8", "f")
CASES: table_calc.Cases = {
    "plain": ((), [ADD_ROW]),
    "xlio a1": (("xlio a1",), [ADD_ROW]),
    "xlio structured": (("xlio structured",), [ADD_ROW]),
}


def mac() -> Path:
    """The Mac capture: ``tests/captures/table_grow.tsv``."""
    return table_calc.mac(SUITE, CASES, table_calc.records, GENERATOR)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    return table_calc.windows_write(job_id, out, SUITE, CASES)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/table_grow.tsv`` and its job."""
    return table_calc.windows_read(job, result, SUITE, CASES, table_calc.records, GENERATOR)


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
