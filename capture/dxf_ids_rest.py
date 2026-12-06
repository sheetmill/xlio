"""The id Excel gives the other built-in number formats in a differential format.

    uv run python -m capture.dxf_ids_rest mac                      # captures/dxf_ids_rest.tsv
    uv run python -m capture.dxf_ids_rest write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.dxf_ids_rest read JOB_DIR RESULT_DIR  # windows/dxf_ids_rest.tsv

``dxf_ids``' typed cases for the built-in formats it left: 5 to 8, 13, 15 to 22 and 37 to 48 (a
formula typed into the first data row of ``table_calc``'s empty ``Total`` column, that cell in
the format, written by its id), on both platforms, typed and recorded as ``dxf_ids`` types and
records them.
"""

from __future__ import annotations

from pathlib import Path

from capture import cli, dxf_ids, table_calc

SUITE = "dxf_ids_rest"
GENERATOR = "capture/dxf_ids_rest.py"
FORMATS = [str(n) for n in [5, 6, 7, 8, 13, *range(15, 23), *range(37, 49)]]
CASES: table_calc.Cases = {
    f"column {f}": ((f"E3 {f}",), [("type", "E3", "=C3*D3")]) for f in FORMATS
}


def mac() -> Path:
    """The Mac capture: ``tests/captures/dxf_ids_rest.tsv``."""
    return table_calc.mac(SUITE, CASES, dxf_ids.records, GENERATOR)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    return table_calc.windows_write(job_id, out, SUITE, CASES)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/dxf_ids_rest.tsv`` and its job."""
    return table_calc.windows_read(job, result, SUITE, CASES, dxf_ids.records, GENERATOR)


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
