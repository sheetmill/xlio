"""The id Excel gives a number format in a differential format (``dxf``), by two routes.

    uv run python -m capture.dxf_ids mac                      # captures/dxf_ids.tsv
    uv run python -m capture.dxf_ids write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.dxf_ids read JOB_DIR RESULT_DIR  # windows/dxf_ids.tsv

``table_dxf`` found Excel writing a calculated column's data format with ``numFmtId="13"`` for
``0%``, whose built-in id is 9. Here, for built-in formats 1 to 4, 9 to 12, 14 and 49 and a
custom one (``0.000``): typed (``column <code>``), a formula typed into the first data row of
``table_calc``'s empty ``Total`` column, that cell in the format, as ``table_dxf`` types them,
on both platforms; ``column all``, the five data rows of ``Total`` in the first five formats,
typed into the first. Through the object model (``cf <code>``, Windows
only), a conditional format on G3 (cell value greater than 0) whose format is the number format
alone, by the job format's ``add_conditional_format``, version 1 as listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md;
``cf all``, one rule per format, on G3 to G13 in order. Recorded as ``table_dxf`` records them,
with the sheet's ``conditionalFormatting``.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, table_calc, table_dxf
from capture.clear_ops import _one_line

SUITE = "dxf_ids"
GENERATOR = "capture/dxf_ids.py"
# built-in ids (written by id) and a custom code
FORMATS = ["1", "2", "3", "4", "9", "10", "11", "12", "14", "49", "0.000"]
COLUMN: table_calc.Cases = {
    f"column {f}": ((f"E3 {f}",), [("type", "E3", "=C3*D3")]) for f in FORMATS
}
COLUMN["column all"] = (
    tuple(f"E{3 + k} {f}" for k, f in enumerate(FORMATS[:5])),
    [("type", "E3", "=C3*D3")],
)
CF = [f"cf {f}" for f in FORMATS] + ["cf all"]


def _code(name: str) -> str:
    """A format's code as ``format`` takes it: a built-in id by its en-US code."""
    codes = {"1": "0", "2": "0.00", "3": "#,##0", "4": "#,##0.00", "9": "0%", "10": "0.00%",
             "11": "0.00E+00", "12": "# ?/?", "14": "m/d/yyyy", "49": "@"}  # fmt: skip
    return codes.get(name, name)


def _cf(cell: str, name: str) -> dict[str, object]:
    return {"op": "add_conditional_format", "range": f"Data!{cell}", "type": "cell_value",
            "operator": "greater", "formula1": "=0",
            "format": {"number_format": _code(name)}}  # fmt: skip


def records(data: bytes) -> list[list[str]]:
    """``table_dxf.records``, and the sheet's ``conditionalFormatting``."""
    out = table_dxf.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    for m in re.finditer(r"<conditionalFormatting\b.*?</conditionalFormatting>", sheet, re.S):
        out.append(["sheet", "conditionalFormatting", _one_line(m[0])])
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    steps = {case: [table_calc._step(a) for a in actions] for case, (_, actions) in COLUMN.items()}
    for case in CF:
        name = case.split()[1]
        steps[case] = (
            [_cf(f"G{3 + k}", f) for k, f in enumerate(FORMATS)] if name == "all"
            else [_cf("G3", name)]
        )  # fmt: skip
    return steps


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("dxf_ids: open a workbook holding a table, type a formula into it (keystrokes) or "
               "add conditional formats with a number format, and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = {}
    for k, case in enumerate(_steps()):
        built[case] = out / f"{SUITE}_{k}.xlsx"
        table_calc._book(built[case], COLUMN[case][0] if case in COLUMN else ())
    return apply_job.write(job_id, out, purpose, _steps(), built)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/dxf_ids.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              f"  {GENERATOR}), types a formula into its table (keystrokes) or adds",
              "  conditional formats with a number format, and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, GENERATOR, method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture, the typed cases: ``tests/captures/dxf_ids.tsv``."""
    return table_calc.mac(SUITE, COLUMN, records, GENERATOR)


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac (the typed cases)"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
