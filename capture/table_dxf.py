"""Which cell's format Excel records as a table column's data format when a formula fills it.

    uv run python -m capture.table_dxf mac                      # captures/table_dxf.tsv
    uv run python -m capture.table_dxf write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.table_dxf read JOB_DIR RESULT_DIR  # windows/table_dxf.tsv

``table_calc`` found Excel giving a column a formula fills a ``dataDxfId``, a dxf holding the
number format of the cell typed into (``General`` there, every cell unformatted). Here the cells
of the empty column carry formats of their own (XlsxWriter's, written on blank cells): the cell
typed into and the column's first data row different (``0.00`` and ``0.000``), typed into the
first row and into a later one; the typed cell bold as well as ``0.00``; a built-in format
(``0%``, id 9); every data cell ``0.00``. Typed and recorded as ``table_calc`` types and records
them, with the styles' ``numFmts`` and ``cellXfs`` beside the ``dxfs``.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import cli, table_calc
from capture.clear_ops import _one_line

SUITE = "table_dxf"
GENERATOR = "capture/table_dxf.py"
ALL = tuple(f"E{r} 0.00" for r in range(3, 8))
CASES: table_calc.Cases = {
    "typed later": (("E3 0.000", "E5 0.00"), [("type", "E5", "=C5*D5")]),
    "typed first": (("E3 0.00", "E5 0.000"), [("type", "E3", "=C3*D3")]),
    "typed bold": (("E3 bold 0.00",), [("type", "E3", "=C3*D3")]),
    "built-in": (("E3 9",), [("type", "E3", "=C3*D3")]),
    "every row": (ALL, [("type", "E3", "=C3*D3")]),
}


def records(data: bytes) -> list[list[str]]:
    """``table_calc.records``, and the styles' ``numFmts`` and ``cellXfs``."""
    out = table_calc.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    for name in ("numFmts", "cellXfs", "fonts"):
        m = re.search(rf"<{name}\b[^>]*/>|<{name}\b.*?</{name}>", styles, re.S)
        out.append(["styles", name, _one_line(m[0]) if m else "absent"])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/table_dxf.tsv``."""
    return table_calc.mac(SUITE, CASES, records, GENERATOR)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    return table_calc.windows_write(job_id, out, SUITE, CASES)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/table_dxf.tsv`` and its job."""
    return table_calc.windows_read(job, result, SUITE, CASES, records, GENERATOR)


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
