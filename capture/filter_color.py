"""What Excel writes for a filter by cell or font colour: the ``colorFilter`` and its ``dxf``.

    uv run python -m capture.filter_color write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.filter_color read JOB_DIR RESULT_DIR  # windows/filter_color.tsv

Windows only: Excel for Mac's AppleScript filters by no colour. The base (XlsxWriter's, sheet
``Data``, the list A1:C7 of ``capture/filter_sort.py``, B2, B4 and C2, C4 filled red, C3 and C5
in a blue font) is filtered through the object model: the job format's ``autofilter`` with
``cell_color`` or ``font_color`` (``Range.AutoFilter`` with ``xlFilterCellColor`` or
``xlFilterFontColor``), operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
Cases: one column by fill; two columns by the same fill (one ``dxf`` or two); one by font
colour; one by fill and one by font, of one colour. Recorded per case: what
``capture/filter_sort.py`` records, and the style records' ``dxfs`` whole.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.filter_sort import LIST, ROWS
from capture.filter_sort import records as filter_records

SUITE = "filter_color"
RED, BLUE = 0x0000FF, 0xFF0000  # r + 256 g + 65536 b


def _by(field: int, operator: str, color: int) -> dict[str, object]:
    return {"op": "autofilter", "range": LIST, "field": field, "operator": operator,
            "color": color}  # fmt: skip


CASES: dict[str, list[dict[str, object]]] = {
    "fill": [_by(2, "cell_color", RED)],
    "two fills": [_by(2, "cell_color", RED), _by(3, "cell_color", RED)],
    "font": [_by(3, "font_color", BLUE)],
    "fill and font": [_by(2, "cell_color", RED), _by(3, "font_color", RED)],
}


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    red = wb.add_format({"pattern": 1, "bg_color": "#FF0000"})
    blue = wb.add_format({"font_color": "#0000FF"})
    styled = {(1, 1): red, (3, 1): red, (1, 2): red, (3, 2): red, (2, 2): blue, (4, 2): blue}
    for r, row in enumerate(ROWS):
        for c, value in enumerate(row):
            ws.write(r, c, value, styled.get((r, c)))
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "filter_color_base.xlsx"
    _book(path)
    return dict.fromkeys(CASES, path)


def records(data: bytes) -> list[list[str]]:
    """``capture/filter_sort.py``'s records and the ``dxfs``."""
    out = filter_records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    m = re.search(r"<dxfs\b.*?</dxfs>|<dxfs\b[^>]*/>", styles, re.S)
    out.append(["styles", "dxfs", _one_line(m[0]) if m else "absent"])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, filter a list by cell or font colour through the object "
        "model, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, CASES, bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/filter_color.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base (built by",
        "  capture/filter_color.py), filters the list by cell or font colour (autofilter)",
        "  and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/filter_color.py", method, job, result, CASES, records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
