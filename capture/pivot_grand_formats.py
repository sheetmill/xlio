"""What Excel writes refreshing pivot tables with formats on their grand lines, and tables whose
values field is alone on the rows.

    uv run python -m capture.pivot_grand_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_grand_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_grand_formats mac                      # <suite>.tsv

Bases are tables of capture ``pivot_options`` (``tests/files/pivot_options/``): ``r1`` (Region and
Product on the rows, Year on the columns, Sum of Amount) and ``c1`` (Product on the rows, Region and
Year on the columns) with formats (a fill each, as ``capture/pivot_formats.py`` writes its
templates) on the grand row and the grand column together, or on the grand row with a reference
to a column field; and ``rc`` and ``cc`` (two data fields) with their row fields taken off (as
``capture/pivot_axis_formats.py`` takes them off) and the values field moved to the rows (as
``capture/pivot_options.py`` moves it), in tabular form where the case says so (as
``capture/pivot_tabular.py`` writes it). Each case is opened, its pivot table refreshed (on Windows
by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, and
each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_axis_formats,
    pivot_formats,
    pivot_options,
    pivot_tabular,
    pivot_totals,
)
from capture.pivot_formats import Area

SUITE = "pivot_grand_formats"
_YEAR = 2
_AREAS: dict[str, Area] = {
    "corner": ('grandRow="1" grandCol="1" collapsedLevelsAreSubtotals="1" fieldPosition="0"', []),
    "corner_both": ('dataOnly="0" grandRow="1" grandCol="1" outline="0" fieldPosition="0"', []),
    "corner_lab": (
        'dataOnly="0" labelOnly="1" grandRow="1" grandCol="1" outline="0" fieldPosition="0"',
        [],
    ),
    "grandrow_year": (
        'field="2" grandRow="1" outline="0" axis="axisCol" fieldPosition="0"',
        [(_YEAR, None, 'selected="0"')],
    ),
    "grandrow_year_one": ('grandRow="1" outline="0" fieldPosition="0"', [(_YEAR, [1], "")]),
    "grandrow_year_both": (
        'dataOnly="0" grandRow="1" outline="0" fieldPosition="0"',
        [(_YEAR, [0], "")],
    ),
}
# case: (base, its area or None, tabular)
CASES: dict[str, tuple[str, str | None, bool]] = {
    **{f"r1_{a}": ("r1", a, False) for a in _AREAS},
    "r1_corner_tab": ("r1", "corner", True),
    "r1_grandrow_year_tab": ("r1", "grandrow_year", True),
    **{f"c1_{a}": ("c1", a, False) for a in ("corner", "corner_lab", "grandrow_year_one")},
    "v_alone": ("rc", None, False),
    "v_alone_tab": ("rc", None, True),
    "v_alone_two": ("cc", None, False),
    "v_alone_two_tab": ("cc", None, True),
}


def _values_alone(data: bytes) -> bytes:
    """The values field moved to the rows, alone there."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = part.decode("utf-8")
                assert "<rowFields" not in xml
                xml = xml.replace("<rowItems", "<rowFields/><rowItems", 1)
                part = pivot_options.patch(xml, [("values_at", "rows", 0)]).encode("utf-8")
                assert b'<rowFields count="1"><field x="-2"/></rowFields>' in part
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    name, area, tabular = CASES[case]
    path = pivot_options.FILES / f"{name}.xlsx"
    if area is not None:
        data = pivot_formats.template("compact", [("red", _AREAS[area])], {}, base=path)
    else:
        data = _values_alone(pivot_axis_formats._off(path.read_bytes(), "Row"))
    return pivot_tabular.tabular(data) if tabular else data


def records(data: bytes) -> list[list[str]]:
    return pivot_options.records(data)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": "PT"}] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has formats on its grand lines or its "
        "values field alone on the rows, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_grand_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_grand_formats.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_grand_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_grand_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_grand_formats.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_grand_formats.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
