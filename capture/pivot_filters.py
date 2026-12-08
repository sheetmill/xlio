"""What Excel writes refreshing a pivot table with items hidden or a page field showing one item.

    uv run python -m capture.pivot_filters write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_filters read JOB_DIR RESULT_DIR  # windows/pivot_filters.tsv
    uv run python -m capture.pivot_filters mac                      # pivot_filters.tsv

Each case's base is a table Excel built in capture ``pivot_refresh`` or ``pivot_pages``
(``tests/files/<suite>/<case>.before.xlsx``) filtered in its definition, as Excel's filters
write it: an item of a row or column field hidden (``h="1"`` on the item), or a page field
showing one item (``item`` on the ``pageField``). Then ``Next`` is copied over ``Data``
and the table refreshed, as in ``capture/pivot_totals.py``: on Windows by the job's
``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, and an ``.xlsx`` copy saved. Recorded per case: the pivot parts
and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_pages, pivot_refresh, pivot_totals

SUITE = "pivot_filters"
# case: (the suite that built it, its case, the field (its index), the item (its position), how)
CASES: dict[str, tuple[Any, str, int, int, str]] = {
    "row_hidden": (pivot_refresh, "basic", 0, 1, "hidden"),
    "column_hidden": (pivot_refresh, "basic", 1, 0, "hidden"),
    "inner_hidden": (pivot_refresh, "nest", 1, 0, "hidden"),
    "page_item": (pivot_pages, "page", 0, 1, "page"),
}


def changed(case: str, data: bytes) -> bytes:
    """``data``'s pivot table with ``case``'s filter."""
    _, _, index, position, how = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                if how == "page":
                    part, n = re.subn(rb'(<pageField fld="\d+")', rb'\1 item="%d"' % position,
                                      part, count=1)  # fmt: skip
                else:
                    fields = list(re.finditer(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)",
                                              part, re.S))  # fmt: skip
                    m = fields[index]
                    items = list(re.finditer(rb"<item\b[^>]*/>", m[0]))
                    k = items[position]
                    element = m[0][: k.start()] + k[0].replace(b"<item ", b'<item h="1" ', 1)
                    element += m[0][k.end() :]
                    part = part[: m.start()] + element + part[m.end() :]
                    n = 1
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    suite, name = CASES[case][:2]
    return changed(case, (suite.FILES / f"{name}.before.xlsx").read_bytes())


def _ref(case: str) -> str:
    suite, name = CASES[case][:2]
    return pivot_refresh._ref(suite.CASES[name]["before"])


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"pivot_filters_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{_ref(case)}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, copy a changed source over a pivot table's source, refresh "
        "the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_filters.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_filters.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_filters.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_filters.tsv``."""
    method = (
        "each case's base (a copy kept from capture pivot_refresh's or pivot_pages' Windows job, "
        "its pivot table filtered: an item hidden or a page field showing one item) opened, the "
        "changed source copied over the pivot's source and the pivot table refreshed through "
        "AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_filters.py", list(CASES), _base, _ref,
                                      method)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
