"""What Excel writes refreshing pivot tables with formats on their page fields, and a chosen page
item that leaves the data.

    uv run python -m capture.pivot_page_formats write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_page_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_page_formats mac                      # <suite>.tsv

Each case's base is the table Excel built in capture ``pivot_pages``, case ``page_col``
(``tests/files/pivot_pages/page_col.before.xlsx``: Region on the rows, Channel on the columns,
Product a page field, its items Apple, Banana, Cherry), with an item chosen on the page field
(``pageField@item``), format records written into it as ``capture/pivot_formats.py`` writes its
templates (the page field's button, its item cell by a reference that names it or not, page
references as conditions beside table references and on values, both kinds, a grand row carrying
the page field, subtotal flags on a page reference), and, for the cases whose chosen item leaves,
the changed source ``Next`` edited so that it does (and a new item comes after it, or none, so that
the page wraps). Each case's template is opened, ``Next`` copied over ``Data`` and the table
refreshed: on Windows by the job's ``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript (copy range, refresh table), and an ``.xlsx`` copy saved. Recorded
per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records
them, and each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_formats, pivot_pages, pivot_refresh, pivot_totals

SUITE = "pivot_page_formats"
REF = pivot_pages.REF
_LAB = pivot_formats._LAB
_DAT = 'outline="0" ' + pivot_formats._DAT
_BOTH = 'dataOnly="0" outline="0" fieldPosition="0"'
P = 1  # Product, the page field
_BUTTON = ('field="1" type="button" dataOnly="0" labelOnly="1" outline="0" axis="axisPage" '
           'fieldPosition="0"')
# case: (the chosen item's position, or None; the format records; Next's cells changed)
CASES: dict[str, tuple[int | None, list[tuple[str, Any]], dict[str, str]]] = {
    "button": (2, [("red", (_BUTTON, []))], {}),
    "item_chosen": (2, [("red", (_LAB, [(P, [2], "")]))], {}),
    "item_other": (2, [("red", (_LAB, [(P, [0], "")]))], {}),
    "item_any_all": (None, [("red", (_LAB, [(P, None, "")]))], {}),
    "item_x_all": (None, [("red", (_LAB, [(P, [2], "")]))], {}),
    "cond_label": (2, [("red", (_LAB, [(0, [0], ""), (P, [2], 'selected="0"')]))], {}),
    "cond_label_fails": (2, [("red", (_LAB, [(0, [0], ""), (P, [0], 'selected="0"')]))], {}),
    "cond_label_selected": (2, [("red", (_LAB, [(0, [0], 'selected="0"'), (P, [2], "")]))], {}),
    "cond_values": (2, [("red", (_DAT, [(P, [2], 'selected="0"')]))], {}),
    "cond_values_fails": (2, [("red", (_DAT, [(P, [0], 'selected="0"')]))], {}),
    "cond_values_row": (2, [("red", (_DAT, [(0, [2], ""), (P, [2], 'selected="0"')]))], {}),
    "both_any": (2, [("red", (_BOTH, [(P, None, "")]))], {}),
    "grand_page": (2, [("red", ('field="1" dataOnly="0" grandRow="1" axis="axisPage" '
                                'fieldPosition="0"', [(P, [2], 'selected="0"')]))], {}),
    "subtotal_page": (2, [("red", (_LAB, [(P, None, 'defaultSubtotal="1"')]))], {}),
    "leave_next": (2, [("red", (_LAB, [(P, [2], "")]))], {"B5": "Apple"}),
    "leave_wrap": (2, [], {"B5": "Apple", "B6": "Banana"}),
    "leave_middle": (1, [], {"B3": "Apple", "B6": "Apple"}),
}  # fmt: skip


def _chosen(data: bytes, item: int | None) -> bytes:
    """The page field's item chosen, as the page's drop-down writes it."""
    if item is None:
        return data
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part, n = re.subn(rb'<pageField fld="1"', b'<pageField fld="1" item="%d"' % item,
                                  part)  # fmt: skip
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _next(data: bytes, cells: dict[str, str]) -> bytes:
    """``Next`` with ``cells`` holding the texts given."""
    import xlio.edit
    from xlio._clear import parse_box

    if not cells:
        return data
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        sheet = package.sheet("Next")
        for ref, text in cells.items():
            box = parse_box(ref)
            assert box is not None
            sheet.set(box[0], box[1], text)
        package.save_to(out)
    return out.getvalue()


def _base(case: str) -> bytes:
    item, formats, cells = CASES[case]
    data = _chosen((pivot_pages.FILES / "page_col.before.xlsx").read_bytes(), item)
    if formats:
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "base.xlsx"
            path.write_bytes(data)
            data = pivot_formats.template("compact", formats, {}, base=path)
    return _next(data, cells)


def records(data: bytes) -> list[list[str]]:
    """The pivot parts and cells (``capture/pivot_refresh.py``), and the cells resolved."""
    return pivot_refresh.records(data) + pivot_formats.records(data)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has a page field with an item chosen and "
        "formats of its own, copy a changed source over the pivot's source, refresh the pivot "
        "table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_page_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's template (written by",
        "  capture/pivot_page_formats.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_page_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_page_formats.tsv``."""
    method = (
        "each case's template (written by capture/pivot_page_formats.py into a pivot table "
        "Excel built with a page field) opened, the changed source copied over the pivot's "
        "source and the pivot table refreshed through AppleScript (copy range, refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_page_formats.py", list(CASES),
                                      _base, lambda _: REF, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
