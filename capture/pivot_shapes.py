"""What Excel writes refreshing pivot tables of further shapes: a page field with several items
chosen, tables without row or column fields, format records on the grand column of a table with
its values on the rows, and the values on the rows under two row fields in compact form.

    uv run python -m capture.pivot_shapes write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_shapes read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_shapes mac                      # <suite>.tsv

Each case's base is a table Excel for Windows built, changed as Excel's own settings write it:

- ``multi_*``: capture ``pivot_pages``, case ``page_col`` (Region on the rows, Channel on the
  columns, Product a page field, its items Apple, Banana, Cherry), with several items chosen on
  the page field (``multipleItemSelectionAllowed``, the others ``h="1"``), and ``Next`` edited so
  that chosen or hidden items leave the data; ``multi_unflagged`` hides an item without the flag.
- ``empty_*``: capture ``pivot_layouts``' builds, or ``page_col``, with their fields taken off the
  rows and the columns (and the data fields off, for ``empty_none`` and ``empty_pages``, whose
  location is written as the Insert > PivotTable dialog writes an empty table's, capture
  ``pivot_create``, case ``dialog``).
- ``grandcol_*``: the ``values`` or ``values_nest`` build with the values on the rows, in tabular
  form (as ``capture/pivot_layouts.py`` writes them), and a format record on the grand column
  (as ``capture/pivot_formats.py`` writes its templates).
- ``nest_compact*``: the ``values_nest`` build with the values on the rows, compact, and with
  Region's subtotals off.

Each case is opened, ``Next`` copied over ``Data`` and the table refreshed: on Windows by the job's
``copy_range`` and ``refresh_pivot``, operations listed at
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
from collections.abc import Callable
from pathlib import Path
from typing import Any

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_layouts,
    pivot_page_formats,
    pivot_pages,
    pivot_refresh,
    pivot_tabular,
    pivot_totals,
)

SUITE = "pivot_shapes"
REF = pivot_pages.REF
_GRANDCOL = 'dataOnly="0" labelOnly="1" grandCol="1" outline="0" axis="axisCol" fieldPosition="0"'
_GRANDCOL_DATA = 'grandCol="1" outline="0" fieldPosition="0"'
_GRANDCOL_BOTH = 'dataOnly="0" grandCol="1" outline="0" fieldPosition="0"'
# Next (capture pivot_combos' changed source): Product in column B, rows 2-8 Apple, Banana,
# Apple, Cherry, Kiwi (new), Apple, Apple
_APPLES = {"B2": "Kiwi", "B4": "Kiwi", "B7": "Kiwi", "B8": "Kiwi"}
# case: (base, its change)
CASES: dict[str, tuple[str, dict[str, Any]]] = {
    "multi_two": ("page_col", {"hidden": [2]}),
    "multi_one": ("page_col", {"hidden": [1, 2]}),
    "multi_flag_only": ("page_col", {"hidden": []}),
    "multi_unflagged": ("page_col", {"hidden": [2], "flag": False}),
    "multi_leave_to_one": ("page_col", {"hidden": [2], "next": {"B3": "Apple"}}),
    "multi_hidden_leaves": ("page_col", {"hidden": [2], "next": {"B5": "Apple"}}),
    "multi_leave_all": ("page_col", {"hidden": [1, 2], "next": _APPLES}),
    "empty_none": ("columns", {"empty": True}),
    "empty_values": ("columns", {"empty": False}),
    "empty_values_two": ("values", {"empty": False}),
    "empty_pages": ("page_col", {"empty": True}),
    "grandcol_label": ("values", {"formats": [("red", (_GRANDCOL, []))]}),
    "grandcol_label_nest": ("values_nest", {"formats": [("red", (_GRANDCOL, []))]}),
    "grandcol_values": ("values", {"formats": [("red", (_GRANDCOL_DATA, []))]}),
    "grandcol_both": ("values", {"formats": [("red", (_GRANDCOL_BOTH, []))]}),
    "nest_compact": ("values_nest", {"on_rows": True}),
    "nest_compact_nosub": ("values_nest", {"on_rows": True, "nosub": True}),
}
_DIALOG = '<location ref="A3:C20" firstHeaderRow="1" firstDataRow="1" firstDataCol="0"'


def _table(data: bytes, change: Callable[[bytes], bytes]) -> bytes:
    """``data`` with its pivot table's part changed."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part = change(part)
            dst.writestr(info, part)
    return out.getvalue()


def _multi(hidden: list[int], flag: bool) -> Callable[[bytes], bytes]:
    """Product's items at ``hidden`` hidden, several items allowed (``flag``)."""

    def change(part: bytes) -> bytes:
        found = re.search(rb'<pivotField axis="axisPage" showAll="0">.*?</pivotField>', part)
        assert found is not None
        field = found[0]
        if flag:
            field = field.replace(
                b'axis="axisPage" showAll="0"',
                b'axis="axisPage" multipleItemSelectionAllowed="1" showAll="0"',
            )
        for k in hidden:
            field, n = re.subn(rb'<item x="%d"/>' % k, b'<item h="1" x="%d"/>' % k, field)
            assert n == 1
        return part[: found.start()] + field + part[found.end() :]

    return change


def _sub(pattern: bytes, new: bytes, part: bytes, count: int = 1) -> bytes:
    part, n = re.subn(pattern, new, part, flags=re.S)
    assert n == count, (pattern, n)
    return part


def _empty(no_data: bool) -> Callable[[bytes], bytes]:
    """The row and column fields taken off (and the data fields, with ``no_data``)."""

    def change(part: bytes) -> bytes:
        part = _sub(rb"<rowFields\b.*?</rowFields>", b"", part)
        part = re.sub(rb' axis="axis(Row|Col)"', b"", part)
        two = b'<field x="-2"/></colFields>' in part
        if no_data:
            part = _sub(rb"<rowItems\b.*?</rowItems>", b"", part)
            part = _sub(rb"<colFields\b.*?</colFields>", b"", part)
            part = _sub(rb"<colItems\b.*?</colItems>", b"", part)
            part = _sub(rb"<dataFields\b.*?</dataFields>", b"", part)
            part = _sub(rb' dataField="1"', b"", part)
            return _sub(rb'<location ref="[^"]*" firstHeaderRow="\d+" firstDataRow="\d+" '
                        rb'firstDataCol="\d+"', _DIALOG.encode(), part)  # fmt: skip
        part = _sub(rb"<rowItems\b.*?</rowItems>", b'<rowItems count="1"><i/></rowItems>', part)
        if two:  # the values field stays on the columns
            return part
        part = _sub(rb"<colFields\b.*?</colFields>", b"", part)
        return _sub(rb"<colItems\b.*?</colItems>", b'<colItems count="1"><i/></colItems>', part)

    return change


def _nosub(part: bytes) -> bytes:
    """Region's subtotals off, as the field's settings write it."""
    found = re.search(rb'<pivotField axis="axisRow" showAll="0">.*?</pivotField>', part)
    assert found is not None
    field = found[0].replace(b'showAll="0">', b'showAll="0" defaultSubtotal="0">', 1)
    count = re.search(rb'<items count="(\d+)">', field)
    assert count is not None
    field = field.replace(count[0], b'<items count="%d">' % (int(count[1]) - 1))
    field = _sub(rb'<item t="default"/>', b"", field)
    return part[: found.start()] + field + part[found.end() :]


def _base(case: str) -> bytes:
    name, change = CASES[case]
    if name == "page_col":
        data = (pivot_pages.FILES / "page_col.before.xlsx").read_bytes()
    else:
        data = (pivot_layouts.FILES / f"{name}.built.xlsx").read_bytes()
    if "hidden" in change:
        data = _table(data, _multi(change["hidden"], change.get("flag", True)))
    if "empty" in change:
        data = _table(data, _empty(change["empty"]))
    if "formats" in change or change.get("on_rows"):
        data = pivot_layouts._values_on_rows(data)
    if change.get("nosub"):
        data = _table(data, _nosub)
    if "formats" in change:
        data = pivot_tabular.tabular(data)
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "base.xlsx"
            path.write_bytes(data)
            data = pivot_formats.template("compact", change["formats"], {}, base=path)
    return pivot_page_formats._next(data, change.get("next", {}))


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
        f"{SUITE}: open a workbook whose pivot table has several page items chosen, no row or "
        "column fields, a format on its grand column or its values on the rows, copy a changed "
        "source over the pivot's source, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_shapes.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_shapes.py from a table Excel built), copies a changed source over the",
        "  pivot's source, refreshes the pivot table (copy_range, refresh_pivot) and saves an",
        "  .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_shapes.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_shapes.tsv``."""
    method = (
        "each case's base (written by capture/pivot_shapes.py from a table Excel for Windows "
        "built) opened, the changed source copied over the pivot's source and the pivot table "
        "refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_shapes.py", list(CASES), _base,
                                      lambda _: REF, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
