"""What Excel writes refreshing pivot tables in outline form, and tables with row or column
fields but no data fields.

    uv run python -m capture.pivot_outline write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_outline read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_outline mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``: ``r1``,
Region and Product on the rows, Year on the columns, Sum of Amount; ``rc``, the same with Count of
Amount beside it), changed as the PivotTable Options and Field Settings dialogs write it: outline
form (each row field ``compact="0"``, the table's ``compact``/``compactData`` off and
``outline``/``outlineData`` on), Region's subtotals at the bottom of its groups
(``subtotalTop="0"``), Region alone in outline form beside Product in compact form; or its data
fields taken off (the ``dataFields`` list and the fields' ``dataField`` flags gone), its column or
row field taken off too (as ``capture/pivot_axis_formats.py`` takes one off), in tabular form
where the case says so (as ``capture/pivot_tabular.py`` writes it). Each case is opened,
its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an operation listed at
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

from capture import apply_job, cli, pivot_axis_formats, pivot_options, pivot_tabular, pivot_totals

SUITE = "pivot_outline"
# case: (base, the changes)
CASES: dict[str, tuple[str, tuple[str, ...]]] = {
    "out": ("r1", ("outline",)),
    "out_bottom": ("r1", ("outline", "bottom")),
    "out_outer": ("r1", ("outline_outer",)),
    "out_two": ("rc", ("outline",)),
    "out_nosub": ("r1", ("outline", "nosub")),
    "nodata": ("r1", ("nodata",)),
    "nodata_rows": ("r1", ("nodata", "nocols")),
    "nodata_cols": ("r1", ("nodata", "norows")),
    "nodata_tab": ("r1", ("nodata", "tabular")),
}
_ROW = '<pivotField axis="axisRow" showAll="0">'


def _patch(xml: str, changes: tuple[str, ...]) -> str:
    for change in changes:
        if change in ("outline", "outline_outer"):
            n = 1 if change == "outline_outer" else 2
            attrs = 'compact="0" '
            for _ in range(n):
                assert _ROW in xml
                xml = xml.replace(_ROW, f'<pivotField axis="axisRow" {attrs}showAll="0" x="1">', 1)
            xml = xml.replace(' x="1">', ">")
            table = 'compact="0" compactData="0" outline="1" outlineData="1"'
            xml, k = re.subn(r' name="PT"', f' {table} name="PT"', xml, count=1)
            assert k == 1
        elif change == "bottom":  # Region's subtotals at the bottom
            xml, k = re.subn(r'(<pivotField axis="axisRow" compact="0") showAll="0">',
                             r'\1 showAll="0" subtotalTop="0">', xml, count=1)  # fmt: skip
            assert k == 1
        elif change == "nosub":  # Region's subtotals off
            xml, k = re.subn(r'(<pivotField axis="axisRow" compact="0") showAll="0">',
                             r'\1 showAll="0" defaultSubtotal="0">', xml, count=1)  # fmt: skip
            assert k == 1
            xml, k = re.subn(r'<item t="default"/></items>', "</items>", xml, count=1)
            xml = re.sub(r'<items count="(\d+)">((?:<item x="\d+"/>)+)</items>',
                         lambda m: f'<items count="{m[2].count("<item")}">{m[2]}</items>', xml,
                         count=1)  # fmt: skip
        elif change == "nodata":
            xml, k = re.subn(r"<dataFields\b.*?</dataFields>", "", xml, flags=re.S)
            assert k == 1
            xml = xml.replace(' dataField="1"', "")
    return xml


def _base(case: str) -> bytes:
    base, changes = CASES[case]
    out = io.BytesIO()
    with (
        zipfile.ZipFile(pivot_options.FILES / f"{base}.xlsx") as src,
        zipfile.ZipFile(out, "w") as dst,
    ):
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = _patch(body.decode("utf-8"), changes).encode("utf-8")
            dst.writestr(info, body)
    data = out.getvalue()
    if "nocols" in changes:
        data = pivot_axis_formats._off(data, "Col")
    if "norows" in changes:
        data = pivot_axis_formats._off(data, "Row")
    return pivot_tabular.tabular(data) if "tabular" in changes else data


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
        f"{SUITE}: open a workbook whose pivot table is in outline form or has no data fields, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_outline.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_outline.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_outline.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_outline.tsv``."""
    method = (
        "each case's base (written by capture/pivot_outline.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_outline.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
