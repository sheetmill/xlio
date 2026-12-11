"""What Excel writes refreshing pivot tables with "Show the Values row" on.

    uv run python -m capture.pivot_values_row write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_values_row read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_values_row mac                      # <suite>.tsv

PivotTable Options > Display writes the setting off as ``hideValuesRow="1"`` in the table's ``x14``
extension, and on by leaving the attribute out. Each case's base is a table Excel built with it off
(``tests/files/``: one or two data fields, with and without column fields, the values field on the
columns or the rows, a page field, formats of the table's own), in the form the case names (compact
as built, tabular as ``capture/pivot_tabular.py`` writes it, outline, the classic layout), with the
attribute taken out, or the whole extension (``bare``); ``*_hidden`` keeps it, for the layouts no
other capture holds. Each case is opened, its pivot table refreshed (on Windows by the job's
``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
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

SUITE = "pivot_values_row"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files"
# case: (the base under tests/files, the changes)
CASES: dict[str, tuple[str, tuple[str, ...]]] = {
    "two": ("pivot_combos/nest_values.before", ("show",)),
    "two_bare": ("pivot_combos/nest_values.before", ("bare",)),
    "two_tab": ("pivot_combos/nest_values.before", ("show", "tabular")),
    "two_out": ("pivot_combos/nest_values.before", ("show", "outline")),
    "two_classic": ("pivot_combos/nest_values.before", ("show", "tabular", "classic")),
    "two_classic_hidden": ("pivot_combos/nest_values.before", ("tabular", "classic")),
    "two_one_row": ("pivot_calc_edits/field_add_second.before", ("show",)),
    "two_rows": ("pivot_calc_items/v_rows", ("show",)),
    "two_rows_tab": ("pivot_calc_items/v_rows", ("show", "tabular")),
    "two_cols": ("pivot_options/rc", ("show",)),
    "two_cols_tab": ("pivot_options/rc", ("show", "tabular")),
    "two_alone": ("pivot_combos/nest_values.before", ("show", "norows")),
    "two_alone_hidden": ("pivot_combos/nest_values.before", ("norows",)),
    "one": ("pivot_options/r1", ("show", "nocols")),
    "one_tab": ("pivot_options/r1", ("show", "nocols", "tabular")),
    "one_classic": ("pivot_options/r1", ("show", "nocols", "tabular", "classic")),
    "one_classic_hidden": ("pivot_options/r1", ("nocols", "tabular", "classic")),
    "one_cols": ("pivot_options/r1", ("show",)),
    "fmt_cell": ("pivot_formats/b2_cell", ("show",)),
    "fmt_col": ("pivot_formats/b2_col", ("show",)),
    "fmt_header": ("pivot_formats/b2_hdr", ("show",)),
    "fmt_header_tab": ("pivot_formats/b2_hdr", ("show", "tabular")),
    "fmt_row": ("pivot_formats/b2_row", ("show",)),
}
_EXTENSION = r'<ext uri="\{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2\}".*?</ext>'


def _patch(xml: str, changes: tuple[str, ...]) -> str:
    n = 1
    if "show" in changes:
        xml, n = re.subn(r' hideValuesRow="1"', "", xml)
    elif "bare" in changes:
        xml, n = re.subn(_EXTENSION, "", xml, flags=re.S)
    assert n == 1
    if "outline" in changes:
        xml = re.sub(r'(<pivotField\b[^>]*?) outline="0"', r"\1", xml)
        xml = re.sub(r'\s(?:outline|outlineData)="1"', "", xml)
        xml = xml.replace(' compactData="0"', ' outline="1" outlineData="1" compactData="0"', 1)
    if "classic" in changes:
        xml = xml.replace(' compactData="0"', ' compactData="0" gridDropZones="1"', 1)
        assert "gridDropZones" in xml
    return xml


def _base(case: str) -> bytes:
    base, changes = CASES[case]
    data = (FILES / f"{base}.xlsx").read_bytes()
    for change, axis in (("nocols", "Col"), ("norows", "Row")):
        if change in changes:
            data = pivot_axis_formats._off(data, axis)
    if "tabular" in changes or "outline" in changes:
        data = pivot_tabular.tabular(data)
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = _patch(body.decode("utf-8"), changes).encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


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
        f'{SUITE}: open a workbook whose pivot table shows its Values row ("Show the Values '
        'row"), refresh the pivot table and save an .xlsx copy'
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_values_row.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_values_row.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_values_row.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_values_row.tsv``."""
    method = (
        "each case's base (written by capture/pivot_values_row.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_values_row.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
