"""What Excel writes refreshing pivot tables with format records of rarer shapes.

    uv run python -m capture.pivot_format_shapes write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_format_shapes read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_format_shapes mac                      # <suite>.tsv

Bases, tables Excel for Windows built: capture ``pivot_formats``'s ``base.xlsx`` (Region and
Product on the rows, Year on the columns, Sum of Amount) and ``three_rows.xlsx`` (three row
fields), and capture ``pivot_pages``'s ``page_values.before.xlsx`` (Region on the rows, two data
fields, a page field), in tabular form where the case's name ends in ``_tab`` (as
``capture/pivot_tabular.py`` writes it). Each is given one red format, as
``capture/pivot_formats.py`` writes its templates: the values field's button of a table with one
data field; the grand row naming the row field, with every subtotal flag, beside a page field or
not; the grand column of a table without column fields; two row fields' items, both with every
subtotal flag; a page field's button without its axis. Each
case is opened, its pivot table refreshed (on Windows by the job's
``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded as
``capture/pivot_formats_rest.py`` records its own.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_formats, pivot_options, pivot_pages, pivot_tabular
from capture import pivot_totals as totals
from capture.pivot_formats import Area
from capture.pivot_formats_rest import _EVERY

SUITE = "pivot_format_shapes"
BASE, THREE = pivot_formats.FILES / "base.xlsx", pivot_formats.FILES / "three_rows.xlsx"
PAGE = pivot_pages.FILES / "page_values.before.xlsx"
_OFF = 'selected="0"'
_GRAND = 'field="0" dataOnly="0" grandRow="1" outline="0" axis="axisRow" fieldPosition="0"'
_BUTTON = 'type="button" dataOnly="0" labelOnly="1" outline="0"'
_LABELS = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
_BOTH = f"{_OFF} {_EVERY}"
# shape: (base, its area); each in compact form and, as <shape>_tab, in tabular form
SHAPES: dict[str, tuple[Path, Area]] = {
    "button_values": (BASE, (f'field="-2" {_BUTTON} axis="axisValues" fieldPosition="0"', [])),
    "grand_field_page": (PAGE, (_GRAND, [(2, None, _OFF), (0, None, _EVERY)])),
    "grand_field": (PAGE, (_GRAND, [(0, None, _EVERY)])),
    "grand_field_plain": (PAGE, (_GRAND, [(0, None, _OFF)])),
    "grand_field_item": (PAGE, (_GRAND, [(0, [0], _EVERY)])),
    "grand_field_columns": (BASE, (_GRAND, [(0, None, _EVERY)])),
    "grand_column": (PAGE, ('dataOnly="0" grandCol="1" outline="0" axis="axisCol" '
                            'fieldPosition="0"', [])),
    "grand_column_labels": (PAGE, ('dataOnly="0" labelOnly="1" grandCol="1" outline="0" '
                                   'axis="axisCol" fieldPosition="0"', [])),
    "two_flagged": (THREE, ('outline="0" fieldPosition="0"', [(0, [0], _BOTH), (1, [0], _BOTH)])),
    "two_flagged_any": (THREE, ('outline="0" fieldPosition="0"',
                                [(0, None, _BOTH), (1, [1], _BOTH)])),
    "two_flagged_labels": (THREE, (_LABELS, [(0, [0], _BOTH), (1, [0], _EVERY)])),
    "page_button": (PAGE, (f'field="2" {_BUTTON} fieldPosition="0"', [])),
    "page_button_place": (PAGE, (f'field="2" {_BUTTON} fieldPosition="2"', [])),
}  # fmt: skip
CASES = [f"{shape}{form}" for shape in SHAPES for form in ("", "_tab")]


def _base(case: str) -> bytes:
    path, area = SHAPES[case.removesuffix("_tab")]
    data = pivot_formats.template("compact", [("red", area)], {}, base=path)
    return pivot_tabular.tabular(data) if case.endswith("_tab") else data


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
        f"{SUITE}: open a workbook whose pivot table has a pivot format, refresh the pivot table "
        "and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_format_shapes.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_format_shapes.py from a table Excel built), refreshes the pivot table",
        "  (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_format_shapes.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_format_shapes.tsv``."""
    method = (
        "each case's base (written by capture/pivot_format_shapes.py into a pivot table Excel "
        "built) opened, the pivot table refreshed through AppleScript (refresh table), and an "
        ".xlsx copy saved"
    )
    return totals.mac_refreshes(SUITE, "capture/pivot_format_shapes.py", CASES, _base,
                                lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
