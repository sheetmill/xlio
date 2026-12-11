"""What Excel writes refreshing pivot tables whose own formats set borders or alignment.

    uv run python -m capture.pivot_formats_styles write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_formats_styles read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_formats_styles mac                      # <suite>.tsv

Format records whose differential formats set borders (four sides, one side, sides without a
style, one after another) or a horizontal alignment, alone or with a font, a number format and
a border, written into the pivot table of ``tests/files/pivot_formats/base.xlsx`` (compact, or
in tabular form) as ``capture/pivot_formats.py`` writes its templates. Each case's template is
opened, ``Next`` copied over ``Data`` and the table refreshed: on Windows by the job's
``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript (copy range, refresh table), and an ``.xlsx`` copy saved.
Recorded per case: sheet ``Pivot``'s cells with their formats resolved
(``capture.pivot_formats.bordered``).
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_totals
from capture.pivot_formats import _DAT, _LAB, REF, Area, bordered, template

SUITE = "pivot_formats_styles"
_VALUES = 'outline="0" ' + _DAT
_REGION = (_LAB, [(0, None, "")])
_PRODUCT = (_LAB, [(1, None, "")])
# case: (layout, the template's format records)
CASES: dict[str, tuple[str, list[tuple[str, Area]]]] = {
    "box_medium": ("compact", [("box_medium", (_VALUES, []))]),
    "bottom_thin": ("compact", [("bottom_thin", (_VALUES, []))]),
    "bare_after": ("compact", [("box_medium", (_VALUES, [])), ("sides_bare", (_VALUES, []))]),
    "bare_alone": ("compact", [("sides_bare", (_VALUES, []))]),
    "partial_after": ("compact", [("box_medium", (_VALUES, [])), ("bottom_thin", (_VALUES, []))]),
    "box_labels": ("compact", [("box_thin", _REGION)]),
    "center_region": ("compact", [("center", _REGION)]),
    "center_product": ("compact", [("center", _PRODUCT)]),
    "center_values": ("compact", [("center", (_VALUES, []))]),
    "center_tabular": ("tabular", [("center", _PRODUCT)]),
    "mixed_values": ("compact", [("mixed", (_VALUES, []))]),
    "mixed_labels": ("compact", [("mixed", _PRODUCT)]),
}


def _base(case: str) -> bytes:
    layout, formats = CASES[case]
    return template(layout, formats, {})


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
        f"{SUITE}: open a workbook whose pivot table has formats of its own setting borders or "
        "alignment, copy a changed source over the pivot's source, refresh the pivot table and "
        "save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_formats_styles.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's template (written by",
        "  capture/pivot_formats_styles.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_formats_styles.py", method, job, result,
                          _steps(), bordered)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_formats_styles.tsv``."""
    method = (
        "each case's template (written by capture/pivot_formats_styles.py into a pivot table "
        "Excel built) opened, the changed source copied over the pivot's source and the pivot "
        "table refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_formats_styles.py", list(CASES),
                                      _base, lambda _: REF, method, bordered)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
