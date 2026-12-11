"""What Excel writes refreshing pivot tables whose slicers and timeline have settings of their own.

    uv run python -m capture.pivot_slicer_settings write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_slicer_settings read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_slicer_settings mac                      # <suite>.tsv

Each case's base is a copy capture ``pivot_slicers`` kept (``tests/files/pivot_slicers/``), with
settings written into its slicers' caches as the Slicer Settings dialog writes them: the items
descending (``sortOrder``), not sorted by custom lists (``customListSort="0"``), those without data
not marked (``crossFilter="none"``), marked in their places (``showItemsWithNoData``) or hidden (the
extension ``x15:slicerCacheHideItemsWithNoData``), those deleted from the source not shown
(``showMissing="0"``); or into the views: a slicer's header off (``showCaption="0"``), caption,
columns, buttons' height and style, a timeline's four check boxes off, level and style. Each case is
opened, the changed source on sheet ``Next`` copied over the pivot's (``copy_range``), its pivot
table refreshed (``refresh_pivot``; operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md;
on the Mac through AppleScript) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_slicers.py`` records it.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_slicers, pivot_totals
from capture.pivot_slicers import records

SUITE = "pivot_slicer_settings"
_HIDE = (
    '<extLst><x:ext uri="{470722E0-AACD-4C17-9CDC-17EF765DBC7E}" '
    'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
    "<x15:slicerCacheHideItemsWithNoData/></x:ext></extLst>"
)
_DESCENDING, _PLAIN = 'sortOrder="descending"', 'customListSort="0"'
_UNMARKED, _IN_PLACE = 'crossFilter="none"', 'crossFilter="showItemsWithNoData"'
_PRESENT = 'showMissing="0"'
_SLICER = ('caption="Where" columnCount="2" showCaption="0" style="SlicerStyleDark3" '
           'rowHeight="381000"')  # fmt: skip
_TIMELINE = ('caption="When" showHeader="0" showSelectionLabel="0" showTimeLevel="0" '
             'showHorizontalScrollbar="0" level="1" style="TimeSlicerStyleLight3"')  # fmt: skip
# case: (the base, the caches' attributes, items without data hidden, the views' attributes)
CASES: dict[str, tuple[str, str, bool, str]] = {
    "descending": ("two_of_four", _DESCENDING, False, ""),
    "descending_marked": ("two_slicers", _DESCENDING, False, ""),
    "descending_kinds": ("kinds", _DESCENDING, False, ""),
    "plain_kinds": ("kinds", _PLAIN, False, ""),
    "unmarked": ("two_slicers", _UNMARKED, False, ""),
    "in_place": ("two_slicers", _IN_PLACE, False, ""),
    "in_place_descending": ("two_slicers", f"{_DESCENDING} {_IN_PLACE}", False, ""),
    "hidden": ("two_slicers", "", True, ""),
    "hidden_unmarked": ("two_slicers", _UNMARKED, True, ""),
    "present": ("two_of_four", _PRESENT, False, ""),
    "present_off_axis": ("off_axis_gone", _PRESENT, False, ""),
    "present_chosen": ("gone_selected", _PRESENT, False, ""),
    "present_descending": ("two_slicers", f"{_DESCENDING} {_PRESENT}", False, ""),
    "view": ("two_of_four", "", False, _SLICER),
    "timeline_view": ("timeline_none", "", False, _TIMELINE),
}


def _with(tag: str, attributes: str) -> str:
    for name in re.findall(r"(\w+)=", attributes):
        tag = re.sub(rf'\s{name}="[^"]*"', "", tag)
    end = -2 if tag.endswith("/>") else -1
    return f"{tag[:end]} {attributes}{tag[end:]}"


def _base(case: str) -> bytes:
    name, cache, hidden, view = CASES[case]
    out = io.BytesIO()
    with (
        zipfile.ZipFile(pivot_slicers.FILES / f"{name}.before.xlsx") as src,
        zipfile.ZipFile(out, "w") as dst,
    ):
        for info in src.infolist():
            body = src.read(info)
            part = info.filename
            if part.startswith("xl/slicerCaches/slicerCache") and (cache or hidden):
                text = body.decode("utf-8")
                if cache:
                    text = re.sub(r"<tabular\b[^>]*>", lambda m: _with(m[0], cache), text)
                if hidden:
                    assert "<extLst" not in text
                    text = text.replace("</data>", f"</data>{_HIDE}")
                body = text.encode("utf-8")
            elif view and re.match(r"xl/(slicers|timelines)/\w+\.xml$", part):
                child = "timeline" if "timeline" in part else "slicer"
                if (child == "timeline") == ("showHeader" in view):
                    text = re.sub(rf"<{child} [^>]*>", lambda m: _with(m[0], view),
                                  body.decode("utf-8"))  # fmt: skip
                    body = text.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def ref(case: str) -> str:
    """The source's range."""
    return pivot_slicers.ref(CASES[case][0])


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
            {"op": "copy_range", "range": f"Next!{ref(case)}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose slicers or timeline have settings of their own, copy a "
        "changed source over the pivot's source, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_slicer_settings.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_slicer_settings.py from a workbook Excel built), copies the changed",
        "  source over the pivot's, refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_slicer_settings.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_slicer_settings.tsv``."""
    method = (
        "each case's base (written by capture/pivot_slicer_settings.py from a workbook Excel for "
        "Windows built) opened, the changed source copied over the pivot's source and the pivot "
        "table refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_slicer_settings.py", list(CASES),
                                      _base, ref, method, records, '"PT"')  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
