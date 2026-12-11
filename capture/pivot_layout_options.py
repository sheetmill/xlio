"""What Excel writes refreshing pivot tables with layout options that change their cells: a text
for empty cells or error values, item labels repeated or merged, blank lines after items.

    uv run python -m capture.pivot_layout_options write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_layout_options read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_layout_options mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``: ``r1``,
Region and Product on the rows, Year on the columns, Sum of Amount, some combinations without
records; ``c1``, Product on the rows, Region and Year on the columns; ``fe``, as ``r1`` with six
data fields over amounts holding errors), in tabular form where the case says so (as
``capture/pivot_tabular.py`` writes it), with the options the PivotTable Options dialog and the
Field Settings dialog write: ``missingCaption`` and ``showMissing`` ("For empty cells show"),
``showError`` and ``errorCaption`` ("For error values show"), ``mergeItem`` ("Merge and center
cells with labels"), ``fillDownLabels`` on Region's field or ``fillDownLabelsDefault`` on the
table (Excel 2010's ``x14`` extensions, "Repeat item labels"), ``insertBlankRow`` on a field
("Insert blank line after each item label"). Each case is opened, its pivot table refreshed (on
Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them,
each cell's format resolved (``capture.pivot_formats.records``), and the sheet's merged ranges.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_options, pivot_tabular, pivot_totals

SUITE = "pivot_layout_options"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_FILL = (f'<extLst><ext uri="{{2946ED86-A175-432a-8AC1-64E0C546D7DE}}" xmlns:x14="{_X14}">'
         '<x14:pivotField fillDownLabels="1"/></ext></extLst>')  # fmt: skip
# case: (base, tabular, the table's attributes, the field changed (0 Region, 1 Product), its change)
CASES: dict[str, tuple[str, bool, str, int | None, str]] = {
    "miss_text": ("r1", False, 'missingCaption="-"', None, ""),
    "miss_text_tab": ("r1", True, 'missingCaption="-"', None, ""),
    "miss_zero": ("r1", False, 'missingCaption="0"', None, ""),
    "miss_off": ("r1", False, 'showMissing="0"', None, ""),
    "miss_off_text": ("r1", False, 'showMissing="0" missingCaption="-"', None, ""),
    "err_text": ("fe", False, 'showError="1" errorCaption="N/A"', None, ""),
    "err_empty": ("fe", False, 'showError="1"', None, ""),
    "fill_tab": ("r1", True, "", 0, "fill"),
    "fill_default_tab": ("r1", True, "", None, "fill_default"),
    "fill_cmp": ("r1", False, "", 0, "fill"),
    "merge_tab": ("r1", True, 'mergeItem="1"', None, ""),
    "merge_cmp": ("r1", False, 'mergeItem="1"', None, ""),
    "merge_cols": ("c1", False, 'mergeItem="1"', None, ""),
    "blank_cmp": ("r1", False, "", 0, "blank"),
    "blank_tab": ("r1", True, "", 0, "blank"),
    "blank_inner": ("r1", False, "", 1, "blank"),
}


def _patch(xml: str, attrs: str, field: int | None, change: str) -> str:
    if attrs:
        xml, n = re.subn(r' name="PT"', f' {attrs} name="PT"', xml, count=1)
        assert n == 1
    if change == "fill_default":
        xml, n = re.subn(r"<x14:pivotTableDefinition ", '<x14:pivotTableDefinition '
                         'fillDownLabelsDefault="1" ', xml, count=1)  # fmt: skip
        assert n == 1
    elif field is not None:
        found = list(re.finditer(r"<pivotField\b[^>]*?(/?)>", xml))
        m = found[field]
        assert m[1] == ""  # a field with items
        if change == "blank":
            xml = xml[: m.start()] + m[0][:-1] + ' insertBlankRow="1">' + xml[m.end() :]
        else:
            end = xml.index("</pivotField>", m.end())
            xml = xml[:end] + _FILL + xml[end:]
    return xml


def _base(case: str) -> bytes:
    base, tabular, attrs, field, change = CASES[case]
    out = io.BytesIO()
    path = pivot_options.FILES / f"{base}.xlsx"
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = _patch(body.decode("utf-8"), attrs, field, change).encode("utf-8")
            dst.writestr(info, body)
    data = out.getvalue()
    return pivot_tabular.tabular(data) if tabular else data


def records(data: bytes) -> list[list[str]]:
    """``capture.pivot_options``' records, and sheet ``Pivot``'s merged ranges in order."""
    import xlio

    merges = sorted(xlio.open(io.BytesIO(data))["Pivot"].merges)
    return [*pivot_options.records(data), *(["merge", ref, ""] for ref in merges)]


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
        f"{SUITE}: open a workbook whose pivot table has a layout option set, refresh the "
        "pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_layout_options.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_layout_options.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_layout_options.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_layout_options.tsv``."""
    method = (
        "each case's base (written by capture/pivot_layout_options.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_layout_options.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
