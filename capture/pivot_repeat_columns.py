"""What Excel writes refreshing pivot tables that repeat the item labels of a column field.

    uv run python -m capture.pivot_repeat_columns write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_repeat_columns read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_repeat_columns mac                      # <suite>.tsv

"Repeat item labels" (Excel 2010's ``x14:pivotField fillDownLabels``) set on column fields of tables
of capture ``pivot_options`` (``tests/files/pivot_options/``: ``c1``, Product on the rows, Region
and Year on the columns, Sum of Amount; ``cc``, the same with two data fields; ``rc``, Region and
Product on the rows, Year on the columns, two data fields), in compact or tabular form, or by the
table's own default (``fillDownLabelsDefault``, Design > Report Layout's command). Each case is
opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_layout_options.py`` records it: the pivot parts, sheet ``Pivot``'s cells with their
formats, and its merged ranges.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_options, pivot_tabular, pivot_totals
from capture.pivot_layout_options import _FILL, records

SUITE = "pivot_repeat_columns"
# case: (base, tabular, the fields whose labels repeat, others)
CASES: dict[str, tuple[str, bool, tuple[int, ...], tuple[str, ...]]] = {
    "outer_tab": ("c1", True, (0,), ()),
    "outer_cmp": ("c1", False, (0,), ()),
    "inner_tab": ("c1", True, (2,), ()),
    "both_tab": ("c1", True, (0, 2), ()),
    "two_tab": ("cc", True, (0,), ()),
    "two_both_tab": ("cc", True, (0, 2), ()),
    "two_cmp": ("cc", False, (0, 2), ()),
    "one_level_tab": ("rc", True, (2,), ()),
    "one_level_cmp": ("rc", False, (2,), ()),
    "default_tab": ("c1", True, (), ("default",)),
    "merged_tab": ("c1", True, (0,), ("merge",)),
    "bottom_tab": ("c1", True, (0,), ("no subtotals",)),
}


def _patch(xml: str, fields: tuple[int, ...], others: tuple[str, ...]) -> str:
    for k in sorted(fields, reverse=True):
        m = list(re.finditer(r"<pivotField\b[^>]*?(/?)>", xml))[k]
        assert m[1] == ""  # a field with items
        end = xml.index("</pivotField>", m.end())
        xml = xml[:end] + _FILL + xml[end:]
    n = 1
    if "default" in others:
        xml, n = re.subn(r"<x14:pivotTableDefinition ", '<x14:pivotTableDefinition '
                         'fillDownLabelsDefault="1" ', xml, count=1)  # fmt: skip
    if "merge" in others:
        xml, n = re.subn(r' name="PT"', ' mergeItem="1" name="PT"', xml, count=1)
    if "no subtotals" in others:
        m = next(re.finditer(r"<pivotField\b[^>]*?>", xml))
        end = xml.index("</pivotField>", m.end())
        body = xml[m.end() : end].replace('<item t="default"/>', "")
        count = len(re.findall(r"<item\b", body))
        body = re.sub(r'<items count="\d+"', f'<items count="{count}"', body)
        xml = xml[: m.start()] + m[0][:-1] + ' defaultSubtotal="0">' + body + xml[end:]
    assert n == 1
    return xml


def _base(case: str) -> bytes:
    base, tabular, fields, others = CASES[case]
    out = io.BytesIO()
    path = pivot_options.FILES / f"{base}.xlsx"
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = _patch(body.decode("utf-8"), fields, others).encode("utf-8")
            dst.writestr(info, body)
    data = out.getvalue()
    return pivot_tabular.tabular(data) if tabular else data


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
        f"{SUITE}: open a workbook whose pivot table repeats the item labels of a column field, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_repeat_columns.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_repeat_columns.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_repeat_columns.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_repeat_columns.tsv``."""
    method = (
        "each case's base (written by capture/pivot_repeat_columns.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_repeat_columns.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
