"""What Excel writes refreshing pivot tables with merged labels and their field headers hidden.

    uv run python -m capture.pivot_hidden_merges write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_hidden_merges read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_hidden_merges mac                      # <suite>.tsv

"Merge and center cells with labels" (``mergeItem``) with "Display field captions and filter drop
downs" off (``showHeaders="0"``), over tables Excel built: ``r1`` of capture ``pivot_options``
(Region and Product on the rows, Year on the columns, one value), ``rc`` (the same, two values),
and those of capture ``pivot_collapsed_columns`` (Product on the rows, Region and Year on the
columns: ``c1`` with one value, ``cc`` with two), in tabular, outline and compact form, with Year
moved above the table as a report filter (``page``), without column fields (``alone``), with the
values on the rows (``v2``), and over a table with three row fields (``t``, of capture
``pivot_three_fields``); two of them with the field headers shown too. And the compact form's indent
(``indent``) at the ends of its range and not written, over ``r1``. Each case is opened, its pivot
table refreshed (on Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_layout_options.py`` records it, merged ranges included.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_collapsed_columns,
    pivot_forms_more,
    pivot_layout_options,
    pivot_mixed_forms,
    pivot_tabular,
    pivot_totals,
    pivot_values_rows,
)

SUITE = "pivot_hidden_merges"
_BOTH = 'mergeItem="1" showHeaders="0"'
# case: (base, the row fields' forms or "tab" for every field's, options, attributes of the table)
CASES: dict[str, tuple[str, str, tuple[str, ...], str]] = {
    "one_tab": ("r1", "tab", (), _BOTH),
    "one_out": ("r1", "oo", (), _BOTH),
    "one_cmp": ("r1", "cc", (), _BOTH),
    "two_tab": ("rc", "tab", (), _BOTH),
    "two_out": ("rc", "oo", (), _BOTH),
    "two_cmp": ("rc", "cc", (), _BOTH),
    "columns_tab": ("c1", "tab", (), _BOTH),
    "columns_out": ("c1", "o", (), _BOTH),
    "columns_two_tab": ("cc", "tab", (), _BOTH),
    "columns_two_out": ("cc", "o", (), _BOTH),
    "filter_tab": ("c1", "tab", ("page",), _BOTH),
    "filter_two_tab": ("cc", "tab", ("page",), _BOTH),
    "filter_alone_tab": ("r1", "tab", ("page",), _BOTH),
    "alone_tab": ("r1", "tab", ("alone",), _BOTH),
    "alone_two_tab": ("rc", "tab", ("alone",), _BOTH),
    "rows_tab": ("rc", "tab", ("v2",), _BOTH),
    "rows_tab_shown": ("rc", "tab", ("v2",), 'mergeItem="1"'),
    "three_tab_shown": ("t", "tab", (), 'mergeItem="1"'),
    "three_tab": ("t", "tab", (), _BOTH),
    "indent_absent": ("r1", "cc", (), ""),
    "indent_0": ("r1", "cc", (), 'indent="0"'),
    "indent_126": ("r1", "cc", (), 'indent="126"'),
    "indent_127": ("r1", "cc", (), 'indent="127"'),
}


def _table(xml: str, case: str) -> str:
    base, forms, options, attributes = CASES[case]
    plain = "c" * {"c1": 1, "cc": 1, "t": 3}.get(base, 2) if forms == "tab" else forms
    xml = pivot_mixed_forms._mixed(xml, plain, options)
    if "page" in options:
        xml = pivot_values_rows._to_page(xml, 2)
        lines = '<colItems count="1"><i/></colItems>'  # Excel lays them out anew
        xml = re.sub(r"<colItems\b.*?</colItems>", lines, xml, flags=re.S)
    if "v2" in options:
        xml = pivot_forms_more._values_on_rows(xml, 2)
    if case.startswith("indent"):
        xml = re.sub(r'(<pivotTableDefinition\b[^>]*?)\sindent="\d+"', r"\1", xml)
    return xml.replace(' name="PT"', f' {attributes} name="PT"', 1) if attributes else xml


def _base(case: str) -> bytes:
    base, forms, _, _ = CASES[case]
    path = (pivot_collapsed_columns if base in ("c1", "cc") else pivot_mixed_forms)._BASES[base]
    out = io.BytesIO()
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = _table(body.decode("utf-8"), case).encode("utf-8")
            dst.writestr(info, body)
    return pivot_tabular.tabular(out.getvalue()) if forms == "tab" else out.getvalue()


def records(data: bytes) -> list[list[str]]:
    return pivot_layout_options.records(data)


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
        f"{SUITE}: open a workbook whose pivot table merges its labels and hides its field "
        "headers, or indents its labels, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_hidden_merges.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_hidden_merges.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_hidden_merges.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_hidden_merges.tsv``."""
    method = (
        "each case's base (written by capture/pivot_hidden_merges.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_hidden_merges.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
