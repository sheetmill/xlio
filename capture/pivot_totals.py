"""What Excel writes refreshing a pivot table with subtotals or grand totals changed.

    uv run python -m capture.pivot_totals write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_totals read JOB_DIR RESULT_DIR  # windows/pivot_totals.tsv
    uv run python -m capture.pivot_totals mac                      # pivot_totals.tsv

Each case's base is a table Excel built in capture ``pivot_refresh``
(``tests/files/pivot_refresh/<base>.before.xlsx``) with one setting changed in its definition,
as Excel's PivotTable Options and Field Settings write it: an outer field's subtotals off
(``defaultSubtotal="0"``, its ``t="default"`` item removed) or at the bottom of its group
(``subtotalTop="0"``), or the table's grand totals for rows or columns off
(``rowGrandTotals="0"``, ``colGrandTotals="0"``). Then ``Next`` is copied over ``Data`` and the
table refreshed: on Windows by the job's ``copy_range`` and ``refresh_pivot``, operations listed
at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript (``copy range``, ``refresh table``), and an ``.xlsx`` copy saved.
Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py``
records them.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from collections.abc import Callable
from pathlib import Path

from capture import apply_job, cli, pivot_refresh
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_totals"
FILES = pivot_refresh.FILES

# case: (pivot_refresh's case, the field changed (its index) or None for the table, the change)
CASES: dict[str, tuple[str, int | None, str]] = {
    "rows_off": ("nest", 0, "subtotals off"),
    "rows_bottom": ("nest", 0, "subtotals at the bottom"),
    "columns_off": ("nestcol", 1, "subtotals off"),
    "columns_bottom": ("nestcol", 1, "subtotals at the bottom"),
    "row_grand_off": ("basic", None, 'rowGrandTotals="0"'),
    "column_grand_off": ("basic", None, 'colGrandTotals="0"'),
    "grand_off": ("basic", None, 'rowGrandTotals="0" colGrandTotals="0"'),
    "nest_grand_off": ("nest", None, 'rowGrandTotals="0"'),
}


def _field(table: bytes, index: int, change: str) -> bytes:
    fields = list(re.finditer(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", table, re.S))
    m = fields[index]
    element = m[0]
    if change == "subtotals off":
        element = re.sub(rb'(\sshowAll="0")', rb'\1 defaultSubtotal="0"', element, count=1)
        element = element.replace(b'<item t="default"/>', b"")
        count = len(re.findall(rb"<item\b", element))
        element = re.sub(rb'<items count="\d+"', b'<items count="%d"' % count, element)
    else:
        element = re.sub(rb'(\sshowAll="0")', rb' subtotalTop="0"\1', element, count=1)
    return table[: m.start()] + element + table[m.end() :]


def changed(case: str, data: bytes) -> bytes:
    """``data``'s pivot table with ``case``'s change."""
    _, index, change = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                if index is None:  # in the schema's order, before itemPrintTitles
                    part, n = re.subn(rb"(\sitemPrintTitles=)", b" " + change.encode() + rb"\1",
                                      part, count=1)  # fmt: skip
                    assert n == 1
                else:
                    part = _field(part, index, change)
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    return changed(case, (FILES / f"{CASES[case][0]}.before.xlsx").read_bytes())


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"pivot_totals_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _ref(case: str) -> str:
    return pivot_refresh._ref(pivot_refresh.CASES[CASES[case][0]]["before"])


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{_ref(case)}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, copy a changed source over a pivot table's source, refresh "
        "the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_totals.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_totals.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_totals.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_totals.tsv``."""
    method = (
        "each case's base (a copy kept from capture pivot_refresh's Windows job, its pivot "
        "table's subtotals or grand totals changed) opened, the changed source copied over the "
        "pivot's source and the pivot table refreshed through AppleScript (copy range, refresh "
        "table), and an .xlsx copy saved"
    )
    return mac_refreshes(SUITE, "capture/pivot_totals.py", list(CASES), _base, _ref, method)


def mac_refreshes(
    suite: str,
    generator: str,
    cases: list[str],
    base: Callable[[str], bytes],
    ref: Callable[[str], str | None],
    method: str,
    records: Callable[[bytes], list[list[str]]] = pivot_refresh.records,
    table: str = "1",
    body: Callable[[str], str] | None = None,
) -> Path:
    """``tests/captures/<suite>.tsv``: each case's base opened in Excel for Mac, sheet
    ``Next``'s ``ref`` copied over ``Data`` (nothing copied where ``ref`` gives ``None``), the
    pivot table refreshed and a copy saved. ``table``: which of sheet ``Pivot``'s, as
    AppleScript names it (``"PT"`` quoted, or its number); ``body``: a case's own AppleScript
    lines on the workbook ``wb`` instead of the copy and the refresh."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, case in enumerate(cases):
        src, out = CONTAINER / f"xlio_{suite}_in{k}.xlsx", CONTAINER / f"xlio_{suite}_out{k}.xlsx"
        src.write_bytes(base(case))
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        changed = ref(case)
        copy = (
            ""
            if changed is None
            else f'copy range range {_quoted(changed)} of worksheet "Next" of wb '
            'destination range "A1" of worksheet "Data" of wb\n'
        )
        try:
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\nset wb to active workbook\n'
                + (
                    body(case)
                    if body is not None
                    else copy + f'refresh table (pivot table {table} of worksheet "Pivot" of wb)\n'
                )
                + "end tell",
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format",
            ]
            why = ""
            for script in scripts:
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {suite} ({generator} mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: {method}",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
