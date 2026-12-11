"""What Excel writes refreshing pivot tables whose source renamed a header or gained a column.

    uv run python -m capture.pivot_source_change write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_source_change read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_source_change mac                      # <suite>.tsv

Bases: tables Excel for Windows built (capture ``pivot_refresh``,
``tests/files/pivot_refresh/<base>.before.xlsx``: ``basic``, Region on the rows, Product on the
columns, Sum of Amount, Units on no axis; ``nest``, Region and Product on the rows), and the
template base of capture ``pivot_formats`` (``tests/files/pivot_formats/base.xlsx``: Region and
Product on the rows, Year on the columns, Sum of Amount) with formats as that capture writes its
templates (Region's item West red, Product's item Banana green). Each case changes the source in
one of two ways:

- **a header renamed**: sheet ``Next`` (the source with changed values) given the new header text
  (an inline string), then copied over ``Data``;
- **a column inserted** inside the source range, which the pivot cache's range grows over: whole
  column ``Data!C:C`` (or ``A:A``, ``B:B``) inserted, then its header and values written.

The table is then refreshed and an ``.xlsx`` copy saved: on Windows by the job's ``copy_range``,
``insert``, ``write`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
on the Mac through AppleScript (``copy range``, ``insert into range``, setting ``value`` and
``refresh table``). Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as
``capture/pivot_refresh.py`` records them, and each cell's format resolved
(``capture.pivot_formats.records``).
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_formats, pivot_options, pivot_refresh
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_source_change"
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_FORMATS = [("red", (_LAB, [(0, [1], "")])), ("green", (_LAB, [(1, [1], "")]))]
COLOR = ["Red", "Green", "Blue", "Red", "Green", "Blue", "Red", "Green"]
# case: (base, headers renamed on Next {cell: text} or None, a column inserted (letter, header,
# values) or None)
CASES: dict[str, tuple[str, dict[str, str] | None, tuple[str, str, list[Any]] | None]] = {
    "ren_row": ("basic", {"A1": "Area"}, None),
    "ren_col": ("basic", {"B1": "Item"}, None),
    "ren_data": ("basic", {"C1": "Sales"}, None),
    "ren_unused": ("basic", {"D1": "Qty"}, None),
    "ren_swap": ("basic", {"A1": "Product", "B1": "Region"}, None),
    "ren_inner": ("nest", {"B1": "Item"}, None),
    "ren_case": ("basic", {"A1": "REGION"}, None),
    "ins_mid": ("basic", None, ("C", "Color", COLOR)),
    "ins_first": ("basic", None, ("A", "Color", COLOR)),
    "ins_named": ("basic", None, ("C", "Units", COLOR)),
    "fmt_ren_row": ("formats", {"A1": "Area"}, None),
    "fmt_ren_inner": ("formats", {"B1": "Item"}, None),
    "fmt_ins": ("formats", None, ("B", "Color", COLOR * 2 + COLOR[:2])),
}


def _inline(sheet: bytes, cell: str, text: str) -> bytes:
    """The sheet with ``cell`` holding ``text`` as an inline string."""
    new = f'<c r="{cell}" t="inlineStr"><is><t>{text}</t></is></c>'.encode()
    out, n = re.subn(rb'<c r="%s"[^>]*?(?:/>|>.*?</c>)' % cell.encode(), new, sheet, count=1)
    assert n == 1, cell
    return out


def _base(case: str) -> bytes:
    base, renamed, _ = CASES[case]
    if base == "formats":
        data = pivot_formats.template("compact", list(_FORMATS), {})
    else:
        data = (pivot_refresh.FILES / f"{base}.before.xlsx").read_bytes()
    if not renamed:
        return data
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if info.filename == "xl/worksheets/sheet2.xml":  # sheet Next
                for cell, text in renamed.items():
                    part = _inline(part, cell, text)
            dst.writestr(info, part)
    return out.getvalue()


def _source(case: str) -> str:
    """The source range before the change (Next's, copied over Data)."""
    return pivot_formats.REF if CASES[case][0] == "formats" else pivot_refresh._ref(
        pivot_refresh.CASES[CASES[case][0]]["before"])  # fmt: skip


def _rows(case: str) -> int:
    return int(re.sub(r"\D", "", _source(case).split(":")[1]))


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
    out: dict[str, list[dict[str, object]]] = {}
    for case, (_, renamed, inserted) in CASES.items():
        steps: list[dict[str, object]] = []
        if renamed:
            steps.append({"op": "copy_range", "range": f"Next!{_source(case)}",
                          "destination": "Data!A1"})  # fmt: skip
        if inserted:
            letter, header, values = inserted
            last = _rows(case)
            steps.append({"op": "insert", "range": f"Data!{letter}:{letter}"})
            steps.append({"op": "write", "range": f"Data!{letter}1:{letter}{last}",
                          "values": [[header], *[[v] for v in values[: last - 1]]]})  # fmt: skip
        out[case] = [*steps, {"op": "refresh_pivot", "pivot": "PT"}]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook with a pivot table, rename a header of its source or insert a "
        "column inside it, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_source_change.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_source_change.py from a table Excel built), copies Next with a header",
        "  renamed over Data or inserts a column inside the source and writes it (copy_range,",
        "  insert, write), refreshes the pivot table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_source_change.py", method, job, result,
                          _steps(), records)  # fmt: skip


def _mac_change(case: str) -> str:
    """The AppleScript lines changing the source of workbook ``wb``."""
    _, renamed, inserted = CASES[case]
    if renamed:
        return (f'copy range range {_quoted(_source(case))} of worksheet "Next" of wb '
                'destination range "A1" of worksheet "Data" of wb\n')  # fmt: skip
    assert inserted is not None
    letter, header, values = inserted
    last = _rows(case)
    cells = ", ".join("{" + _quoted(str(v)) + "}" for v in [header, *values[: last - 1]])
    return (f'insert into range range "{letter}:{letter}" of worksheet "Data" of wb '
            "shift shift to right\n"
            f'set value of range "{letter}1:{letter}{last}" of worksheet "Data" of wb to '
            f"{{{cells}}}\n")  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_source_change.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, case in enumerate(CASES):
        src, out = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx", CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes(_base(case))
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        try:
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\nset wb to active workbook\n'
                + _mac_change(case)
                + 'refresh table (pivot table 1 of worksheet "Pivot" of wb)\nend tell',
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
        f"# suite: {SUITE} (capture/pivot_source_change.py mac); Excel {excel_version()} for Mac, "
        "en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base (written by "
        "capture/pivot_source_change.py from a table Excel built) opened, Next with a header "
        "renamed copied over Data or a column inserted inside the source and its cells set, the "
        "pivot table refreshed through AppleScript (copy range, insert into range, value, refresh "
        "table), and an .xlsx copy saved",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
