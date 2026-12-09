"""What Excel writes grouping a pivot table's dates and numbers, and refreshing the groups.

    uv run python -m capture.pivot_group mac                      # pivot_group.tsv, the kept files
    uv run python -m capture.pivot_group write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_group read JOB_DIR RESULT_DIR  # windows/pivot_group.tsv

Each case's base (sheet ``Data``: Date, Num, Amount; sheet ``Next``: the same with values moved
outside every group; sheet ``Pivot``) holds the pivot table ``PT`` at ``Pivot!A3``, the sum of
Amount by Date or by Num, made by ``xlio.edit.Sheet.add_pivot_table`` as Excel builds one
(``tests/test_pivot_create.py``). On the Mac, through AppleScript (Excel for Windows' object
model groups nothing the job format reaches), the field is grouped at its first item (``group``
of ``Pivot!A4``: dates by periods, a day step, fixed bounds; numbers by a step, fixed bounds;
three items grouped by hand), the grouped copy saved (kept stripped as
``tests/files/pivot_group/<case>.grouped.xlsx``), ``Next`` copied over ``Data``, the table
refreshed (``refresh table``) and a copy saved. On Windows the job opens each kept grouped
copy, copies ``Next`` over ``Data`` (``copy_range``), refreshes ``PT`` (``refresh_pivot``) and
saves a copy, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Recorded per case: the refreshed copy's pivot parts and sheet ``Pivot``'s cells, as
``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import strip
from capture.paths import write_capture
from capture.pivot_load import anonymous
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_group"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_group"
D = datetime.datetime
H = ["Date", "Num", "Amount"]
DATA = [H, [D(2023, 11, 20), 2.5, 10], [D(2024, 1, 5), 7, 20], [D(2024, 2, 29), 13.25, 30],
        [D(2024, 5, 1), 40, 40], [D(2024, 8, 20), 58.75, 50], [D(2024, 3, 31), 12.5, 60],
        [D(2024, 12, 31), 22.5, 70], [D(2025, 2, 14), 30, 80], [D(2024, 6, 15), 52.5, 90],
        [D(2024, 7, 4), 3, 100]]  # fmt: skip
NEXT = [r[:] for r in DATA]
NEXT[1][0], NEXT[2][1] = D(2022, 6, 1), 0.75  # each below every group's start
NEXT[5][0], NEXT[5][1] = D(2026, 1, 2), 75  # and above every group's end
REF = pivot_refresh._ref(DATA)
_YEARS = "{false, false, false, false, false, false, true}"
_DAYS = "{false, false, false, true, false, false, false}"
# case: (the row field, the AppleScript grouping it, with cellRef the field's first item)
CASES: dict[str, tuple[str, str]] = {
    "dates_ymq": ("Date", "group cellRef periods {false, false, false, false, true, true, true}"),
    "dates_7": (
        "Date",
        "group cellRef by 7 periods {false, false, false, true, false, false, false}",
    ),
    "dates_fixed": ("Date", f"group cellRef start 45000 end 45700 periods {_YEARS}"),
    "numbers_10": ("Num", "group cellRef by 10"),
    "numbers_fixed": ("Num", "group cellRef start 0 end 60 by 25"),
    "discrete": ("Num", 'group (range "A4:A6" of worksheet "Pivot" of wb)'),
}


def _book(path: Path, field: str) -> None:
    """The base: the data, and ``PT`` built by ``add_pivot_table``."""
    import xlsxwriter  # type: ignore[import-untyped]

    import xlio
    import xlio.edit
    from xlio.edit import PivotRefresh

    plain = path.with_suffix(".plain.xlsx")
    wb = xlsxwriter.Workbook(str(plain))
    date = wb.add_format({"num_format": "yyyy-mm-dd"})
    for name, rows in (("Data", DATA), ("Next", NEXT)):
        ws = wb.add_worksheet(name)
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                if isinstance(value, D):
                    ws.write_datetime(r, c, value, date)
                else:
                    ws.write(r, c, value)
    wb.add_worksheet("Pivot")
    wb.close()
    with xlio.open(plain) as book:
        cell = next(book["Data"].cells("A2"))
        date_format = book.styles.cell_formats[cell.style].number_format_id
    source: dict[str, list[Any]] = {h: [r[k] for r in DATA[1:]] for k, h in enumerate(H)}
    values = source[field]
    shared = list(dict.fromkeys(values))
    order = sorted(range(len(shared)), key=lambda k: shared[k])
    sums = [sum(a for v, a in zip(values, source["Amount"], strict=True) if v == shared[k])
            for k in order]  # fmt: skip
    refresh = PivotRefresh(
        source=source,
        items={field: [xlio.PivotItem("data", k, shared[k]) for k in order]},
        shared_items={field: shared},
        row_lines=[*[xlio.PivotLine("data", 0, (i,)) for i in range(len(order))],
                   xlio.PivotLine("grand", 0, ())],
        column_lines=[xlio.PivotLine("grand", 0, ())],
        values={**{(i, 0, 0): float(s) for i, s in enumerate(sums)},
                (len(order), 0, 0): float(sum(sums))},
        refreshed_by="user",
        number_formats={"Date": date_format, "Num": 0, "Amount": 0},
        refreshed=D(2026, 12, 8, 12),
    )  # fmt: skip
    with xlio.edit.open(plain) as package:
        package.sheet("Pivot").add_pivot_table(f"Data!{REF}", refresh, row=3, column=1,
                                               rows=[field], values=[("Amount", "sum")],
                                               name="PT")  # fmt: skip
        package.save(path)
    plain.unlink()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case, (field, _) in CASES.items():
        out[case] = folder / f"pivot_group_{case}.xlsx"
        _book(out[case], field)
    return out


def _run(script: str) -> str:
    done = _osascript(script)
    return _one_line(done.stderr)[:300] if done.returncode else ""


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_group.tsv`` and the kept grouped copies."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    FILES.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "pivot_group_bases")
    lines = []
    for k, (case, (_, call)) in enumerate(CASES.items()):
        src, grouped, out = (CONTAINER / f"xlio_group_{k}{s}.xlsx" for s in ("", "g", "r"))
        src.write_bytes(built[case].read_bytes())
        grouped.unlink(missing_ok=True)
        out.unlink(missing_ok=True)
        names = [_quoted(p.name) for p in (src, grouped, out)]
        try:
            why = _run(
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1"
            )
            why = why or _run(
                'tell application "Microsoft Excel"\nset wb to active workbook\n'
                'set cellRef to range "A4" of worksheet "Pivot" of wb\n'
                f"{call}\nsave workbook as wb filename {_quoted(str(grouped))} file format "
                "workbook normal file format\nend tell"
            )
            why = why or _run(
                'tell application "Microsoft Excel"\nset wb to active workbook\n'
                f'copy range range {_quoted(REF)} of worksheet "Next" of wb '
                'destination range "A1" of worksheet "Data" of wb\n'
                'refresh table (pivot table 1 of worksheet "Pivot" of wb)\n'
                f"save workbook as wb filename {_quoted(str(out))} file format "
                "workbook normal file format\nend tell"
            )
            if why or not out.exists() or not grouped.exists():
                lines.append("\t".join([case, "refused", "", why or "no copy"]))
            else:
                kept = strip(anonymous(grouped.read_bytes()))
                (FILES / f"{case}.grouped.xlsx").write_bytes(kept)
                lines += ["\t".join([case, *r]) for r in pivot_refresh.records(out.read_bytes())]
        finally:
            _run('tell application "Microsoft Excel"\n'
                 + "".join(f"if exists workbook {n} then close workbook {n} saving no\n"
                           for n in names)
                 + "set display alerts to true\nend tell")  # fmt: skip
            for p in (src, grouped, out):
                p.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/pivot_group.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base (built by "
        "capture/pivot_group.py) opened, its pivot field grouped through AppleScript (group), the "
        "grouped copy saved (kept as tests/files/pivot_group/<case>.grouped.xlsx), the changed "
        "source copied over the pivot's source and the pivot table refreshed (copy range, "
        "refresh table), and an .xlsx copy saved",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder: the kept grouped copies, refreshed."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table groups dates or numbers, copy a changed "
        "source over the pivot's source, refresh the pivot table and save an .xlsx copy"
    )
    kept = {case: FILES / f"{case}.grouped.xlsx" for case in CASES}
    return apply_job.write(job_id, out, purpose, _steps(), kept)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_group.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each case's grouped copy, kept from the Mac",
        "  capture (tests/files/pivot_group/<case>.grouped.xlsx), copies a changed source over",
        "  the pivot's source, refreshes the pivot table (copy_range, refresh_pivot) and saves",
        "  an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_group.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
