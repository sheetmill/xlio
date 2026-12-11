"""How Excel writes sheets it adds, moves, hides, colors and selects, and names, on both platforms.

    uv run python -m capture.book_ops write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.book_ops read JOB_DIR RESULT_DIR  # .../windows/book_ops.tsv
    uv run python -m capture.book_ops mac                      # tests/captures/book_ops.tsv

Each case opens a copy of a base and saves it after its steps. The base is
``tests/files/excel/book_base.xlsx`` (``capture/book_apply.py``: sheets ``One``, ``Two``,
``Three``; ``Rate`` for the workbook, ``Local`` on ``Two`` and ``Three``, a print area on
``Three``) unless the case names another, built here by XlsxWriter: ``wide`` (sheet ``One`` with
rows 24 points high by default, ``Two`` active) and ``gaps`` (sheets ``Sheet1`` and ``Sheet3``).

On Windows the steps are the job format's (version 1, as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md)
``add_sheet``, ``move_sheet``, ``sheet_visibility``,
``tab_color``, ``defined_name``, ``select_sheets`` and ``view`` (:data:`WINDOWS_CASES`); on the
Mac, statements of Excel's AppleScript dictionary (``style_apply.applescript``; :data:`CASES`).
A case one platform cannot make is left out there: Excel's AppleScript has no command that selects
several sheets, and the job format's ``add_sheet`` names the sheet and sets no theme color; a name
the job format cannot carry (empty, or past 255 characters) is Mac only. A case Excel refuses is
recorded as ``refused``, with its error. Recorded per case: what ``capture/book_apply.py``
records.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from collections.abc import Mapping
from pathlib import Path

from capture import apply_job, cli
from capture.book_apply import BASE, COLUMNS, NAMES, records
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "book_ops"
WB = "active workbook"
Steps = list[dict[str, object]]


def _ws(name: str) -> str:
    return f'worksheet "{name}" of {WB}'


def _add(where: str, name: str | None = "Extra") -> str:
    props = f' with properties {{name:"{name}"}}' if name else ""
    return f"make new worksheet at {where}{props}"


def _named(name: str, refers: str, scope: str = WB) -> str:
    return (
        f'make new named item at {scope} with properties {{name:"{name}", references:"{refers}"}}'
    )


def _hide(sheet: str, state: str) -> str:
    return f"set visible of {_ws(sheet)} to sheet {state}"


def _w_add(name: str = "Extra", **where: str) -> dict[str, object]:
    return {"op": "add_sheet", "name": name, **where}


def _w_move(sheet: str, **where: str) -> dict[str, object]:
    return {"op": "move_sheet", "sheet": sheet, **where}


def _w_hide(sheet: str, visibility: str) -> dict[str, object]:
    return {"op": "sheet_visibility", "sheet": sheet, "visibility": visibility}


def _w_name(name: str, refers: str | None = None, sheet: str | None = None) -> dict[str, object]:
    step: dict[str, object] = {"op": "defined_name", "name": name}
    if sheet is not None:
        step["sheet"] = sheet
    if refers is None:
        step["delete"] = True
    else:
        step["refers_to"] = refers
    return step


def _w_view(sheet: str) -> dict[str, object]:
    return {"op": "view", "sheet": sheet}


RED = 255  # r + 256 g + 65536 b

# case -> (Windows steps or None, Mac statements or None)
PAIRS: dict[str, tuple[Steps | None, list[str] | None]] = {
    "base": ([], []),
    # Added sheets: where, and the place with no position given.
    "add end": ([_w_add(after="Three")], [_add(f"end of {WB}")]),
    "add first": ([_w_add(before="One")], [_add(f"beginning of {WB}")]),
    "add after first": ([_w_add(after="One")], [_add(f"after {_ws('One')}")]),
    "add unplaced": ([_w_add()], [_add(WB)]),
    "add after active": ([_w_view("Two"), _w_add(after="Two")],
                         [f"activate object {_ws('Two')}", _add(f"after {_ws('Two')}")]),
    "add unplaced active second": ([_w_view("Two"), _w_add()],
                                   [f"activate object {_ws('Two')}", _add(WB)]),
    "add two": ([_w_add(after="Three"), _w_add("Extra2", after="Extra")],
                [_add(f"end of {WB}"), _add(f"end of {WB}", "Extra2")]),
    "wide add end": ([_w_add(after="Two")], [_add(f"end of {WB}")]),
    "gaps add end": (None, [_add(f"end of {WB}", None)]),
    # Moved sheets.
    "move last to first": ([_w_move("Three", before="One")],
                           [f"move {_ws('Three')} to beginning of {WB}"]),
    "move first after second": ([_w_move("One", after="Two")],
                                [f"move {_ws('One')} to after {_ws('Two')}"]),
    "move active": ([_w_view("Two"), _w_move("Two", after="Three")],
                    [f"activate object {_ws('Two')}",
                     f"move {_ws('Two')} to after {_ws('Three')}"]),
    "move other past active": ([_w_view("Two"), _w_move("One", after="Three")],
                               [f"activate object {_ws('Two')}",
                                f"move {_ws('One')} to after {_ws('Three')}"]),
    # Visibility.
    "hide": ([_w_hide("Two", "hidden")], [_hide("Two", "hidden")]),
    "very hide": ([_w_hide("Two", "very_hidden")], [_hide("Two", "very hidden")]),
    "hide show": ([_w_hide("Two", "hidden"), _w_hide("Two", "visible")],
                  [_hide("Two", "hidden"), _hide("Two", "visible")]),
    "hide active": ([_w_hide("One", "hidden")], [_hide("One", "hidden")]),
    "hide last visible": (
        [_w_hide("Two", "hidden"), _w_hide("Three", "hidden"), _w_hide("One", "hidden")],
        [_hide("Two", "hidden"), _hide("Three", "hidden"), _hide("One", "hidden")],
    ),
    "hide selected": ([{"op": "select_sheets", "sheets": ["One", "Two"]},
                       _w_hide("Two", "hidden")], None),
    "name on hidden sheet": ([_w_hide("Two", "hidden"), _w_name("There", "=Two!$B$1", "Two")],
                             [_hide("Two", "hidden"), _named("There", "=Two!$B$1", _ws("Two"))]),
    # Tab colors.
    "tab color": ([{"op": "tab_color", "sheet": "Two", "color": RED}],
                  [f"set color of sheet tab of {_ws('Two')} to {{255, 0, 0}}"]),
    "tab color none": ([{"op": "tab_color", "sheet": "Two", "color": RED},
                        {"op": "tab_color", "sheet": "Two", "color": None}],
                       [f"set color of sheet tab of {_ws('Two')} to {{255, 0, 0}}",
                        f"set color index of sheet tab of {_ws('Two')} to color index none"]),
    "tab color active": ([{"op": "tab_color", "sheet": "One", "color": RED}],
                         [f"set color of sheet tab of {_ws('One')} to {{255, 0, 0}}"]),
    "tab color theme": (None, [
        f"set theme color of sheet tab of {_ws('Two')} to first accent theme color",
        f"set tint and shade of sheet tab of {_ws('Two')} to 0.4",
    ]),
    # Selected sheets (the job format only).
    "select one two": ([{"op": "select_sheets", "sheets": ["One", "Two"]}], None),
    "select two three": ([{"op": "select_sheets", "sheets": ["Two", "Three"]}], None),
    "select three two": ([{"op": "select_sheets", "sheets": ["Three", "Two"]}], None),
    "select then view": ([{"op": "select_sheets", "sheets": ["One", "Two"]}, _w_view("Three")],
                         None),
    # Names: added, changed (added again, as Names.Add does), deleted.
    "name add book": ([_w_name("Total", "=Two!$A$1:$A$3")], [_named("Total", "=Two!$A$1:$A$3")]),
    "name add sheet": ([_w_name("Here", "=One!$B$2", "One")],
                       [_named("Here", "=One!$B$2", _ws("One"))]),
    "name add constant": ([_w_name("Half", "=0.5")], [_named("Half", "=0.5")]),
    "name add formula": ([_w_name("Sum3", "=SUM(One!$A$1:$A$3)")],
                         [_named("Sum3", "=SUM(One!$A$1:$A$3)")]),
    "name change": ([_w_name("Rate", "=One!$B$1")], [_named("Rate", "=One!$B$1")]),
    "name change case": ([_w_name("RATE", "=One!$B$1")], [_named("RATE", "=One!$B$1")]),
    "name delete": ([_w_name("Rate")], [f'delete named item "Rate" of {WB}']),
    "name delete sheet": ([_w_name("Local", sheet="Two")],
                          [f'delete named item "Two!Local" of {WB}']),
    **{f"name {case}": ([_w_name(name, "=One!$A$1")] if 0 < len(name) <= 255 else None,
                        [_named(name, "=One!$A$1")])
       for case, name in NAMES.items()},
}  # fmt: skip

WINDOWS_CASES: dict[str, Steps] = {c: w for c, (w, _) in PAIRS.items() if w is not None}
CASES: dict[str, list[str]] = {c: m for c, (_, m) in PAIRS.items() if m is not None}


def _wide(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    one, two = wb.add_worksheet("One"), wb.add_worksheet("Two")
    one.set_default_row(24)
    one.write_column(0, 0, [1, 2, 3])
    two.write_column(0, 0, [2, 3, 4])
    two.activate()
    wb.close()


def _gaps(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    for name in ("Sheet1", "Sheet3"):
        wb.add_worksheet(name).write_number(0, 0, 1)
    wb.close()


BUILT = {"wide": _wide, "gaps": _gaps}


def bases(folder: Path) -> dict[str, Path]:
    """Each case's base: ``BASE``, or one built in ``folder`` for a case named after it."""
    built: dict[str, Path] = {}
    out = {}
    for case in PAIRS:
        kind = case.split()[0]
        if kind in BUILT and kind not in built:
            built[kind] = folder / f"book_ops_{kind}.xlsx"
            BUILT[kind](built[kind])
        out[case] = built.get(kind, BASE)
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("book_ops: open a workbook, add, move, hide, color or select sheets, or add, "
               "change or delete a name, and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = bases(out)
    cases = {c: WINDOWS_CASES[c] for c in WINDOWS_CASES}
    return apply_job.write(job_id, out, purpose, cases, {c: built[c] for c in cases})


def _parts(data: bytes) -> set[str]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return set(z.namelist())


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/book_ops.tsv`` and its job."""
    parts: Mapping[str, set[str]] = {
        case: _parts((job / "files" / f"case{k:02d}.xlsx").read_bytes())
        for k, case in enumerate(WINDOWS_CASES)
    }
    method = ["method: the job beside this file opens a copy of each case's base (the inputs",
              "  in its files/: tests/files/excel/book_base.xlsx, or one capture/book_ops.py",
              "  builds), runs the case's steps through the object model and saves an .xlsx",
              "  copy, read as capture/book_apply.py reads its saves"]  # fmt: skip
    return apply_job.read(SUITE, "capture/book_ops.py", method, job, result, WINDOWS_CASES,
                          records,
                          case_records=lambda c, data: records(data, parts[c]))  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/book_ops.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER)
    lines = []
    try:
        for k, (case, statements) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_ops_in{k}.xlsx", CONTAINER / f"xlio_ops_out{k}.xlsx"
            data = built[case].read_bytes()
            src.write_bytes(data)
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                     *statements],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                if run.returncode != 0 or not out.exists():
                    said = re.search(r"error: (.*)", run.stderr)
                    error = (said[1] if said else run.stderr).replace("\n", "\\n")[:200]
                    lines.append("\t".join([case, "refused", "", error]))
                else:
                    rows = records(out.read_bytes(), _parts(data))
                    lines += ["\t".join([case, *r]) for r in rows]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        for path in set(built.values()) - {BASE}:
            path.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/book_ops.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base (tests/files/excel/"
        "book_base.xlsx, or one capture/book_ops.py builds) opened, the case's statements run "
        "through AppleScript (style_apply.applescript) and the workbook saved; read as "
        "capture/book_apply.py reads its saves",
        "\t".join(COLUMNS),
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
