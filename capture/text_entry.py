"""What Excel makes of a text entered into a cell, by three routes: typed, assigned and pasted.

    uv run python -m capture.text_entry cases                      # list the inputs
    uv run python -m capture.text_entry write ROUTE JOB_ID OUT_DIR  # a route's Windows job
    uv run python -m capture.text_entry read ROUTE JOB_DIR RESULT_DIR  # windows/entry_<route>.tsv
    uv run python -m capture.text_entry mac ROUTE                  # captures/entry_<route>.tsv

Routes (:data:`ROUTES`): ``keys`` types each input into its cell by keystrokes, in edit mode (a
line break by Alt+Enter, a tab pasted while editing), ending with Enter, but those with a currency
sign (:data:`CURRENCY`), which ``keys_currency`` types in a job of their own; ``script`` assigns it
as ``Range.Formula2`` does; ``paste`` pastes it at the cell outside edit mode, where tabs and line
breaks spread it over cells. Each input (:func:`inputs`) has a row of its own with two empty rows
below it, in a column formatted for its target (:data:`TARGETS`) with an empty column beside it, so
a paste that spreads cannot reach another input. The job (sheetmill's job format, version 1, as
listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md)
makes a new workbook, formats the columns,
enters every input and saves a copy, which is read for what each cell stores; the job's own result
gives each cell's ``Formula2``, value, number format and prefix character.

On the Mac (``mac``, routes ``keys`` and ``paste``), Excel for Mac makes the workbook the same
way through AppleScript; each input is typed through System Events in edit mode (a line break by
Control+Option+Return, a tab or a character a US keyboard does not type pasted while editing),
or put on the clipboard and pasted with Command+V outside edit mode, Excel frontmost and the
screen unlocked before every input, AutoComplete off. The saved copy is read for what each cell
stores (:data:`SAVED`), the same fields the Windows rows hold from their saved copies.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path

from capture import cli
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version

ROUTES = ("keys", "keys_currency", "script", "paste")
# target -> (column, number format or None)
TARGETS = {
    "general": ("A", None),
    "text": ("C", "@"),
    "fixed2": ("E", "0.00"),
    "date": ("G", "m/d/yyyy"),
    "percent": ("I", "0%"),
}
GENERAL = [
    # numbers
    "123", "-123", "(123)", "+5", "007", "  42  ", "0.1", ".5", "5.", "1,234", "1,234.5",
    "1,23", "1,2345", "12,34,56", "-1,234", "1,234-", "5-", "(1,234.50)", "1.5E3", "1.5e-3",
    "1e5", "1E+05", "1234567890123456789", "1 2", "1.2.3", "1_000", "0x1F",
    # currency and percent
    "$1,234.50", "-$5", "($5)", "$-5", "€5", "£5", "¥5", "5$", "50%", "12.5%", "%50", "50 %",
    "-50%", "1,000%",
    # fractions
    "1/2", "0 1/2", "1 1/2", "3/4", "10/3", "1 10/3", "-1 1/2", "1 1/0",
    # dates and times
    "1/2/2026", "1/2/26", "1/2/29", "1/2/30", "2026-01-02", "2026/1/2", "1-2-2026", "1.2.2026",
    "13/1/2026", "2/30/2026", "Jan 2", "2-Jan", "2-Jan-2026", "January 2, 2026", "Jan-26",
    "January 2026", "Jan", "2026", "2-1", "1/1/1900", "2/29/1900", "12/31/1899", "12/31/9999",
    "13:45", "1:45 PM", "1:45 pm", "1:45 p", "1:45:30", "1:45:30.5", "25:00", "12:00 AM", "0:30",
    "1:2", "1/2/2026 13:45", "1/2/2026 1:45 PM", "1:2:3:4",
    # logicals and errors
    "TRUE", "true", "False", "TRUE ", "#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!",
    "#NULL!", "#GETTING_DATA", "#SPILL!", "#CALC!", "#n/a",
    # text and formulas
    "abc", "'123", "'=A1", "''x", " abc", "12abc", "$", "-", "+", "=", "Inf", "NaN", "1/0",
    "a\nb", "a\tb", "=1+1", "=SUM(1,2)", "+1+1", "-1+1", "@abc", "=A1&\"x\"", "١٢٣",
    # texts that only edit mode can hold, or that typing and pasting may take apart
    '"abc"', "'007", "=A1:A3", 'say "hi"', '"x', "abc\n", "a\n\nb", '"a\tb"',
]  # fmt: skip
# The Mac's code for a built-in format, where it differs: the short date (14) shows as m/d/yy
# there, so setting it gives the column the built-in format, as the Windows job's m/d/yyyy does.
MAC_CODES = {"m/d/yyyy": "m/d/yy"}
FORMATTED = {
    "text": ["123", "1/2", "=1+1", "50%", "TRUE", "#N/A", "'x"],
    "fixed2": ["1/2", "50%", "$5", "1:45", "1.005", "1/2/2026", "12/25/2026"],
    "date": ["45000", "13:45", "1/2", "50%", "1/2/2026 13:45", "12/25/2026 13:45"],
    "percent": ["50", "0.5", "5%", "1/2", "50.5"],
}
# Not typed: Excel may answer these with its formula-error message box, which holds a typing job
# until a person closes it.
NOT_TYPED = {"=", "+", "-", "@abc"}
# Typed on Windows in a job of their own (route keys_currency), so that one of them stopping its
# job cannot hold the other inputs.
CURRENCY = {"€5", "£5", "¥5"}
SAVED = ("type", "value", "formula", "number_format", "quote_prefix", "wrap", "spread")
"""What a saved copy says of an input's cell, on both platforms (:func:`saved_fields`)."""
# Pasted only (keys of their own, after the others): a quoted field holding a line break, which
# a paste keeps in one cell.
PASTE_ONLY = ['"x\ny"', '"x\r\ny"']
FIELDS = ("formula2", "value2", "shown_format", "prefix", "filled")
"""What the Windows job reads of an input's cell while the workbook is open."""


@dataclass(frozen=True)
class Input:
    key: str
    target: str
    text: str
    ref: str


def inputs(route: str | None = None) -> list[Input]:
    """Every input, its target format and its cell; the paste route's own after the rest."""
    pairs = [("general", t) for t in GENERAL]
    pairs += [(target, t) for target, texts in FORMATTED.items() for t in texts]
    out = [
        Input(f"i{k:03d}", target, text, f"{TARGETS[target][0]}{2 + 3 * k}")
        for k, (target, text) in enumerate(pairs)
    ]
    if route == "paste":
        start = 2 + 3 * len(pairs)
        out += [Input(f"q{k:03d}", "general", text, f"A{start + 3 * k}")
                for k, text in enumerate(PASTE_ONLY)]  # fmt: skip
    return out


def escape(text: str) -> str:
    """A text for one TSV field: backslash, tab, line feed and return written as escapes."""
    return text.replace("\\", "\\\\").replace("\t", "\\t").replace("\n", "\\n").replace("\r", "\\r")


def _keys(text: str) -> list[object]:
    """``text`` as typed in edit mode: a line feed by Alt+Enter, a tab pasted, then Enter."""
    items: list[object] = []
    for part in re.split(r"(\n|\t)", text):
        if part == "\n":
            items.append({"key": "alt_enter"})
        elif part == "\t":
            items.append({"paste": "\t"})
        elif part:
            items.append(part)
    items.append({"key": "enter"})
    return items


def manifest(route: str, job_id: str) -> dict[str, object]:
    """The job for one route: a new workbook, its columns formatted, every input entered."""
    steps: list[dict[str, object]] = [{"op": "new_workbook"}]
    for column, code in TARGETS.values():
        if code is not None:
            steps.append({"op": "format", "range": f"{column}:{column}", "number_format": code})
    for item in inputs(route):
        if route.startswith("keys") and item.text in NOT_TYPED:
            continue
        if route.startswith("keys") and (item.text in CURRENCY) != (route == "keys_currency"):
            continue
        if route.startswith("keys"):
            steps.append({"op": "type_keys", "id": item.key, "range": item.ref,
                          "text": _keys(item.text)})  # fmt: skip
        elif route == "script":
            steps.append({"op": "set_text", "id": item.key, "range": item.ref,
                          "text": [[item.text]]})  # fmt: skip
        else:
            steps.append({"op": "paste_text", "id": item.key, "range": item.ref,
                          "text": item.text})  # fmt: skip
    steps.append({"op": "save_as", "name": f"entry_{route}.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": f"text entry, route {route}: texts entered into cells of a new workbook",
        "requires": REQUIRES,
        "limits": {"job_seconds": 1800, "step_seconds": 300},
        "audit": False,
        "workbooks": [{"steps": steps}],
    }


def windows_write(route: str, job_id: str, out: Path) -> Path:
    """A route's job folder (no input files: the workbook is new)."""
    if route not in ROUTES:
        sys.exit(f"route must be one of {ROUTES}")
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(route, job_id), indent=2) + "\n")
    return folder


def rows(result: dict[str, object], saved: bytes, route: str | None = None) -> list[str]:
    """Per input, the job's readings (:data:`FIELDS`) and the saved copy's (:data:`SAVED`)."""
    import xlio

    workbooks = result["workbooks"]
    assert isinstance(workbooks, list)
    steps = {s.get("id"): s for s in workbooks[0]["steps"]}
    lines = ["\t".join(["key", "target", "input", *FIELDS, *SAVED])]
    with xlio.open(io.BytesIO(saved)) as book:
        for item in inputs(route):
            step = steps.get(item.key)
            if step is None:  # not entered by this route
                continue
            if step.get("status") != "ok":
                status = str(step.get("status"))
                lines.append("\t".join([item.key, item.target, escape(item.text), status]))
                continue
            grid = step["result"]["cells"]
            first = grid[0][0]
            value = first["value2"]
            stored = value.get("v", value.get("repr", ""))  # a number's is its repr
            fields = [
                escape(first["formula2"]), escape(f"{value.get('t')}:{stored}"),
                escape(first["number_format"]), first["prefix"],
                str(sum(1 for row in grid for c in row if c["value2"].get("t") != "empty")),
            ]  # fmt: skip
            lines.append("\t".join([item.key, item.target, escape(item.text), *fields,
                                    *saved_fields(book, item)]))  # fmt: skip
    return lines


def windows_read(route: str, job: Path, result: Path) -> Path:
    """``tests/captures/windows/entry_<route>.tsv`` and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    saved = (result / "artifacts" / f"entry_{route}.xlsx").read_bytes()
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: entry_{route}",
        "# generator: capture/text_entry.py",
        "# method: the job beside this file makes a new workbook, formats its columns, enters",
        f"#   every input by route {route} and saves an .xlsx copy; per input, the job's",
        "#   readings (Formula2, Value2, NumberFormat, PrefixCharacter, the cells filled) and",
        "#   the copy's (the cell's type, quote prefix and wrapping)",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
    ]
    out = CAPTURES / "windows" / f"entry_{route}.tsv"
    write_capture(out, head + rows(outcome, saved, route))
    (out.parent / f"entry_{route}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


def saved_fields(book: object, item: Input) -> list[str]:
    """:data:`SAVED` for ``item`` from a saved copy (an open :class:`xlio.Workbook`)."""
    import xlio

    assert isinstance(book, xlio.Workbook)
    row, col = int(item.ref[1:]), ord(item.ref[0]) - 64
    block = f"{item.ref}:{chr(64 + col + 1)}{row + 2}"  # the input's cell, and where it spreads
    cells = {(c.row, c.column): c for c in book.sheets[0].cells(block)}
    cell = cells.get((row, col))
    spread = sum(1 for x in cells.values() if x.value is not None or x.formula is not None)
    fmt = book.styles.cell_formats[cell.style] if cell is not None else None
    return [
        "blank" if cell is None else str(cell.type),
        "" if cell is None or cell.value is None else escape(repr(cell.value)),
        "" if cell is None or cell.formula is None else escape(cell.formula.text or ""),
        "" if fmt is None else escape(fmt.number_format or str(fmt.number_format_id)),
        "" if fmt is None else str(int(fmt.quote_prefix)),
        "" if fmt is None or fmt.alignment is None else str(int(fmt.alignment.wrap_text)),
        str(spread),
    ]


def _osascript(script: str, language: str = "AppleScript") -> subprocess.CompletedProcess[str]:
    return subprocess.run(["osascript", "-l", language, "-e", script], capture_output=True,
                          text=True, timeout=60, check=False)  # fmt: skip


def _quoted(text: str) -> str:
    return '"' + text.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _stopped() -> str:
    """Why keys must not be sent now (the screen locked, Excel not frontmost), or ``""``."""
    js = ('ObjC.import("CoreGraphics"); var d = ObjC.deepUnwrap(ObjC.castRefToObject('
          "$.CGSessionCopyCurrentDictionary())); JSON.stringify(d || {})")  # fmt: skip
    if json.loads(_osascript(js, "JavaScript").stdout or "{}").get("CGSSessionScreenIsLocked"):
        return "the screen is locked"
    front = _osascript('tell application "System Events" to get name of first process '
                       "whose frontmost is true").stdout.strip()  # fmt: skip
    return "" if front == "Microsoft Excel" else f"the frontmost process is {front!r}"


def _key_lines(text: str) -> list[str]:
    """System Events lines typing ``text`` in edit mode, then Return."""
    lines: list[str] = []
    for part in re.split(r"(\n)", text):
        if part == "\n":
            lines.append("key code 36 using {control down, option down}")
            continue
        for run in re.split(r"([ -~]+)", part):
            if not run:
                continue
            if re.fullmatch(r"[ -~]+", run):
                lines.append(f"keystroke {_quoted(run)}")
            else:  # a tab or a character a US keyboard does not type: pasted while editing
                lines += [
                    f"set the clipboard to {_quoted(run)}",
                    'keystroke "v" using command down',
                ]
            lines.append("delay 0.05")
    return [*lines, "key code 36"]


def _enter(route: str, item: Input) -> str:
    """Enter ``item`` by ``route``; why the run must stop, or ``""``."""
    _osascript(f'tell application "Microsoft Excel"\nactivate\nselect range {_quoted(item.ref)} '
               "of active sheet\nend tell\ndelay 0.3")  # fmt: skip
    if why := _stopped():
        return why
    if route == "keys":
        lines = _key_lines(item.text)
    else:
        lines = [f"set the clipboard to {_quoted(item.text)}", 'keystroke "v" using command down']
    sent = _osascript('tell application "System Events"\n' + "\n".join(lines)
                      + "\nend tell\ndelay 0.5")  # fmt: skip
    return sent.stderr.strip()


def mac(route: str) -> Path:
    """The Mac capture, one route: ``tests/captures/entry_<route>.tsv``."""
    import xlio

    if route not in ("keys", "paste"):
        sys.exit("the Mac routes are keys and paste")
    refuse_open_workbooks()
    version = excel_version()
    items = [i for i in inputs(route) if not (route == "keys" and i.text in NOT_TYPED)]
    CONTAINER.mkdir(parents=True, exist_ok=True)
    copy = CONTAINER / f"xlio_entry_{route}.xlsx"
    copy.unlink(missing_ok=True)
    setup = ['tell application "Microsoft Excel"', "set display alerts to false",
             "set enable autocomplete to false", "activate", "make new workbook",
             "delay 1"]  # fmt: skip
    setup += [f'set number format of range "{column}:{column}" of active sheet to '
              f"{_quoted(MAC_CODES.get(code, code))}"
              for column, code in TARGETS.values() if code is not None]  # fmt: skip
    started, stopped = time.monotonic(), ""
    try:
        made = _osascript("\n".join([*setup, "end tell"]))
        if made.returncode:
            sys.exit(made.stderr.strip())
        for item in items:
            if why := _enter(route, item):
                stopped = f"{item.key}: {why}"
                break
        _osascript('tell application "Microsoft Excel" to save workbook as active workbook '
                   f"filename {_quoted(str(copy))} "
                   "file format workbook normal file format")  # fmt: skip
    finally:
        _osascript('tell application "Microsoft Excel"\nclose active workbook saving no\n'
                   "set display alerts to true\nend tell")  # fmt: skip
    if stopped:
        sys.exit(f"stopped at {stopped}")
    head = [
        f"# suite: entry_{route} (capture/text_entry.py mac {route}); "
        f"Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: a new workbook, its columns formatted, "
        f"each input entered by route {route} (System Events, AutoComplete off) in "
        f"{time.monotonic() - started:.0f} s and the workbook saved; per input, the saved copy's "
        "cell",
        "\t".join(["key", "target", "input", *SAVED]),
    ]
    with xlio.open(copy) as book:
        lines = [
            "\t".join([item.key, item.target, escape(item.text), *saved_fields(book, item)])
            for item in items
        ]
    copy.unlink(missing_ok=True)
    out = CAPTURES / f"entry_{route}.tsv"
    write_capture(out, head + lines)
    return out


def cases() -> None:
    for item in inputs():
        print(item.key, item.target, item.ref, json.dumps(item.text), sep="\t")
    print(f"{len(inputs())} inputs; {datetime.date.today()}")


if __name__ == "__main__":
    cli.main(__doc__, {
        "cases": (cases, [], "list the inputs"),
        "write": (windows_write, ["route", "job_id", "out:path"], "write a route's Windows job"),
        "read": (windows_read, ["route", "job:path", "result:path"], "read a route's result"),
        "mac": (mac, ["route"], "run the capture of one route in Excel for Mac"),
    })  # fmt: skip
