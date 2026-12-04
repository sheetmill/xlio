"""What Excel makes of a text entered into a cell, by three routes: typed, assigned and pasted.

    uv run python -m capture.text_entry cases                      # list the inputs
    uv run python -m capture.text_entry write ROUTE JOB_ID OUT_DIR  # a route's Windows job
    uv run python -m capture.text_entry read ROUTE JOB_DIR RESULT_DIR  # windows/entry_<route>.tsv

Routes (:data:`ROUTES`): ``keys`` types each input into its cell by keystrokes, in edit mode (a
line break by Alt+Enter, a tab pasted while editing), ending with Enter; ``script`` assigns it as
``Range.Formula2`` does; ``paste`` pastes it at the cell outside edit mode, where tabs and line
breaks spread it over cells. Each input (:func:`inputs`) has a row of its own with two empty rows
below it, in a column formatted for its target (:data:`TARGETS`) with an empty column beside it,
so a paste that spreads cannot reach another input. The job makes a new workbook, formats the
columns, enters every input and saves a copy, which is read for what each cell stores; the job's
own result gives each cell's ``Formula2``, value, number format and prefix character.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path

from capture import cli
from capture.csv_job import REQUIRES
from capture.paths import write_capture
from capture.probe import CAPTURES

ROUTES = ("keys", "script", "paste")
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
FORMATTED = {
    "text": ["123", "1/2", "=1+1", "50%", "TRUE", "#N/A", "'x"],
    "fixed2": ["1/2", "50%", "$5", "1:45", "1.005", "1/2/2026", "12/25/2026"],
    "date": ["45000", "13:45", "1/2", "50%", "1/2/2026 13:45", "12/25/2026 13:45"],
    "percent": ["50", "0.5", "5%", "1/2", "50.5"],
}
# Not typed: Excel may answer these with its formula-error message box, which holds a typing job
# until a person closes it.
NOT_TYPED = {"=", "+", "-", "@abc"}
FIELDS = ("formula2", "value", "number_format", "prefix", "type", "quote_prefix", "wrap", "spread")


@dataclass(frozen=True)
class Input:
    key: str
    target: str
    text: str
    ref: str


def inputs() -> list[Input]:
    """Every input, its target format and its cell."""
    pairs = [("general", t) for t in GENERAL]
    pairs += [(target, t) for target, texts in FORMATTED.items() for t in texts]
    return [
        Input(f"i{k:03d}", target, text, f"{TARGETS[target][0]}{2 + 3 * k}")
        for k, (target, text) in enumerate(pairs)
    ]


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
    for item in inputs():
        if route == "keys" and item.text in NOT_TYPED:
            continue
        if route == "keys":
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


def rows(result: dict[str, object], saved: bytes) -> list[str]:
    """Per input, what Excel stored: the job's own readings and the saved copy's."""
    import xlio

    workbooks = result["workbooks"]
    assert isinstance(workbooks, list)
    steps = {s.get("id"): s for s in workbooks[0]["steps"]}
    lines = ["\t".join(["key", "target", "input", *FIELDS])]
    with xlio.open(io.BytesIO(saved)) as book:
        styles = book.styles
        cells = {(c.row, c.column): c for c in book.sheets[0].cells()}
        for item in inputs():
            step = steps.get(item.key)
            if step is None or step.get("status") != "ok":
                status = "absent" if step is None else str(step.get("status"))
                lines.append("\t".join([item.key, item.target, escape(item.text), status]))
                continue
            grid = step["result"]["cells"]
            first = grid[0][0]
            spread = sum(1 for row in grid for c in row if c["value2"].get("t") != "empty")
            cell = cells.get((int(item.ref[1:]), ord(item.ref[0]) - 64))
            fmt = styles.cell_formats[cell.style] if cell is not None else None
            value = first["value2"]
            stored = value.get("v", value.get("repr", ""))  # a number's is its repr
            fields = [
                escape(first["formula2"]),
                escape(f"{value.get('t')}:{stored}"),
                escape(first["number_format"]), first["prefix"],
                "blank" if cell is None else str(cell.type),
                "" if fmt is None else str(int(fmt.quote_prefix)),
                "" if fmt is None or fmt.alignment is None else str(int(fmt.alignment.wrap_text)),
                str(spread),
            ]  # fmt: skip
            lines.append("\t".join([item.key, item.target, escape(item.text), *fields]))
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
    write_capture(out, head + rows(outcome, saved))
    (out.parent / f"entry_{route}.job.json").write_bytes((job / "job.json").read_bytes())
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
    })  # fmt: skip
