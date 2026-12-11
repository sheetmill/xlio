"""What Excel writes in a table's part when a formula typed into a table column fills it.

    uv run python -m capture.table_calc mac                      # captures/table_calc.tsv
    uv run python -m capture.table_calc write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.table_calc read JOB_DIR RESULT_DIR  # windows/table_calc.tsv

Each case's base (XlsxWriter's, sheet ``Data``) holds one table at B2:E7 (``Item``, ``Qty``,
``Price``, ``Total``; a header row, five data rows, ``Total`` empty; with a total row, B2:E8), and
each case types formulas into its cells and clears cells, as a person does with Excel's option to
fill formulas in tables on (its default): typed in edit mode and entered with Enter (Return), and
cleared with Delete (forward delete on the Mac) over a selected range. On Windows by the job
format's ``type_keys`` and ``press_keys``, as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
on the Mac by System Events, Excel frontmost and the screen unlocked before every entry,
AutoComplete off. Cases (:data:`CASES`): an A1 formula typed into the empty column's first data
row, a structured one, an A1 one typed into a later row; a second, different formula typed into
the filled column; the filled column's data cells cleared, one of them cleared; a table with a
total row (``Total`` summed); a column whose cells carry a number format (``dataDxfId``); a
formula typed into a column holding values. Recorded per case: the table part whole, the cells of
B2:E8 as the sheet holds them, and ``styles.xml``'s ``dxfs``.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _key_lines, _osascript, _quoted, _stopped

SUITE = "table_calc"
COLUMNS = ["case", "kind", "index", "xml"]
HEADER = ["Item", "Qty", "Price", "Total"]
ROWS = [["a", 1, 2.5], ["b", 2, 3.5], ["c", 3, 4.5], ["d", 4, 5.5], ["e", 5, 6.5]]
REFS = [f"{c}{r}" for r in range(2, 9) for c in "BCDE"]
# An action: ("type", cell, formula) or ("clear", range, "").
Action = tuple[str, str, str]
TYPED_A1: Action = ("type", "E3", "=C3*D3")
# case -> (base options: "totals", "format"; actions in order)
CASES: dict[str, tuple[tuple[str, ...], list[Action]]] = {
    "a1": ((), [TYPED_A1]),
    "structured": ((), [("type", "E3", "=[@Qty]*[@Price]")]),
    "later row": ((), [("type", "E5", "=C5*D5")]),
    "replaced": ((), [TYPED_A1, ("type", "E4", "=C4+D4")]),
    "cleared": ((), [TYPED_A1, ("clear", "E3:E7", "")]),
    "one cleared": ((), [TYPED_A1, ("clear", "E4", "")]),
    "total row": (("totals",), [TYPED_A1]),
    "formatted": (("format",), [TYPED_A1]),
    "values column": ((), [("type", "D3", "=C3*2")]),
}


def _book(path: Path, options: tuple[str, ...]) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    columns: list[dict[str, Any]] = [{"header": h} for h in HEADER]
    table: dict[str, Any] = {"data": [list(r) for r in ROWS], "columns": columns}
    if "format" in options:
        columns[3]["format"] = wb.add_format({"num_format": "0.00"})
    if "totals" in options:
        table["total_row"] = True
        columns[0]["total_string"] = "Total"
        columns[3]["total_function"] = "sum"
    ws.add_table(f"B2:E{8 if 'totals' in options else 7}", table)
    for option in options:  # "E5 0.00", "E5 bold 0.00", "E5 9": a cell's own format
        if " " in option and not option.startswith("xlio "):
            ref, *spec = option.split()
            code = spec[-1]  # digits: a built-in format's id
            fmt: dict[str, Any] = {"num_format": int(code) if code.isdigit() else code}
            if "bold" in spec:
                fmt["bold"] = True
            ws.write_blank(ref, None, wb.add_format(fmt))
    wb.close()
    for option in options:  # "xlio a1", "xlio structured": Total made calculated by xlio
        if option.startswith("xlio "):
            _calculated(path, option.split()[1] == "structured")


def _calculated(path: Path, structured: bool) -> None:
    """``path`` written again by ``xlio.patch``, ``Total`` a calculated column."""
    import xlio

    plain = "Table1[[#This Row],[Qty]]*Table1[[#This Row],[Price]]"
    cells = {
        (r, 5): xlio.CellEdit(plain if structured else f"C{r}*D{r}", None) for r in range(3, 8)
    }
    column = xlio.CalculatedColumn(plain if structured else "C3*D3")
    copy = path.with_name(path.stem + "_calc.xlsx")
    xlio.patch(path, copy, cells={"Data": cells}, calculated_formulas={"Table1": {"Total": column}})
    copy.replace(path)


def records(data: bytes) -> list[list[str]]:
    """The table part whole, the cells of B2:E8, and the styles' ``dxfs``."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        styles = z.read("xl/styles.xml").decode()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        tables = {n: z.read(n).decode() for n in names if n.startswith("xl/tables/")}
    out = []
    for name, xml in sorted(tables.items()):
        out.append(["part", name, _one_line(xml)])
    for ref in REFS:
        c = re.search(rf'<c r="{ref}"(?:[^>]*/>|[^>]*>.*?</c>)', sheet, re.S)
        out.append(["cell", ref, _one_line(c[0]) if c else "absent"])
    m = re.search(r"<dxfs\b[^>]*/>|<dxfs\b.*?</dxfs>", styles, re.S)
    out.append(["styles", "dxfs", _one_line(m[0]) if m else "absent"])
    return out


def _step(action: Action) -> dict[str, object]:
    kind, ref, formula = action
    if kind == "type":
        return {"op": "type_keys", "range": f"Data!{ref}", "text": [formula, {"key": "enter"}]}
    return {"op": "press_keys", "sheet": "Data", "select": f"Data!{ref}",
            "keys": [{"key": "delete"}]}  # fmt: skip


Cases = dict[str, tuple[tuple[str, ...], list[Action]]]
Records = Callable[[bytes], list[list[str]]]


def _steps(cases: Cases) -> dict[str, list[dict[str, object]]]:
    return {case: [_step(a) for a in actions] for case, (_, actions) in cases.items()}


def windows_write(job_id: str, out: Path, suite: str = SUITE, cases: Cases = CASES) -> Path:
    """The Windows job's folder."""
    purpose = (f"{suite}: open a workbook holding a table, type formulas into its cells "
               "(keystrokes) or clear cells (Delete), and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = {}
    for k, (case, (options, _)) in enumerate(cases.items()):
        built[case] = out / f"{suite}_{k}.xlsx"
        _book(built[case], options)
    return apply_job.write(job_id, out, purpose, _steps(cases), built)


def windows_read(
    job: Path,
    result: Path,
    suite: str = SUITE,
    cases: Cases = CASES,
    records: Records = records,
    generator: str = "capture/table_calc.py",
) -> Path:
    """``tests/captures/windows/<suite>.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              f"  {generator}), types formulas into the table's cells (keystrokes) or",
              "  clears cells (Delete) and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(suite, generator, method, job, result, _steps(cases), records)


def _act(action: Action) -> str:
    """Do ``action`` in the active sheet; why the run must stop, or ``""``."""
    kind, ref, formula = action
    _osascript(f'tell application "Microsoft Excel"\nactivate\nselect range {_quoted(ref)} '
               "of active sheet\nend tell\ndelay 0.5")  # fmt: skip
    if why := _stopped():
        return why
    lines = _key_lines(formula) if kind == "type" else ["key code 117"]
    sent = _osascript('tell application "System Events"\n' + "\n".join(lines)
                      + "\nend tell\ndelay 1")  # fmt: skip
    return sent.stderr.strip()


def _case(src: Path, out: Path, actions: list[Action]) -> str:
    """Open ``src``, do ``actions``, save ``out``; why it stopped, or ``""``."""
    name, copy = _quoted(src.name), _quoted(out.name)
    try:
        opened = _osascript(
            'tell application "Microsoft Excel"\nset display alerts to false\n'
            f"open workbook workbook file name {_quoted(str(src))}\n"
            'activate object worksheet "Data" of active workbook\nactivate\nend tell\ndelay 1'
        )
        if opened.returncode:
            return _one_line(opened.stderr)
        for action in actions:
            if why := _act(action):
                return why
        saved = _osascript('tell application "Microsoft Excel" to save workbook as active '
                           f"workbook filename {_quoted(str(out))} "
                           "file format workbook normal file format")  # fmt: skip
        return _one_line(saved.stderr) if saved.returncode else ""
    finally:
        _osascript('tell application "Microsoft Excel"\n'
                   f"if exists workbook {name} then close workbook {name} saving no\n"
                   f"if exists workbook {copy} then close workbook {copy} saving no\n"
                   "set display alerts to true\nend tell")  # fmt: skip


def mac(
    suite: str = SUITE,
    cases: Cases = CASES,
    records: Records = records,
    generator: str = "capture/table_calc.py",
) -> Path:
    """The Mac capture: ``tests/captures/<suite>.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    before = _osascript('tell application "Microsoft Excel" to get enable autocomplete')
    _osascript('tell application "Microsoft Excel" to set enable autocomplete to false')
    lines = []
    try:
        for k, (case, (options, actions)) in enumerate(cases.items()):
            src, out = CONTAINER / f"xlio_calc_in{k}.xlsx", CONTAINER / f"xlio_calc_out{k}.xlsx"
            _book(src, options)
            out.unlink(missing_ok=True)
            try:
                why = _case(src, out, actions)
                if why or not out.exists():
                    lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
                else:
                    lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        restore = "false" if before.stdout.strip() == "false" else "true"
        _osascript(f'tell application "Microsoft Excel" to set enable autocomplete to {restore}')
    head = [
        f"# suite: {suite} ({generator} mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        f"{generator}, formulas typed into its cells and cells cleared (forward "
        "delete) by System Events, AutoComplete off, and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
