"""What Excel writes for sparklines it inserts through its Create Sparklines dialog.

    uv run python -m capture.sparkline_add mac                      # captures/sparkline_add.tsv
    uv run python -m capture.sparkline_add probe JOB_ID OUT_DIR     # each dialog opened, Escape
    uv run python -m capture.sparkline_add write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.sparkline_add read JOB_DIR RESULT_DIR  # windows/sparkline_add.tsv

A person's route on both platforms: the location range selected, then the dialog for the kind,
the data range typed into its first box, Return. On the Mac by System Events
(``sparkline_add.applescript``: the ribbon's Insert tab, Sparklines, Line, Column or Win/Loss;
and once by the menu's Insert > Sparklines..., whose dialog has no kind); on Windows by the
job format's ``press_keys`` (Insert's key tips: Alt, N, S, then L, O or W), version 1 as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
The bases are XlsxWriter's: sheet ``Data`` with numbers in B2:D5 (some negative) and a sheet
``Sales data`` with the same numbers; ``cf``, the same with a data bar over B2:B5 (a
conditional-format extension). Cases: each kind over G2:G5 from B2:D5; a second group (column over
H2:H5) after a line group; one location cell; the data on another sheet; a row of locations (B7:D7
from B2:D5); the line group on the ``cf`` base. Recorded per case: the ``Data`` sheet's root
element's opening tag, its ``dimension``, and its ``extLst`` whole.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "sparkline_add"
COLUMNS = ["case", "kind", "index", "xml"]
NUMBERS = [[3, -1, 4], [1, 5, -9], [-2, 6, 5], [3, 5, -8]]
KEYS = {"line": "l", "column": "o", "win_loss": "w"}
BUTTONS = {"line": "Line", "column": "Column", "win_loss": "Win/Loss", "menu": "Sparklines"}

# case -> (base, [(kind, location, data), ...])
CASES: dict[str, tuple[str, list[tuple[str, str, str]]]] = {
    "line": ("plain", [("line", "G2:G5", "B2:D5")]),
    "column": ("plain", [("column", "G2:G5", "B2:D5")]),
    "win loss": ("plain", [("win_loss", "G2:G5", "B2:D5")]),
    "second group": ("plain", [("line", "G2:G5", "B2:D5"), ("column", "H2:H5", "B2:D5")]),
    "one cell": ("plain", [("line", "G2", "B2:D2")]),
    "other sheet": ("plain", [("line", "G2:G5", "'Sales data'!B2:D5")]),
    "row of locations": ("plain", [("line", "B7:D7", "B2:D5")]),
    "beside cf": ("cf", [("line", "G2:G5", "B2:D5")]),
}
# The Mac's menu has one route of its own: Insert > Sparklines... (its dialog has no kind).
MAC_CASES = {**CASES, "menu": ("plain", [("menu", "G2:G5", "B2:D5")])}


def _book(path: Path, data_bar: bool) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    for name in ("Data", "Sales data"):
        ws = wb.add_worksheet(name)
        ws.write_row(0, 1, ["one", "two", "three"])
        for r, row in enumerate(NUMBERS, start=1):
            ws.write_string(r, 0, f"r{r}")
            ws.write_row(r, 1, row)
        if data_bar and name == "Data":
            ws.conditional_format("B2:B5", {"type": "data_bar", "data_bar_2010": True})
    wb.close()


BASES = {"plain": lambda p: _book(p, False), "cf": lambda p: _book(p, True)}


def records(data: bytes) -> list[list[str]]:
    """The ``Data`` sheet's opening tag, its ``dimension`` and its ``extLst`` whole."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    m = re.search(r"<worksheet\b[^>]*>", sheet)
    out.append(["sheet", "worksheet", m[0] if m else "absent"])
    m = re.search(r"<dimension\b[^>]*/>", sheet)
    out.append(["sheet", "dimension", m[0] if m else "absent"])
    m = re.search(r"<extLst>.*</extLst>", sheet, re.S)
    out.append(["sheet", "extLst", _one_line(m[0]) if m else "absent"])
    return out


def _keys(kind: str, data: str, *, escape: bool = False) -> list[object]:
    keys: list[object] = [{"key": "alt"}, {"wait": 1}, "n", {"wait": 1}, "s", {"wait": 1},
                          KEYS[kind], {"wait": 3}]  # fmt: skip
    if escape:
        return [*keys, {"key": "escape"}, {"wait": 2}]
    return [*keys, data, {"wait": 1}, {"key": "enter"}, {"wait": 3}]


def _steps(groups: list[tuple[str, str, str]], *, escape: bool = False) -> list[dict[str, object]]:
    return [{"op": "press_keys", "sheet": "Data", "select": f"Data!{location}",
             "keys": _keys(kind, data, escape=escape)}
            for kind, location, data in groups]  # fmt: skip


def _bases(out: Path) -> dict[str, Path]:
    built = {}
    for name, make in BASES.items():
        built[name] = out / f"sparkline_{name}.xlsx"
        make(built[name])
    return built


def windows_probe(job_id: str, out: Path) -> Path:
    """A job that opens each kind's dialog by its key tips and backs out with Escape."""
    purpose = ("sparkline_add probe: open the Create Sparklines dialog for each kind by "
               "Insert's key tips, picture it and press Escape; nothing saved is read")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    plain = _bases(out)["plain"]
    steps = {kind: _steps([(kind, "G2:G5", "")], escape=True) for kind in KEYS}
    return apply_job.write(job_id, out, purpose, steps, plain)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("sparkline_add: open a workbook, insert sparklines by the Create Sparklines "
               "dialog (keystrokes) and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = _bases(out)
    steps = {case: _steps(groups) for case, (_, groups) in CASES.items()}
    return apply_job.write(job_id, out, purpose, steps,
                           {case: built[b] for case, (b, _) in CASES.items()})  # fmt: skip


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/sparkline_add.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base (built by",
              "  capture/sparkline_add.py) per case, inserts sparklines through the Create",
              "  Sparklines dialog (keystrokes) and saves an .xlsx copy"]  # fmt: skip
    steps = {case: _steps(groups) for case, (_, groups) in CASES.items()}
    return apply_job.read(SUITE, "capture/sparkline_add.py", method, job, result, steps, records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/sparkline_add.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (base, groups)) in enumerate(MAC_CASES.items()):
        src, out = CONTAINER / f"xlio_spark_in{k}.xlsx", CONTAINER / f"xlio_spark_out{k}.xlsx"
        BASES[base](src)
        out.unlink(missing_ok=True)
        args = [part for kind, location, data in groups for part in (BUTTONS[kind], location, data)]
        try:
            run = subprocess.run(
                ["osascript", str(HERE / "sparkline_add.applescript"), str(src), str(out), *args],
                capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
            )  # fmt: skip
            if run.returncode != 0 or not out.exists():
                said = re.search(r"error: (.*)", run.stderr)
                error = _one_line(said[1] if said else run.stderr)
                print(case, "refused:", error, flush=True)
                lines.append("\t".join([case, "refused", "", error[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/sparkline_add.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/sparkline_add.py, sparklines inserted through Insert > Sparklines by "
        "keystrokes (sparkline_add.applescript), and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "probe": (windows_probe, ["job_id", "out:path"], "write the Windows probe job's folder"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
