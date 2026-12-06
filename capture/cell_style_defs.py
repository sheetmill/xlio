"""The records Excel adds for each built-in cell style it applies, on three workbooks.

    uv run python -m capture.cell_style_defs mac                      # captures/cell_style_defs.tsv
    uv run python -m capture.cell_style_defs write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.cell_style_defs read JOB_DIR RESULT_DIR  # windows/cell_style_defs.tsv

``cell_styles``' routes (Home > Cell Styles as a person picks a style: Windows by key tips and
arrow keys, the Mac by System Events; the Hyperlink style by adding a link), one style per case,
applied to B2 of a copy of a base, recorded as ``cell_styles`` records them. Three bases, to learn
what each style takes from the workbook: ``office``, ``tests/files/excel/style_base.xlsx``
(Normal Calibri 11 in the theme's minor font, the Office 2007 theme); ``aptos``, XlsxWriter's
workbook with the theme of ``tests/files/excel/handmade.xlsx`` (Aptos) and Normal in Aptos Narrow
12, as Excel for Mac makes a new workbook; ``arial``, XlsxWriter's with Normal in Arial 10 outside
the theme's fonts. Every style of the gallery on ``office``; on the others, one of each kind.
"""

from __future__ import annotations

import datetime
import re
import subprocess
import zipfile
from collections.abc import Callable
from pathlib import Path

from capture import apply_job, cell_styles, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version
from capture.style_apply import BASE

SUITE = "cell_style_defs"
COLUMNS = ["case", "kind", "index", "xml"]
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "excel"
# The gallery as Excel lays it out, row by row (a row's styles reached from Normal by Down, then
# Right): capture cell_styles reached nine of them so.
GRID = [
    ["Normal", "Bad", "Good", "Neutral"],
    ["Calculation", "Check Cell", "Explanatory Text", "Input", "Linked Cell", "Note"],
    ["Output", "Warning Text"],
    ["Heading 1", "Heading 2", "Heading 3", "Heading 4", "Title", "Total"],
    [f"20% - Accent{k}" for k in range(1, 7)],
    [f"40% - Accent{k}" for k in range(1, 7)],
    [f"60% - Accent{k}" for k in range(1, 7)],
    [f"Accent{k}" for k in range(1, 7)],
    ["Comma", "Comma [0]", "Currency", "Currency [0]", "Percent"],
]
ARROWS = {name: ["down"] * r + ["right"] * c for r, row in enumerate(GRID)
          for c, name in enumerate(row)}  # fmt: skip
SOME = ["Bad", "Calculation", "Explanatory Text", "Note", "Heading 1", "Heading 4", "Title",
        "Total", "20% - Accent1", "Accent1", "Comma", "Currency", "Percent"]  # fmt: skip


def _aptos(path: Path) -> None:
    _xlsxwriter(path, '<font><sz val="12"/><color theme="1"/><name val="Aptos Narrow"/>'
                      '<family val="2"/><scheme val="minor"/></font>', theme=True)  # fmt: skip


def _arial(path: Path) -> None:
    _xlsxwriter(path, '<font><sz val="10"/><color theme="1"/><name val="Arial"/>'
                      '<family val="2"/></font>', theme=False)  # fmt: skip


def _xlsxwriter(path: Path, normal: str, *, theme: bool) -> None:
    """XlsxWriter's workbook (sheet ``Data``, numbers in B2:C4) with its Normal font replaced."""
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(1, 4):
        ws.write_row(r, 1, [r, r * 2])
    wb.close()
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    styles = parts["xl/styles.xml"].decode()
    styles = re.sub(r"<font>.*?</font>", normal, styles, count=1, flags=re.S)
    parts["xl/styles.xml"] = styles.encode()
    if theme:
        with zipfile.ZipFile(FILES / "handmade.xlsx") as z:
            parts["xl/theme/theme1.xml"] = z.read("xl/theme/theme1.xml")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def _office(path: Path) -> None:
    path.write_bytes(BASE.read_bytes())


BASES: dict[str, Callable[[Path], None]] = {"office": _office, "aptos": _aptos, "arial": _arial}


def _cases() -> dict[str, tuple[str, tuple[str, ...]]]:
    """case -> (base, step), the step as ``cell_styles`` takes it."""
    out: dict[str, tuple[str, tuple[str, ...]]] = {}
    for base in BASES:
        names = [n for row in GRID for n in row if n != "Normal"] if base == "office" else SOME
        for name in names:
            out[f"{base} {name}"] = (base, ("style", "B2", name))
        out[f"{base} Hyperlink"] = (base, ("link", "B2"))
    return out


CASES = _cases()


def _windows_step(step: tuple[str, ...]) -> dict[str, object]:
    if step[0] == "link":
        return {"op": "add_hyperlink", "range": "Data!B2", "address": cell_styles.URL}
    arrows: list[object] = []
    for key in ARROWS[step[2]]:
        arrows += [{"key": key}, {"wait": 0.5}]
    return cell_styles._gallery("B2", *arrows, {"key": "enter"}, {"wait": 2})


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [_windows_step(step)] for case, (_, step) in CASES.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("cell_style_defs: open a workbook, apply one cell style from Home > Cell Styles "
               "(keystrokes) or add a link, and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = {}
    for name, make in BASES.items():
        built[name] = out / f"cell_style_defs_{name}.xlsx"
        make(built[name])
    return apply_job.write(job_id, out, purpose, _steps(),
                           {case: built[b] for case, (b, _) in CASES.items()})  # fmt: skip


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/cell_style_defs.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base (built by",
              "  capture/cell_style_defs.py) per case, applies one cell style from Home > Cell",
              "  Styles (keystrokes) or adds a link, and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/cell_style_defs.py", method, job, result, _steps(),
                          cell_styles.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/cell_style_defs.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (base, step)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_csdef_in{k}.xlsx", CONTAINER / f"xlio_csdef_out{k}.xlsx"
        BASES[base](src)
        out.unlink(missing_ok=True)
        try:
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "cell_styles.applescript"), str(src), str(out),
                     *(*step, "")[:3]],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                stderr, code = run.stderr, run.returncode
            except subprocess.TimeoutExpired:
                stderr, code = f"error: no answer in {int(TIME_LIMIT)} s", 1
            if code != 0 or not out.exists():
                said = re.search(r"error: (.*)", stderr)
                error = _one_line(said[1] if said else stderr)
                print(case, "refused:", error, flush=True)
                lines.append("\t".join([case, "refused", "", error[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in cell_styles.records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/cell_style_defs.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/cell_style_defs.py, one cell style applied from the ribbon's Home tab, Cell "
        "Styles, by System Events, or a link added by AppleScript (cell_styles.applescript), "
        "and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
