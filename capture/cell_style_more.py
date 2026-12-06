"""Built-in cell styles by the object model, and on a workbook Excel made in the Aptos theme.

    uv run python -m capture.cell_style_more base                     # files/excel/aptos_base.xlsx
    uv run python -m capture.cell_style_more mac                      # captures/cell_style_more.tsv
    uv run python -m capture.cell_style_more write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.cell_style_more read JOB_DIR RESULT_DIR  # windows/cell_style_more.tsv

``base`` has Excel for Mac make a new workbook (its own theme and Normal font: Aptos, Aptos
Narrow 12), name its sheet ``Data``, put numbers in B2:C4 and save it
(``new_book.applescript``), written to ``tests/files/excel/aptos_base.xlsx`` with personal
fields stripped. Cases, each one style on B2 of a copy of a base, recorded as ``cell_styles``
records them: on the Mac, the themed styles (the accents and their tints), which System Events
did not reach in the gallery, by the object model (the range's ``style object``), and six
others by the object model, beside their gallery cases in ``cell_style_defs``, to compare the
routes; on both platforms, ``cell_style_defs``' styles of each kind on ``aptos_base.xlsx`` by the
gallery (Windows: key tips and arrows; the Mac: System Events) and its themed ones on the Mac by
the object model.
"""

from __future__ import annotations

import datetime
import re
import subprocess
from pathlib import Path

from capture import apply_job, cell_style_defs, cell_styles, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import OUTPUT, strip
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "cell_style_more"
COLUMNS = ["case", "kind", "index", "xml"]
APTOS = OUTPUT / "aptos_base.xlsx"
THEMED = [n for row in cell_style_defs.GRID[4:8] for n in row]
ROUTES = ["Good", "Note", "Heading 1", "Title", "Total", "Currency"]


def _aptos(path: Path) -> None:
    path.write_bytes(APTOS.read_bytes())


BASES = {**cell_style_defs.BASES, "excel aptos": _aptos}


def _windows_cases() -> dict[str, tuple[str, tuple[str, ...]]]:
    out: dict[str, tuple[str, tuple[str, ...]]] = {}
    for name in [*cell_style_defs.SOME, "20% - Accent2", "Accent6"]:
        out[f"excel aptos {name}"] = ("excel aptos", ("style", "B2", name))
    out["excel aptos Hyperlink"] = ("excel aptos", ("link", "B2"))
    return out


def _mac_cases() -> dict[str, tuple[str, tuple[str, ...]]]:
    out: dict[str, tuple[str, tuple[str, ...]]] = {}
    for name in THEMED:
        out[f"office {name} object"] = ("office", ("ostyle", "B2", name))
    for name in ROUTES:
        out[f"office {name} object"] = ("office", ("ostyle", "B2", name))
    for name in ("20% - Accent1", "Accent1"):
        out[f"arial {name} object"] = ("arial", ("ostyle", "B2", name))
    for case, (base, step) in _windows_cases().items():
        themed = len(step) > 2 and step[2] in THEMED
        out[case + (" object" if themed else "")] = (
            (base, ("ostyle", "B2", step[2])) if themed else (base, step)
        )
    return out


WINDOWS_CASES = _windows_cases()
MAC_CASES = _mac_cases()


def _steps() -> dict[str, list[dict[str, object]]]:
    return {c: [cell_style_defs._windows_step(s)] for c, (_, s) in WINDOWS_CASES.items()}


def base() -> Path:
    """``tests/files/excel/aptos_base.xlsx``, a new workbook as Excel for Mac makes it."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    out = CONTAINER / "xlio_aptos_base.xlsx"
    out.unlink(missing_ok=True)
    run = subprocess.run(["osascript", str(HERE / "new_book.applescript"), str(out)],
                         capture_output=True, text=True, check=False,
                         timeout=int(TIME_LIMIT))  # fmt: skip
    if run.returncode != 0 or not out.exists():
        raise SystemExit(f"Excel did not save the base: {run.stderr.strip()}")
    APTOS.write_bytes(strip(out.read_bytes()))
    out.unlink()
    return APTOS


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("cell_style_more: open a workbook Excel made in the Aptos theme, apply one "
               "cell style from Home > Cell Styles (keystrokes) or add a link, and save an "
               ".xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    return apply_job.write(job_id, out, purpose, _steps(), APTOS)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/cell_style_more.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/aptos_base.xlsx",
              "  per case, applies one cell style from Home > Cell Styles (keystrokes) or adds a",
              "  link, as capture/cell_style_more.py lists them, and saves an .xlsx"
              "  copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/cell_style_more.py", method, job, result, _steps(),
                          cell_styles.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/cell_style_more.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (base_name, step)) in enumerate(MAC_CASES.items()):
        src, out = CONTAINER / f"xlio_csmore_in{k}.xlsx", CONTAINER / f"xlio_csmore_out{k}.xlsx"
        BASES[base_name](src)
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
        f"# suite: {SUITE} (capture/cell_style_more.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/cell_style_more.py, one cell style applied by the object model (the range's "
        "style object) or from the ribbon's Home tab, Cell Styles, by System Events, or a link "
        "added (cell_styles.applescript), and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "base": (base, [], "have Excel for Mac make the Aptos base"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
