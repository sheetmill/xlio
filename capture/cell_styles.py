"""What Excel writes when it applies a named cell style, or adds a link that applies one.

    uv run python -m capture.cell_styles mac                      # captures/cell_styles.tsv
    uv run python -m capture.cell_styles probe JOB_ID OUT_DIR     # the gallery opened, Escape
    uv run python -m capture.cell_styles write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.cell_styles read JOB_DIR RESULT_DIR  # windows/cell_styles.tsv

Each case opens a copy of ``tests/files/excel/style_base.xlsx`` (sheet ``Data``: A1 4.5 in
``#,##0.0``, A2 bold text, A3 1 on a yellow fill, B2:C4 numbers) and saves it after its steps:
a link added to a cell (Windows: the job format's ``add_hyperlink``, ``Hyperlinks.Add``; the
Mac: AppleScript's ``make new hyperlink``), which gives it the Hyperlink style; or a style
from Home > Cell Styles, as a person picks one. On Windows by the job format's ``press_keys``
(version 1 as listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md):
Home's key tips, Alt, H, J, open the gallery with Normal selected, the arrow keys of
:data:`ARROWS` reach the style, Enter applies it. On the Mac by System Events
(``cell_styles.applescript``): the ribbon's Home tab, Cell Styles, the style's item. Recorded
per case: every record of ``styles.xml`` (number formats, fonts, fills, borders, the named
styles' formats, the cell formats, ``cellStyles``, ``dxfs``) and the ``s`` of A1:C4.

The probe opens the gallery and the New Cell Style dialog (Alt, H, J, N), pictured, and backs
out with Escape; nothing saved is read.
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
from capture.style_apply import BASE

SUITE = "cell_styles"
COLUMNS = ["case", "kind", "index", "xml"]
LISTS = {"numFmts": "numFmt", "fonts": "font", "fills": "fill", "borders": "border",
         "cellStyleXfs": "xf", "cellXfs": "xf", "cellStyles": "cellStyle",
         "dxfs": "dxf"}  # fmt: skip
REFS = [f"{c}{r}" for r in range(1, 5) for c in "ABC"]
URL = "https://example.com/a"
# The gallery's grid as Excel for Windows lays it out for the base's theme, from Normal.
ARROWS: dict[str, list[str]] = {
    "Normal": [],
    "Good": ["right", "right"],
    "Note": ["down", *["right"] * 5],
    "Heading 1": ["down"] * 3,
    "Title": [*["down"] * 3, *["right"] * 4],
    "20% - Accent1": ["down"] * 4,
    "Comma [0]": [*["down"] * 8, "right"],
    "Currency": [*["down"] * 8, "right", "right"],
    "Percent": [*["down"] * 8, *["right"] * 4],
}

# case -> steps: ("link", cell), ("style", cell, name), ("border", cell)
Step = tuple[str, ...]
CASES: dict[str, list[Step]] = {
    "link plain": [("link", "B2")],
    "link number format": [("link", "A1")],
    "link bold": [("link", "A2")],
    "link fill": [("link", "A3")],
    "link border": [("border", "C3"), ("link", "C3")],
    "good": [("style", "B2", "Good")],
    "note": [("style", "B2", "Note")],
    "heading 1": [("style", "B2", "Heading 1")],
    "title": [("style", "B2", "Title")],
    "accent1 20": [("style", "B2", "20% - Accent1")],
    "comma 0": [("style", "B2", "Comma [0]")],
    "currency": [("style", "B2", "Currency")],
    "percent": [("style", "B2", "Percent")],
    "good on bold": [("style", "A2", "Good")],
    "good on fill": [("style", "A3", "Good")],
    "heading 1 on fill": [("style", "A3", "Heading 1")],
    "currency on number format": [("style", "A1", "Currency")],
    "two styles": [("style", "B2", "Good"), ("style", "C2", "Title")],
    "normal on bold": [("style", "A2", "Normal")],
    "link then good": [("link", "B2"), ("style", "C2", "Good")],
}


def records(data: bytes) -> list[list[str]]:
    """Every record of ``styles.xml`` and the ``s`` of A1:C4."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for name, tag in LISTS.items():
        m = re.search(rf"<{name}\b([^>]*?)(/>|>(.*?)</{name}>)", styles, re.S)
        if m is None:
            out.append(["count", name, "absent"])
            continue
        out.append(["list", name, _one_line(m[1].strip())])
        found = re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", m[3] or "", re.S)
        out += [[tag, f"{name} {k}", _one_line(xml)] for k, xml in enumerate(found)]
    for ref in REFS:
        c = re.search(rf'<c r="{ref}"([^>]*)', sheet)
        s = re.search(r'\bs="(\d+)"', c[1]) if c else None
        out.append(["cell", ref, s[1] if s else ("" if c else "absent")])
    return out


def _gallery(cell: str, *tail: object) -> dict[str, object]:
    keys: list[object] = [{"key": "alt"}, {"wait": 1}, "h", {"wait": 1}, "j", {"wait": 3}, *tail]
    return {"op": "press_keys", "sheet": "Data", "select": f"Data!{cell}", "keys": keys}


def _windows_step(step: Step) -> dict[str, object]:
    if step[0] == "link":
        return {"op": "add_hyperlink", "range": f"Data!{step[1]}", "address": URL}
    if step[0] == "border":
        return {"op": "format", "range": f"Data!{step[1]}",
                "borders": {"bottom": {"line_style": 1, "weight": 2}}}  # fmt: skip
    arrows: list[object] = []
    for key in ARROWS[step[2]]:
        arrows += [{"key": key}, {"wait": 0.5}]
    return _gallery(step[1], *arrows, {"key": "enter"}, {"wait": 2})


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [_windows_step(s) for s in steps] for case, steps in CASES.items()}


def windows_probe(job_id: str, out: Path) -> Path:
    """A job that opens the Cell Styles gallery and the New Cell Style dialog, then Escape."""
    purpose = ("cell_styles probe: open Home > Cell Styles and New Cell Style by key tips, "
               "picture them and press Escape; nothing saved is read")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    escape: list[object] = [{"key": "escape"}, {"wait": 1}] * 3
    steps = {"gallery": [_gallery("B2", *escape)],
             "new style": [_gallery("B2", "n", {"wait": 3}, *escape)]}  # fmt: skip
    return apply_job.write(job_id, out, purpose, steps, BASE)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("cell_styles: open a workbook, add links (Hyperlinks.Add) or apply cell styles "
               "from Home > Cell Styles (keystrokes) and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    return apply_job.write(job_id, out, purpose, _steps(), BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/cell_styles.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base",
              "  tests/files/excel/style_base.xlsx per case, adds links (Hyperlinks.Add) or",
              "  applies cell styles from Home > Cell Styles (keystrokes), as",
              "  capture/cell_styles.py lists them, and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/cell_styles.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/cell_styles.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, steps) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_cstyle_in{k}.xlsx", CONTAINER / f"xlio_cstyle_out{k}.xlsx"
        src.write_bytes(BASE.read_bytes())
        out.unlink(missing_ok=True)
        args = [part for step in steps for part in (*step, "")[:3]]
        try:
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "cell_styles.applescript"), str(src), str(out),
                     *args],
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
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/cell_styles.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: tests/files/excel/style_base.xlsx copied "
        "per case, links added by AppleScript and cell styles applied from the ribbon's Home tab, "
        "Cell Styles, by System Events (cell_styles.applescript), and the workbook saved",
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
