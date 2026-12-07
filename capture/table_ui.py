"""What Excel for Mac's Create Table dialog writes with "My table has headers" unchecked.

    uv run python -m capture.table_ui mac     # tests/captures/table_ui.tsv

A person's route, by keystrokes (``table_ui.applescript``; System Events needs Accessibility):
select the range, Command-T, leave or make "My table has headers" unchecked, Return, save. Four
cases on a base XlsxWriter builds (sheet ``Data``): ``numbers``, A1:C3 all numbers (the dialog
opens unchecked); ``text first``, a first row of texts above numbers in A1:C3 (the dialog opens
checked and the script unchecks it); ``default Medium2`` and ``default Light3``, ``text first``
with the workbook's default table style (``tableStyles defaultTableStyle``, which XlsxWriter sets
to ``TableStyleMedium9``) set otherwise. Recorded per case: the checkbox as the dialog opened, every
cell of A1:C6, the sheet's ``tableParts``, its dimension, and each table part whole.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from collections.abc import Callable
from pathlib import Path

from capture import cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "table_ui"
COLUMNS = ["case", "kind", "index", "xml"]
REFS = [f"{c}{r}" for r in range(1, 7) for c in "ABC"]


def _numbers(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(3):
        ws.write_row(r, 0, [r * 3 + c + 1 for c in range(3)])
    wb.close()


def _text_first(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.write_row(0, 0, ["One", "Two", "Three"])
    for r in range(1, 3):
        ws.write_row(r, 0, [r * 3 + c for c in range(3)])
    wb.close()


def _default(style: str) -> Callable[[Path], None]:
    """``_text_first`` with the workbook's default table style set to ``style``."""

    def make(path: Path) -> None:
        _text_first(path)
        with zipfile.ZipFile(path) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        styles = parts["xl/styles.xml"].decode()
        styles = re.sub(r'defaultTableStyle="[^"]*"', f'defaultTableStyle="{style}"', styles)
        parts["xl/styles.xml"] = styles.encode()
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for n, data in parts.items():
                z.writestr(n, data)

    return make


CASES = {
    "numbers": (_numbers, "A1:C3"),
    "text first": (_text_first, "A1:C3"),
    "default Medium2": (_default("TableStyleMedium2"), "A1:C3"),
    "default Light3": (_default("TableStyleLight3"), "A1:C3"),
}


def records(data: bytes) -> list[list[str]]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        out = []
        for ref in REFS:
            m = re.search(rf'<c r="{ref}"[^>]*?/>|<c r="{ref}"[^>]*?>.*?</c>', sheet, re.S)
            out.append(["cell", ref, m[0] if m else "absent"])
        for name in ("dimension", "tableParts"):
            m = re.search(rf"<{name}\b.*?</{name}>|<{name}\b[^>]*/>", sheet, re.S)
            out.append(["sheet", name, _one_line(m[0]) if m else "absent"])
        strings = (
            z.read("xl/sharedStrings.xml").decode()
            if "xl/sharedStrings.xml" in z.namelist()
            else ""
        )
        out.append(["part", "sharedStrings", _one_line(strings) or "absent"])
        for name in sorted(n for n in z.namelist() if n.startswith("xl/tables/")):
            out.append(["part", name, _one_line(z.read(name).decode())])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/table_ui.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (make, cells)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_table_in{k}.xlsx", CONTAINER / f"xlio_table_out{k}.xlsx"
        make(src)
        out.unlink(missing_ok=True)
        try:
            run = subprocess.run(
                ["osascript", str(HERE / "table_ui.applescript"), str(src), str(out), cells],
                capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
            )  # fmt: skip
            if run.returncode != 0 or not out.exists():
                said = re.search(r"error: (.*)", run.stderr)
                lines.append(
                    "\t".join(
                        [case, "refused", "", _one_line(said[1] if said else run.stderr)[:200]]
                    )
                )
            else:
                lines.append("\t".join([case, "dialog", "headers", run.stdout.strip()]))
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/table_ui.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/table_ui.py, a table made through the Create Table dialog by keystrokes "
        "(table_ui.applescript) with My table has headers unchecked, and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
