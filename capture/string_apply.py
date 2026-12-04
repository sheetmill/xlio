"""How Excel writes text it is given into the shared-strings part, then saves.

    uv run python -m capture.string_apply mac    # tests/captures/string_apply.tsv, the base fixture

XlsxWriter builds a base workbook (sheet ``Data``: ``alpha`` in A1 and A2, a rich string in A3,
`` spaced`` in A4, 1 in A5, ``beta`` in A6); Excel opens it and saves a copy, kept as
``tests/files/excel/string_base.xlsx``. Each case (:data:`CASES`) opens a copy of that file, sets
cells' values through AppleScript (``style_apply.applescript``) and saves it: a new text, the
same new text twice, a text the part holds (in its case and in another), the plain text of the
rich string, the last use of a string and one of two uses overwritten by a number, a string
overwritten by a new text, leading space, a line break, and characters XML escapes. Recorded per
case: the shared-strings part's ``count`` and ``uniqueCount``, each ``<si>`` as written in order,
every cell of A1:B6 as written, and whether the part, its relationship and its content type are
there.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from pathlib import Path

from capture import cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import OUTPUT, strip
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version, save_copy

SUITE = "string_apply"
BASE = OUTPUT / "string_base.xlsx"
COLUMNS = ["case", "kind", "index", "xml"]
REFS = [f"{c}{r}" for r in range(1, 7) for c in "AB"]


def _set(ref: str, value: str) -> str:
    return f'set value of range "{ref}" of active sheet to {value}'


CASES: dict[str, list[str]] = {
    "base": [],
    "new text": [_set("B1", '"hello"')],
    "new text twice": [_set("B1", '"hello"'), _set("B2", '"hello"')],
    "existing text": [_set("B1", '"alpha"')],
    "existing other case": [_set("B1", '"ALPHA"')],
    "rich plain twin": [_set("B1", '"boldplain"')],
    "overwrite last use": [_set("A6", "5")],
    "overwrite one of two": [_set("A1", "5")],
    "overwrite with new": [_set("A6", '"gamma"')],
    "leading space": [_set("B1", '" x"')],
    "line break": [_set("B1", '("a" & linefeed & "b")')],
    "escaped characters": [_set("B1", '"<a&b>"')],
}


def base_workbook(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.write("A1", "alpha")
    ws.write("A2", "alpha")
    ws.write_rich_string("A3", wb.add_format({"bold": True}), "bold", "plain")
    ws.write("A4", " spaced")
    ws.write("A5", 1)
    ws.write("A6", "beta")
    wb.close()


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml) of a saved workbook's shared strings, cells and their part's links."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        types = z.read("[Content_Types].xml").decode()
        sst = z.read("xl/sharedStrings.xml").decode() if "xl/sharedStrings.xml" in names else ""
    out = [["part", "sharedStrings.xml", str("xl/sharedStrings.xml" in names)],
           ["part", "relationship", str("/sharedStrings" in rels)],
           ["part", "content type", str("sharedStrings+xml" in types)]]  # fmt: skip
    head = re.search(r"<sst\b[^>]*>", sst)
    out.append(["sst", "", head[0] if head else "absent"])
    items = re.findall(r"<si>.*?</si>|<si/>", sst, re.S)
    out += [
        ["si", str(k), si.replace("\n", "\\n").replace("\r", "\\r")] for k, si in enumerate(items)
    ]
    for ref in REFS:
        m = re.search(rf'<c r="{ref}"[^>]*?/>|<c r="{ref}"[^>]*?>.*?</c>', sheet, re.S)
        out.append(["cell", ref, m[0] if m else "absent"])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/string_apply.tsv``, and the base fixture."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built, saved = CONTAINER / "xlio_string_built.xlsx", CONTAINER / "xlio_string_base.xlsx"
    lines = []
    try:
        base_workbook(built)
        error = save_copy(built, saved)
        if error:
            raise SystemExit(f"Excel did not save the base: {error}")
        BASE.write_bytes(strip(saved.read_bytes()))
        for k, (case, statements) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_string_in{k}.xlsx", CONTAINER / f"xlio_string_out{k}.xlsx"
            src.write_bytes(saved.read_bytes())
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                     *statements],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                if run.returncode != 0 or not out.exists():
                    said = re.search(r"error: (.*)", run.stderr)
                    lines.append("\t".join([case, "refused", "", (said[1] if said else "")[:200]]))
                else:
                    lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        built.unlink(missing_ok=True)
        saved.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/string_apply.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base saved by Excel "
        "(tests/files/excel/string_base.xlsx), each case's values set through AppleScript "
        "(style_apply.applescript) and the workbook saved; the shared strings, the cells and the "
        "part's links",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
