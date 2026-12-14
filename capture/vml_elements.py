"""Which VML element Excel writes for a form control it makes.

    uv run python -m capture.vml_elements mac    # vml_elements.tsv and the kept copy

The base is ``tests/files/excel/book_base.xlsx``, which Excel saved. A copy is opened and, through
AppleScript, one control of each kind Excel's dictionary can make is added to sheet ``One``
(``make new`` button, checkbox, option button, dropdown, listbox, spinner, scrollbar, groupbox,
label), each in its own row band; the workbook is saved (kept stripped as
``tests/files/vml_elements/made.xlsx``). Recorded per VML shape of the saved sheet, in file
order: the element's name, its ``id`` and its ``x:ClientData ObjectType``; and per kind, whether
Excel made it. The Windows job format has no operation that adds a form control.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path

from capture import cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import strip
from capture.paths import write_capture
from capture.pivot_group import _run
from capture.pivot_load import anonymous
from capture.probe import CAPTURES, CONTAINER, ROOT, excel_version
from capture.text_entry import _quoted

SUITE = "vml_elements"
BASE = ROOT / "tests" / "files" / "excel" / "book_base.xlsx"
FILES = ROOT / "tests" / "files" / "vml_elements"
COLUMNS = ["case", "outcome", "element", "id", "ObjectType"]
KINDS = ("button", "checkbox", "option button", "dropdown", "listbox", "spinner", "scrollbar",
         "groupbox", "label")  # fmt: skip
_SHAPE = re.compile(
    rb"<v:(\w+)\b([^<>]{0,65536})>(.{0,65536}?)</v:\1\s*>", re.S
)  # bounded: a VML part Excel saved
_ID = re.compile(rb'\bid="([^"]*)"')
_TYPE = re.compile(rb'<x:ClientData\b[^>]*\bObjectType="([^"]*)"')


def records(data: bytes) -> list[list[str]]:
    """Each VML shape element of the saved sheet that carries client data, in file order."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        vml = b"".join(z.read(n) for n in sorted(z.namelist()) if n.endswith(".vml"))
    out = []
    for m in _SHAPE.finditer(vml):
        kind = _TYPE.search(m[3])
        if kind is None or m[1] == b"shapetype":
            continue
        found = _ID.search(m[2])
        out.append([m[1].decode(), found[1].decode() if found else "", kind[1].decode()])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/vml_elements.tsv`` and the kept copy."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    FILES.mkdir(parents=True, exist_ok=True)
    src, out = CONTAINER / "xlio_vml_elements.xlsx", CONTAINER / "xlio_vml_elements_s.xlsx"
    src.write_bytes(BASE.read_bytes())
    out.unlink(missing_ok=True)
    names = [_quoted(p.name) for p in (src, out)]
    lines = []
    try:
        why = _run(
            'tell application "Microsoft Excel"\nset display alerts to false\n'
            f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1"
        )
        for k, kind in enumerate(KINDS):
            made = why or _run(
                'tell application "Microsoft Excel"\nset ws to worksheet "One" of active workbook\n'
                f"make new {kind} at ws with properties {{left position:150, top:{20 + 45 * k}, "
                "width:100, height:30}\nend tell"
            )
            lines.append("\t".join([kind, "refused" if made else "made", made, "", ""]))
        why = why or _run(
            'tell application "Microsoft Excel"\nset wb to active workbook\n'
            f"save workbook as wb filename {_quoted(str(out))} file format "
            "workbook normal file format\nend tell"
        )
        if why or not out.exists():
            lines.append("\t".join(["save", "refused", why or "no copy", "", ""]))
        else:
            (FILES / "made.xlsx").write_bytes(strip(anonymous(out.read_bytes())))
            lines += ["\t".join(["shape", "saved", *r]) for r in records(out.read_bytes())]
    finally:
        _run('tell application "Microsoft Excel"\n'
             + "".join(f"if exists workbook {n} then close workbook {n} saving no\n"
                       for n in names)
             + "set display alerts to true\nend tell")  # fmt: skip
        for p in (src, out):
            p.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/vml_elements.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: tests/files/excel/book_base.xlsx opened, "
        "one form control of each kind added to sheet One through AppleScript (make new), an "
        ".xlsx copy saved (kept as tests/files/vml_elements/made.xlsx) and its VML read",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
