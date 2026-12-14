"""What Excel writes for a pivot table's header and grand total captions.

    uv run python -m capture.pivot_captions mac      # pivot_captions.tsv and the kept copies

The base is ``tests/files/excel/pivot_read.xlsx``, which Excel saved: on sheet ``P1`` the
compact table ``Grid`` (Region in rows, Quarter in columns, the sum of Amount), whose header row
holds ``Column Labels`` in B3 and ``Row Labels`` in A4. Each case opens a copy and, through
AppleScript, sets the table's ``compact layout column header``, ``compact layout row header`` or
``grand total name``, or types a value over the ``Column Labels`` cell as a person would (``set
value`` of B3), then saves a copy (kept stripped as ``tests/files/pivot_captions/<case>.xlsx``).
Recorded per case: the saved definition's ``rowHeaderCaption``, ``colHeaderCaption`` and
``grandTotalCaption`` (empty when absent) and the text of A3:B4 and F4.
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

SUITE = "pivot_captions"
BASE = ROOT / "tests" / "files" / "excel" / "pivot_read.xlsx"
FILES = ROOT / "tests" / "files" / "pivot_captions"
COLUMNS = ["case", "outcome", "rowHeaderCaption", "colHeaderCaption", "grandTotalCaption",
           "A3", "B3", "A4", "B4", "F4"]  # fmt: skip
_TABLE = 'pivot table "Grid" of worksheet "P1" of wb'
# case: the AppleScript run with wb the workbook
CASES: dict[str, str] = {
    "column_property": f'set compact layout column header of {_TABLE} to "Quarters"',
    "row_property": f'set compact layout row header of {_TABLE} to "Regions"',
    "grand_property": f'set grand total name of {_TABLE} to "All quarters"',
    "column_typed": 'set value of range "B3" of worksheet "P1" of wb to "Quarters"',
    "column_typed_default": (
        'set value of range "B3" of worksheet "P1" of wb to "Quarters"\n'
        'set value of range "B3" of worksheet "P1" of wb to "Column Labels"'
    ),
}
_ATTR = re.compile(rb'\b(rowHeaderCaption|colHeaderCaption|grandTotalCaption)="([^"]*)"')


def records(data: bytes) -> list[str]:
    """The saved definition's three captions and the header cells' texts."""
    import xlio

    with zipfile.ZipFile(io.BytesIO(data)) as z:
        name = next(
            n for n in z.namelist()
            if n.startswith("xl/pivotTables/") and b'name="Grid"' in z.read(n)
        )  # fmt: skip
        head = re.search(rb"<pivotTableDefinition\b[^>]*>", z.read(name))
    found = {k.decode(): v.decode() for k, v in _ATTR.findall(head[0] if head else b"")}
    cells = {
        (c.row, c.column): c.value for c in xlio.open(io.BytesIO(data))["P1"].cells() if c.row <= 4
    }
    texts = [cells.get(k) for k in ((3, 1), (3, 2), (4, 1), (4, 2), (4, 6))]
    return [found.get(k, "") for k in COLUMNS[2:5]] + ["" if t is None else str(t) for t in texts]


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_captions.tsv`` and the kept copies."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    FILES.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, call) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_captions_{k}.xlsx", CONTAINER / f"xlio_captions_{k}s.xlsx"
        src.write_bytes(BASE.read_bytes())
        out.unlink(missing_ok=True)
        names = [_quoted(p.name) for p in (src, out)]
        try:
            why = _run(
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1"
            )
            why = why or _run(
                'tell application "Microsoft Excel"\nset wb to active workbook\n'
                f"{call}\nsave workbook as wb filename {_quoted(str(out))} file format "
                "workbook normal file format\nend tell"
            )
            if why or not out.exists():
                lines.append("\t".join([case, "refused", why or "no copy"]))
            else:
                (FILES / f"{case}.xlsx").write_bytes(strip(anonymous(out.read_bytes())))
                lines.append("\t".join([case, "saved", *records(out.read_bytes())]))
        finally:
            _run('tell application "Microsoft Excel"\n'
                 + "".join(f"if exists workbook {n} then close workbook {n} saving no\n"
                           for n in names)
                 + "set display alerts to true\nend tell")  # fmt: skip
            for p in (src, out):
                p.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/pivot_captions.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: tests/files/excel/pivot_read.xlsx opened, "
        "a caption set through AppleScript (the pivot table's compact layout column header, "
        "compact layout row header or grand total name) or a value typed over the Column Labels "
        "cell (set value), and an .xlsx copy saved (kept as "
        "tests/files/pivot_captions/<case>.xlsx)",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
