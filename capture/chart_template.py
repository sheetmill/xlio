"""Excel's default chart parts for Insert > Chart, by kind: xlio's chart templates' data.

    uv run python -m capture.chart_template menus OUT     # Excel for Mac: the Insert > Chart menus

The base (``base``, written by XlsxWriter): sheet ``Data`` holds a header row and three rows of a
text column with a number column (``A1:B4``), and two number columns (``D1:E4``) for a scatter
chart. ``menus`` opens the base in Excel for Mac, selects ``A1:B4`` and lists the items of the
menu bar's Insert > Chart menu and of each of its submenus, through System Events (which needs
Accessibility), into ``OUT``; it saves nothing. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
import json
import subprocess
from pathlib import Path

from capture import cli
from capture.excel import refuse_open_workbooks
from capture.probe import CONTAINER
from capture.text_entry import _quoted

SUITE = "chart_template"
ROWS = [("Region", "Sales", "X", "Y"), ("East", 10, 1, 5), ("North", 20, 2, 7), ("West", 15, 3, 4)]


def base() -> bytes:
    """The data the charts are inserted over."""
    import xlsxwriter  # type: ignore[import-untyped]

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True})
    sheet = wb.add_worksheet("Data")
    for r, row in enumerate(ROWS):
        sheet.write_row(r, 0, row)
    wb.close()
    return out.getvalue()


def _run(script: str, limit: int = 120) -> str:
    done = subprocess.run(["osascript", "-e", script], capture_output=True, text=True,
                          timeout=limit, check=False)  # fmt: skip
    if done.returncode:
        raise RuntimeError(done.stderr.strip())
    return done.stdout.strip()


def menus(out: Path) -> Path:
    """The Insert > Chart menu's items and its submenus', as Excel for Mac shows them."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlio_{SUITE}_menus.xlsx"
    src.write_bytes(base())
    name = _quoted(src.name)
    found: dict[str, list[str]] = {}
    try:
        _run('tell application "Microsoft Excel"\nset display alerts to false\n'
             f"open workbook workbook file name {_quoted(str(src))}\n"
             'select range "A1:B4" of active sheet\nactivate\nend tell\ndelay 2')  # fmt: skip
        top = 'menu "Insert" of menu bar item "Insert" of menu bar 1'
        found["Insert"] = [i.strip() for i in _run(
            'tell application "System Events" to tell process "Microsoft Excel"\n'
            f"get name of every menu item of {top}\nend tell").split(",")]  # fmt: skip
        insert = f'menu "Chart" of menu item "Chart" of {top}'
        try:
            listing = _run('tell application "System Events" to tell process "Microsoft Excel"\n'
                           f"get name of every menu item of {insert}\nend tell")  # fmt: skip
        except RuntimeError as e:
            found["Chart (error)"] = [str(e)]
            listing = ""
        for item in [i.strip() for i in listing.split(",") if i.strip()]:
            try:
                found[item] = [s.strip() for s in _run(
                    'tell application "System Events" to tell process "Microsoft Excel"\n'
                    f'get name of every menu item of menu 1 of menu item {_quoted(item)} of '
                    f"{insert}\nend tell").split(",")]  # fmt: skip
            except RuntimeError:
                found[item] = []
    finally:
        _run('tell application "System Events" to key code 53\n'  # Escape, any menu left open
             f'tell application "Microsoft Excel"\nif exists workbook {name} then close workbook '
             f"{name} saving no\nset display alerts to true\nend tell")  # fmt: skip
        src.unlink(missing_ok=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(found, indent=1) + "\n")
    return out


if __name__ == "__main__":
    cli.main(__doc__, {
        "menus": (menus, ["out:path"], "list Excel for Mac's Insert > Chart menus"),
    })  # fmt: skip
