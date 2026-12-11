"""Rules over a pivot table's selected cells written by xlio, opened, saved and refreshed by Excel.

    uv run python -m capture.pivot_conditions_written build                   # the tables, by xlio
    uv run python -m capture.pivot_conditions_written write JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.pivot_conditions_written read JOB_DIR RESULT_DIR # its .tsv
    uv run python -m capture.pivot_conditions_written mac                     # in Excel for Mac

``build`` writes ``tests/files/pivot_conditions_written/``: each table of capture
``pivot_conditions_selected`` given by ``xlio.edit`` the rules its dialog made (``SELECTED``),
those of ``pivot_conditions`` with cells cleared (``CLEARED``), and the same rules over parts whose
elements carry a prefix. The job opens each with alerts off (a file Excel would repair is refused),
saves a copy (recorded as 1), refreshes the table over the same source and saves it (2). ``DIALOG``:
the dialog's own rules over cells xlio is not yet compared with, two over the same cells and one
over two ranges (selected by Go To), by a person's keys as ``capture/pivot_conditions_selected.py``
gives them.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_totals
from capture import pivot_conditions as conditions
from capture import pivot_conditions_selected as selected
from capture.pivot_conditions import _LOOKS, _OPEN, _WAIT, SAME
from capture.pivot_field_moves import Step, _keys

SUITE = "pivot_conditions_written"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
# case: the table, and the cells given a rule each, in turn
SELECTED: dict[str, tuple[str, str]] = {
    name: (name, cells) for name, cells in selected.SELECTED.items() if cells
} | {"prefixed": ("one", selected.SELECTED["one"])}
# case: the table with its rules (capture pivot_conditions), and the cells whose rules are cleared
CLEARED: dict[str, tuple[str, str]] = {
    "cleared_block": ("one", "B6:C8"), "cleared_cell": ("one", "B7"),
    "cleared_columns": ("columns", "B6:G7"), "cleared_one": ("alone", "B5"),
}  # fmt: skip
# case: the cells, each given a color scale by the dialog (a comma: ranges together)
DIALOG: dict[str, list[str]] = {"twice": ["B6:B7", "B6:B7"], "apart": ["B6:B7,D6:D7"]}
_SAVED: Step = {"op": "save_as", "name": "{case}.1.xlsx", "format": "xlsx"}


def _scale():  # type: ignore[no-untyped-def]
    import xlio

    return xlio.Rule("colorScale", color_scale=xlio.ColorScale(
        [xlio.Cfvo("min"), xlio.Cfvo("max")],
        [xlio.Color(rgb="FFFF7128"), xlio.Color(rgb="FFFFEF9C")],
    ))  # fmt: skip


def _prefixed(data: bytes) -> bytes:
    """``data`` with the sheet ``Pivot``'s part and its pivot table's elements prefixed."""
    import re

    import xlio

    with xlio.open(io.BytesIO(data)) as book:
        (table,) = book["Pivot"].pivot_tables
        parts = {book["Pivot"].part, table.part}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if info.filename in parts:
                text = part.decode().replace(f'xmlns="{_MAIN}"', f'xmlns:x="{_MAIN}"', 1)
                part = re.sub(r"<(/?)(?![\w.-]+:)(?=\w)", r"<\1x:", text).encode()
            dst.writestr(info, part)
    return out.getvalue()


def build() -> Path:
    """The tables xlio writes, in ``FILES``."""
    import xlio.edit
    from xlio._clear import parse_box

    FILES.mkdir(parents=True, exist_ok=True)
    for case, (table, cells) in {**SELECTED, **CLEARED}.items():
        data = ((selected if case in SELECTED else conditions).FILES / f"{table}.xlsx").read_bytes()
        if case == "prefixed":
            data = _prefixed(data)
        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(data)) as package:
            sheet = package.sheet("Pivot")
            for ref in cells.split():
                box = parse_box(ref)
                assert box is not None
                if case in SELECTED:
                    sheet.add_conditional_format([box], _scale())
                else:
                    sheet.clear_conditional_formats(*box)
            package.save_to(out)
        (FILES / f"{case}.xlsx").write_bytes(out.getvalue())
    return FILES


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for case in (*SELECTED, *CLEARED):
        out[case] = [{**_SAVED, "name": f"{case}.1.xlsx"}, *SAME]
    for case, cells in DIALOG.items():
        rules = [_keys(c.split(",")[0], *_together(c), *_OPEN, *_LOOKS["scale"],
                       {"picture": "rule"}, {"key": "enter"}, _WAIT) for c in cells]  # fmt: skip
        out[case] = [*rules, {**_SAVED, "name": f"{case}.1.xlsx"}, *SAME]
    return out


def _together(cells: str) -> tuple[object, ...]:
    """The keys that select ranges together: Go To, given them."""
    if "," not in cells:
        return ()
    return ({"chord": ["ctrl", "g"]}, _WAIT, cells, {"key": "enter"}, _WAIT)


def bases() -> dict[str, Path]:
    return {**{case: FILES / f"{case}.xlsx" for case in (*SELECTED, *CLEARED)},
            **dict.fromkeys(DIALOG, selected.FILES / "one.xlsx")}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open pivot tables whose conditional formats xlio wrote, save them and refresh "
        "them; and give selected cells of one rules by the New Formatting Rule dialog's keys"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases())


def windows_read(job: Path, result: Path) -> Path:
    """``windows/pivot_conditions_written.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each table of tests/files/",
        "  pivot_conditions_written/ (written by xlio) with alerts off, saves an .xlsx copy",
        "  (recorded as 1), refreshes the table and saves it (2); or gives a table of",
        "  tests/files/pivot_conditions_selected/ rules by the dialog's keys first",
    ]

    def every(case: str, data: bytes) -> list[list[str]]:
        first = (result / "artifacts" / f"{case}.1.xlsx").read_bytes()
        return [[f"{n}:{row[0]}", *row[1:]] for n, copy in ((1, first), (2, data))
                for row in conditions.records(copy)]  # fmt: skip

    return apply_job.read(SUITE, f"capture/{SUITE}.py", method, job, result, _steps(),
                          conditions.records, case_records=every)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_conditions_written.tsv``, the refreshes."""
    method = (
        "each table of tests/files/pivot_conditions_written/ (written by xlio) opened with alerts "
        "off (one Excel would repair fails to open), the pivot table refreshed through AppleScript "
        "(refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, f"capture/{SUITE}.py", [*SELECTED, *CLEARED],
        lambda case: (FILES / f"{case}.xlsx").read_bytes(), lambda case: None, method,
        conditions.records, '"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "build": (build, [], "write the tables, by xlio"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read its result"),
        "mac": (mac, [], "run the refreshes in Excel for Mac"),
    })  # fmt: skip
