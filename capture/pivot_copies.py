"""Whether Excel opens the pivot charts xlio copied, and refreshes their table.

    uv run python -m capture.pivot_copies write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_copies read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_copies mac                      # <suite>.tsv

Each case is a base of ``pivot_chart_moved`` whose chart xlio copied with a block, on its sheet or
to another, or moved there (``COPIES``); ``twice_moved`` has it copied twice and its table then
renamed and moved to another sheet (``Workbook.set_pivot_table``). Excel opens it with alerts off,
where a file it would repair fails to open, refreshes the table and saves an ``.xlsx`` copy.
Recorded as for ``pivot_chart_unlink``. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
from pathlib import Path

from capture import apply_job, cli, pivot_chart_moved, pivot_chart_unlink, pivot_totals

SUITE = "pivot_copies"
# case: the block's sheet and cells, the sheet it goes to, and how far
COPIES: dict[str, tuple[str, str, str, int, int]] = {
    "copy_chart": ("Pivot", "G13:P30", "Pivot", 27, 0),
    "copy_chart_across": ("Pivot", "G13:P30", "Data", -10, 6),
    "copy_other_across": ("Next", "I13:R30", "Data", -10, 4),
    "copy_both_across": ("Pivot", "A1:P30", "Data", 2, 12),
    "copy_both_nested": ("Pivot", "A1:P30", "Data", 2, 12),
    "cut_chart_across": ("Pivot", "G13:P30", "Data", -10, 6),
}
CASES = [*COPIES, "twice_moved"]
_MOVED = ("Data", 3, 30)


def _copied(package: object, case: str) -> dict[str, str]:
    source, area, target, rows, columns = COPIES[case]
    sheet = package.sheet(target)  # type: ignore[attr-defined]
    act = sheet.move_drawings if case.startswith("cut") else sheet.copy_drawings
    made: dict[str, str] = act(source, area, rows=rows, columns=columns,
                               column_width=lambda *_: 48.0, row_height=lambda *_: 15.0
                               )  # fmt: skip
    return made


def copied(case: str, data: bytes) -> tuple[bytes, dict[str, str]]:
    """``data`` with the case's chart copied by xlio, and each chart's copy."""
    import xlio.edit

    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        made = _copied(package, case)
        package.save_to(out)
    return out.getvalue(), made


def base(case: str, book: str) -> bytes:
    """The case's workbook as xlio edited it, its charts naming the file ``book``."""
    if case in COPIES:
        name, active, _ = pivot_chart_moved.CASES[case]
        return copied(case, pivot_chart_unlink.base(name, book, active))[0]
    once = copied("copy_chart", pivot_chart_unlink.base("saved", book, "Data"))[0]
    return _renamed(copied("copy_chart_across", once)[0])


def _renamed(data: bytes) -> bytes:
    """The table ``PT`` renamed ``Renamed`` and moved, with its charts."""
    import dataclasses

    from tests.test_pivot_moved import _given

    import xlio.edit

    table, refresh = _given(data)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.book.set_pivot_table(
            ("Pivot", "PT"), dataclasses.replace(table, name="Renamed"),
            {("Pivot", "PT"): refresh}, cell=_MOVED,
        )  # fmt: skip
        package.save_to(out)
    return out.getvalue()


def _table(case: str) -> tuple[str, str]:
    return (_MOVED[0], "Renamed") if case == "twice_moved" else ("Pivot", "PT")


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": _table(case)[1]}] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open a workbook whose pivot chart xlio copied, refresh its table and save"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {}
    for k, case in enumerate(CASES):
        paths[case] = folder / f"{case}.xlsx"
        paths[case].write_bytes(base(case, apply_job._name(k)))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_copies.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each workbook whose pivot chart xlio copied",
        "  (capture/pivot_copies.py), refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_copies.py", method, job, result, _steps(),
                          pivot_chart_unlink.records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_copies.tsv``."""
    method = (
        "each workbook whose pivot chart xlio copied (capture/pivot_copies.py) opened, its pivot "
        "table refreshed (refresh table) through AppleScript, and an .xlsx copy saved"
    )

    def body(case: str) -> str:
        sheet, name = _table(case)
        return f'refresh table (pivot table "{name}" of worksheet "{sheet}" of wb)\n'

    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_copies.py", CASES,
        lambda case: base(case, f"xlio_{SUITE}_in{CASES.index(case)}.xlsx"),
        lambda _: None, method, pivot_chart_unlink.records, body=body,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
