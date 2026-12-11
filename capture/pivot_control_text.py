"""Text holding control characters, or written like an escape, in a pivot table Excel builds.

    uv run python -m capture.pivot_control_text write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_control_text read JOB_DIR RESULT_DIR  # its .tsv

The base (XlsxWriter's) holds on sheet ``Data`` a column of texts, ``TEXTS``: one per control
character U+0001 to U+001F between two letters, and texts written like OOXML's ``_xHHHH_`` escape,
each with a number beside it. The job builds a pivot table over them by the object model (the job
format's ``pivot_table``): the texts on the rows (case ``items``), or the column named by such a
text (``named``); and saves an ``.xlsx`` copy, recorded as ``capture/pivot_refresh.py`` records one.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_refresh

SUITE = "pivot_control_text"
TEXTS = [f"a{chr(k)}b" for k in range(1, 32)] + [
    "_x0041_", "_x005F_", "a_x0002_b", "_X0041_", "_x004_", "_x0041", "x_x00e9_y",
]  # fmt: skip
HEADER = "N\x02_x0041_"
CASES: dict[str, str] = {"items": "Name", "named": HEADER}


def _base(path: Path, header: str) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    sheet = wb.add_worksheet("Data")
    sheet.write_string(0, 0, header)
    sheet.write_string(0, 1, "Value")
    for k, text in enumerate(TEXTS, 1):
        sheet.write_string(k, 0, text)
        sheet.write_number(k, 1, k)
    wb.add_worksheet("Pivot")
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case, header in CASES.items():
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        _base(out[case], header)
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    ref = f"Data!A1:B{len(TEXTS) + 1}"
    return {
        case: [{"op": "pivot_table", "source": ref, "destination": "Pivot!A3", "name": "PT",
                "rows": [header], "values": [{"field": "Value", "function": "sum"}]}]
        for case, header in CASES.items()
    }  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: build a pivot table by the object model over texts holding control characters "
        "or written like an escape, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_control_text.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_control_text.py), builds a pivot table (pivot_table) and saves an",
        "  .xlsx copy",
    ]
    return apply_job.read(SUITE, f"capture/{SUITE}.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read its result"),
    })  # fmt: skip
