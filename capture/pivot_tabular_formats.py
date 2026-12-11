"""What Excel writes refreshing a pivot table in tabular form whose rows hold dates or numbers
with a number format.

    uv run python -m capture.pivot_tabular_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_tabular_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_tabular_formats mac                      # <suite>.tsv

Each case's base (sheet ``Data``: Region, Day, Date2, Size, Amount, the dates and sizes in a
number format of their own; sheet ``Next``: the same with a day, a date and a size changed;
sheet ``Pivot``) holds the pivot table ``PT`` at ``Pivot!A3``, the sum of Amount by the case's
row fields, made by ``xlio.edit.Sheet.add_pivot_table`` as Excel builds one
(``tests/test_pivot_create.py``), then shown in tabular form as ``capture/pivot_tabular.py``
writes it (case ``date_plain``: its row field's number format left out, as a field holding
dates may have none). Then ``Next`` is copied over ``Data`` and the table refreshed: on Windows
by the job's ``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript (copy range, refresh table), and an ``.xlsx`` copy saved.
Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py``
records them.
"""

from __future__ import annotations

import datetime
import re
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh, pivot_tabular, pivot_totals

SUITE = "pivot_tabular_formats"
D = datetime.datetime
H = ["Region", "Day", "Date2", "Size", "Amount"]
DATA = [H, ["East", D(2024, 1, 5), D(2024, 3, 1), 2.5, 10],
        ["West", D(2024, 1, 5), D(2024, 3, 2), 7.25, 20],
        ["East", D(2024, 2, 29), D(2024, 3, 1), 7.25, 30],
        ["West", D(2023, 12, 31), D(2024, 4, 15), 12.0, 40],
        ["East", D(2024, 2, 29), D(2024, 4, 15), 2.5, 50]]  # fmt: skip
NEXT = [r[:] for r in DATA]
NEXT[2][1], NEXT[2][2], NEXT[2][3] = D(2024, 7, 4), D(2024, 5, 30), 30.5  # new items
FORMATS = {"Day": "d-mmm-yy", "Date2": 14, "Size": "0.00"}
REF = pivot_refresh._ref(DATA)
# case: (row fields, the row field's number format left out)
CASES: dict[str, tuple[list[str], bool]] = {
    "date_custom": (["Day"], False),
    "date_builtin": (["Date2"], False),
    "number": (["Size"], False),
    "date_plain": (["Day"], True),
    "nested_date": (["Region", "Day"], False),
    "date_outer": (["Day", "Region"], False),
}


def _refresh(rows: list[str], number_formats: dict[str, int]) -> Any:
    """The build's result: items sorted, subtotals at the top, the sum of Amount."""
    import xlio
    from xlio.edit import PivotRefresh

    source: dict[str, list[Any]] = {h: [r[k] for r in DATA[1:]] for k, h in enumerate(H)}
    shared = {f: list(dict.fromkeys(source[f])) for f in rows}
    order = {f: sorted(range(len(shared[f])), key=lambda k, f=f: shared[f][k]) for f in rows}
    position = {f: {shared[f][k]: i for i, k in enumerate(order[f])} for f in rows}
    keys = [tuple(position[f][source[f][n]] for f in rows) for n in range(len(DATA) - 1)]
    lines: list[tuple[tuple[int, ...], str]] = []
    for whole in sorted(set(keys)):
        if len(rows) == 2 and (not lines or lines[-1][0][:1] != whole[:1]):
            lines.append((whole[:1], "subtotal"))
        lines.append((whole, "item"))
    lines.append(((), "grand"))
    amounts = source["Amount"]
    values = {}
    for i, (members, _) in enumerate(lines):
        picked = [a for key, a in zip(keys, amounts, strict=True)
                  if key[: len(members)] == members]  # fmt: skip
        values[i, 0, 0] = float(sum(picked))
    return PivotRefresh(
        source=source,
        items={f: [xlio.PivotItem("data", k, shared[f][k]) for k in order[f]] for f in rows},
        shared_items=shared,
        row_lines=[
            xlio.PivotLine({"item": "data", "subtotal": "default"}.get(k, k), 0, m)
            for m, k in lines
        ],
        column_lines=[xlio.PivotLine("grand", 0, ())],
        values=values,
        refreshed_by="user",
        number_formats=number_formats,
        refreshed=D(2026, 12, 8, 12),
    )


def _book(path: Path, rows: list[str], plain: bool) -> None:
    """The base: the data, and ``PT`` built by ``add_pivot_table``, in tabular form."""
    import xlsxwriter  # type: ignore[import-untyped]

    import xlio
    import xlio.edit

    raw = path.with_suffix(".raw.xlsx")
    wb = xlsxwriter.Workbook(str(raw))
    styles = {h: wb.add_format({"num_format": f}) for h, f in FORMATS.items()}
    for name, data in (("Data", DATA), ("Next", NEXT)):
        ws = wb.add_worksheet(name)
        for r, row in enumerate(data):
            for c, value in enumerate(row):
                style = styles.get(H[c]) if r else None
                if isinstance(value, D):
                    ws.write_datetime(r, c, value, style)
                else:
                    ws.write(r, c, value, style)
    wb.add_worksheet("Pivot")
    wb.close()
    with xlio.open(raw) as book:
        formats = book.styles.cell_formats
        number_formats = {h: formats[next(book["Data"].cells(f"{'ABCDE'[k]}2")).style]
                          .number_format_id for k, h in enumerate(H)}  # fmt: skip
    built = path.with_suffix(".built.xlsx")
    with xlio.edit.open(raw) as package:
        package.sheet("Pivot").add_pivot_table(f"Data!{REF}", _refresh(rows, number_formats),
                                               row=3, column=1, rows=rows,
                                               values=[("Amount", "sum")], name="PT")  # fmt: skip
        package.save(built)
    data = pivot_tabular.tabular(built.read_bytes())
    if plain:
        data = _without_field_format(data, H.index(rows[0]))
    path.write_bytes(data)
    raw.unlink()
    built.unlink()


def _without_field_format(data: bytes, field: int) -> bytes:
    import io
    import zipfile

    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                fields = list(re.finditer(rb"<pivotField\b[^>]*>", part))
                head = fields[field]
                plain, n = re.subn(rb'\snumFmtId="\d+"', b"", head[0])
                assert n == 1
                part = part[: head.start()] + plain + part[head.end() :]
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    import tempfile

    rows, plain = CASES[case]
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / f"{case}.xlsx"
        _book(path, rows, plain)
        return path.read_bytes()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table in tabular form shows dates or numbers on "
        "its rows, copy a changed source over the pivot's source, refresh the pivot table and "
        "save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_tabular_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_tabular_formats.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_tabular_formats.py", method, job, result,
                          _steps(), pivot_refresh.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_tabular_formats.tsv``."""
    method = (
        "each case's base (built by capture/pivot_tabular_formats.py: a pivot table made as "
        "Excel builds one, shown in tabular form) opened, the changed source copied over the "
        "pivot's source and the pivot table refreshed through AppleScript (copy range, refresh "
        "table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_tabular_formats.py", list(CASES),
                                      _base, lambda _: REF, method)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
