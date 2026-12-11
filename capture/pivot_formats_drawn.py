"""What Excel formats refreshing pivot tables with formats of their own drawn at random.

    uv run python -m capture.pivot_formats_drawn write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_formats_drawn read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_formats_drawn mac                      # <suite>.tsv

Each case's base is the table of ``tests/files/pivot_options/r1.xlsx`` (Region and Product on the
rows, Year on the columns, Sum of Amount) in compact or tabular form, with Region's subtotals the
automatic one at the top or the bottom, none, by one function or by two, and four format records
drawn from a generator seeded by the case's name (:func:`areas`): values and labels, the
references, their items and flags, ``outline``, ``collapsedLevelsAreSubtotals`` and ``offset``.
Each record sets a property of its own (a fill, a bold font, a number format, a border), so that
each shows where they overlap. Each case is opened, its pivot table refreshed (on
Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, each
cell's format resolved (``capture.pivot_formats``).
"""

from __future__ import annotations

import io
import random
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_options,
    pivot_refresh,
    pivot_tabular,
    pivot_totals,
)
from capture.pivot_formats import Area

SUITE = "pivot_formats_drawn"
_DXFS = ("red", "bold", "fmt:0.000", "box_thin")
SUBTOTALS: dict[str, list[tuple[Any, ...]]] = {
    "auto": [],
    "below": [("bottom", "Region")],
    "none": [("subtotals", "Region", [])],
    "one": [("subtotals", "Region", ["sum"])],
    "two": [("subtotals", "Region", ["sum", "count"])],
}
# case: (Region's subtotals, tabular)
CASES: dict[str, tuple[str, bool]] = {
    f"{'tab' if tabular else 'cmp'}_{name}_{n}": (name, tabular)
    for tabular in (False, True)
    for name in SUBTOTALS
    for n in range(6)
}


def areas(case: str) -> list[Area]:
    """The case's four areas, drawn from a generator seeded by its name."""
    draw = random.Random(case)

    def flag(chance: float) -> bool:
        return draw.random() < chance

    def reference(field: int, count: int, flags: str = "") -> tuple[int, list[int] | None, str]:
        xs = sorted(draw.sample(range(count), draw.randint(1, count - 1)))
        return field, None if flag(0.25) else xs, flags

    out: list[Area] = []
    flags = [f'{k}Subtotal="1"' for k in ("default", "sum", "count", "avg")]
    while len(out) < len(_DXFS):
        values = flag(0.6)
        base = "" if values else 'dataOnly="0" labelOnly="1" '
        if flag(0.15):
            out.append((f'{base}grandRow="1" outline="0" fieldPosition="0"', []))
            continue
        fields = [f for f in (0, 1) if flag(0.65)] or [draw.choice([0, 1])]
        deepest, refs = max(fields), []
        flagged = flag(0.45)
        for f in fields:
            more = []
            if not (f == deepest if not values else flag(0.6)):
                more.append('selected="0"')
            if flagged and f == deepest:
                more += draw.sample(flags, draw.randint(1, 2))
            refs.append(reference(f, (3, 4)[f], " ".join(more)))
        if values and flag(0.25):
            refs.append((2, [draw.randint(0, 1)], 'selected="0"'))
        own = draw.choice(['outline="0" ', 'outline="0" ', "", 'collapsedLevelsAreSubtotals="1" '])
        if not values and own.startswith("collapsed"):
            own = ""
        offset = ""
        if not values and flag(0.25):
            offset = f'offset="{draw.choice(["A1", "A2", "A256", "A1:A2", "IV1"])}" '
        out.append((f'{base}{own}{offset}fieldPosition="0"', refs))
    return out


def _base(case: str) -> bytes:
    name, tabular = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(pivot_options.FILES / "r1.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = pivot_options.patch(body.decode("utf-8"), SUBTOTALS[name])
                records = "".join(f'<format dxfId="{k}">{pivot_formats.area(a)}</format>'
                                  for k, a in enumerate(areas(case)))  # fmt: skip
                xml = xml.replace("</dataFields>", f'</dataFields><formats count="{len(_DXFS)}">'
                                  f"{records}</formats>")  # fmt: skip
                body = xml.encode("utf-8")
            elif info.filename == "xl/styles.xml":
                dxfs = "".join(map(pivot_formats.dxf, _DXFS))
                given = f'<dxfs count="{len(_DXFS)}">{dxfs}</dxfs>'
                body = body.replace(b'<dxfs count="0"/>', given.encode())
            dst.writestr(info, body)
    data = out.getvalue()
    return pivot_tabular.tabular(data) if tabular else data


def records(data: bytes) -> list[list[str]]:
    parts = [r for r in pivot_refresh.records(data) if r[0] != "cell"]
    return parts + pivot_formats.bordered(data)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": "PT"}] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has formats of its own, drawn at random, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_formats_drawn.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_formats_drawn.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_formats_drawn.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_formats_drawn.tsv``."""
    method = (
        "each case's base (written by capture/pivot_formats_drawn.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_formats_drawn.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
