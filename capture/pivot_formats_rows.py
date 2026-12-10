"""What Excel formats refreshing pivot tables with formats of their own and the values field on
the rows: first, between the row fields and last, in every form.

    uv run python -m capture.pivot_formats_rows write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_formats_rows read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_formats_rows mac                      # <suite>.tsv

Each case's base is the table of ``tests/files/pivot_options/rc.xlsx`` (Region and Product on the
rows, Year on the columns, Sum and Count of Amount) with its values field moved to the rows as
``capture/pivot_options.py`` writes it, its fields' form and the table's own ``compact`` and
``outline`` (the values field's form) as the case says, and Year moved to the page axis in the
``page`` cases (``capture/pivot_values_rows.py``). Four format records are written into it, drawn
from a seeded generator (:func:`areas`): every kind of area, the references, their items and
flags, ``outline``, ``collapsedLevelsAreSubtotals`` and ``offset``. Each record sets a property of
its own (a fill, a bold font, a number format, a border), so that each shows where they overlap.
Each case is opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an
operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, each
cell's format and border resolved (``capture.pivot_formats.bordered``).
"""

from __future__ import annotations

import io
import random
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_formats, pivot_options, pivot_refresh, pivot_totals
from capture.pivot_formats import Area
from capture.pivot_values_rows import _to_page

SUITE = "pivot_formats_rows"
_V = 4294967294  # the values field
_DXFS = ("red", "bold", "fmt:0.000", "box_thin")
# form: (the table's attributes, each field's)
FORMS = {
    "compact": ("", ""),  # the values field's names beside their blocks' first lines
    "menu": (' outline="1" outlineData="1"', ""),  # as Excel's menus write compact form
    "outline": (' compact="0" outline="1" outlineData="1" compactData="0"', ' compact="0"'),
    "outline_beside": (' compact="0" compactData="0"', ' compact="0"'),
    "tabular": (' compact="0" compactData="0"', ' compact="0" outline="0"'),
    "tabular_own": (' compact="0" outline="1" compactData="0"', ' compact="0" outline="0"'),
}
PLACES = {"first": 0, "between": 1, "last": 2}
# case: (form, the values field's position, Year on the page axis, seed)
CASES: dict[str, tuple[str, int, bool, int]] = {
    f"{form}_{place}{'_page' if page else ''}_{n}": (form, at, page, n)
    for form in FORMS
    for place, at in PLACES.items()
    for page in (False, True)
    if not page or form in ("menu", "tabular")
    for n in range(3)
}


def areas(case: str) -> list[Area]:
    """The case's four areas, drawn from a generator seeded by its name."""
    _, _, page, _ = CASES[case]
    draw = random.Random(case)

    def flag(chance: float) -> bool:
        return draw.random() < chance

    def reference(field: int, count: int, flags: str = "") -> tuple[int, list[int] | None, str]:
        xs = sorted(draw.sample(range(count), draw.randint(1, count - 1)))
        return field, None if flag(0.25) else xs, flags

    out: list[Area] = []
    while len(out) < len(_DXFS):
        values = flag(0.5)
        kind = draw.choice(["items"] * 7 + ["grand", "grand", "grand_column", "area"])
        base = "" if values else 'dataOnly="0" labelOnly="1" '
        own = "" if flag(0.5) else 'outline="0" '
        refs: list[tuple[int, list[int] | None, str]] = []
        if kind == "area":
            which = draw.choice(["all", "origin", "topRight", "button"])
            if which == "button":
                field = draw.choice([-2, 0, 1])
                attrs = (f'field="{field}" type="button" dataOnly="0" labelOnly="1" outline="0" '
                         'axis="axisRow" fieldPosition="0"')  # fmt: skip
            elif which == "all":
                attrs = f'type="all" {base}outline="0" fieldPosition="0"'
            else:
                attrs = f'type="{which}" dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
            out.append((attrs, []))
            continue
        if kind == "grand":
            if flag(0.7):
                refs.append(reference(_V, 2, 'selected="0"'))
            if flag(0.3):
                refs.append(reference(0, 3, 'selected="0"'))
            attrs = f'field="0" {base}grandRow="1" outline="0" axis="axisRow" fieldPosition="0"'
        elif kind == "grand_column":
            attrs = f'{base}grandCol="1" outline="0" fieldPosition="0"'
            if values and flag(0.6):
                refs.append(reference(_V, 2, 'selected="0"'))
        else:
            levels = [f for f in (_V, 0, 1) if flag(0.6)] or [draw.choice([_V, 0, 1])]
            order = [0, 1]
            order.insert(CASES[case][1], _V)
            deepest = max(levels, key=order.index)
            flagged = None
            if flag(0.25) and (real := [f for f in levels if f != _V]):
                flagged = max(real)
            for f in levels:
                more = []
                if not (f == deepest if not values or flag(0.8) else flag(0.5)):
                    more.append('selected="0"')
                if f == flagged:
                    more.append('defaultSubtotal="1"')
                refs.append(reference(f, {_V: 2, 0: 3, 1: 4}[f], " ".join(more)))
            if values and not page and flag(0.25):
                refs.append((2, [draw.randint(0, 1)], 'selected="0"'))
            if page and flag(0.3):
                refs.append((2, [draw.randint(0, 1)] if flag(0.5) else None, 'selected="0"'))
            collapsed = ""
            if values and own == "" and flag(0.4) and _V in levels:
                collapsed = 'collapsedLevelsAreSubtotals="1" '
            offset = ""
            if not values and flag(0.3):
                offset = f'offset="{draw.choice(["A1", "IV1", "A2", "IV256", "A256", "A1:IV2"])}" '
            attrs = f'{base}{own}{collapsed}{offset}fieldPosition="0"'
        out.append((attrs, sorted(refs, key=lambda r: -1 if r[0] == _V else r[0])))
    return out


def _base(case: str) -> bytes:
    form, position, page, _ = CASES[case]
    table, field = FORMS[form]
    out = io.BytesIO()
    with zipfile.ZipFile(pivot_options.FILES / "rc.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = pivot_options.patch(body.decode("utf-8"), [("values_at", "rows", position)])
                if page:
                    xml = _to_page(xml, pivot_options.FIELDS.index("Year"))
                xml, n = re.subn(r'(\sindent="\d+")', rf"\1{table}", xml, count=1)
                assert n == 1
                xml = re.sub(r"<pivotField\b((?:\s+(?:axis|dataField)=\"[^\"]*\")*)",
                             rf"<pivotField\1{field}", xml)  # fmt: skip
                records = "".join(f'<format dxfId="{k}">{pivot_formats.area(a)}</format>'
                                  for k, a in enumerate(areas(case)))  # fmt: skip
                xml = xml.replace("</dataFields>", f'</dataFields><formats count="{len(_DXFS)}">'
                                  f"{records}</formats>")  # fmt: skip
                body = xml.encode("utf-8")
            elif info.filename == "xl/styles.xml":
                styles = body.decode("utf-8")
                dxfs = "".join(map(pivot_formats.dxf, _DXFS))
                styles, n = re.subn(r'<dxfs count="0"/>', f'<dxfs count="{len(_DXFS)}">{dxfs}'
                                    "</dxfs>", styles)  # fmt: skip
                assert n == 1
                body = styles.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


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
        f"{SUITE}: open a workbook whose pivot table has formats of its own and its values field "
        "on the rows, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_formats_rows.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_formats_rows.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_formats_rows.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_formats_rows.tsv``."""
    method = (
        "each case's base (written by capture/pivot_formats_rows.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_formats_rows.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
