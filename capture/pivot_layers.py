"""Every element of a pivot style that covers each cell of a pivot table, and their order.

    uv run python -m capture.pivot_layers write TABLE JOB_ID OUT_DIR     # one Windows job
    uv run python -m capture.pivot_layers read TABLE JOB_DIR RESULT_DIR  # windows/<suite>.tsv

``capture/pivot_regions.py`` reads which element Excel draws on top in each cell. This suite
reads the ones beneath: each case gives a table the style ``Probe`` of that capture (each
element a solid fill of its own color) with its top ``k`` elements left out (:data:`ORDER`, the
order tested, bottom first; ``k`` from 0 to 28), so the elements beneath show where nothing
above them is listed, and each element's format also sets a border in its color (medium outer
edges, thin inner lines). Where the order holds, the cases show each cell's every element in
turn, each where it is the highest still listed; where it does not, a cell shows an element
below one still listed that covers it.

One job per table (:data:`TABLES`): compact, outline and tabular form with both stripes
shown, two column fields with both stripes, and four row fields in tabular form (subtotal lines at
three depths), the last laid out by Excel (``pivot_settings``, ``refresh_pivot``) before its
reading. Each case is opened and every cell of A1:J56 on sheet ``Pivot`` is read while open (the
job's ``read_format`` with ``display``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md):
its fill and its four edges' line style, weight and color. Recorded per cell: the element whose
fill it shows (``none`` for no fill), then each edge as ``element:weight`` (``-`` for none).
"""

from __future__ import annotations

import json
from pathlib import Path

from capture import apply_job, cli
from capture.paths import write_capture
from capture.pivot_regions import BASES, ELEMENTS, FILES, _named, _probe, _windows_fill
from capture.probe import CAPTURES

SUITE = "pivot_layers"
RANGE = "A1:J56"
EDGES = ("left", "top", "right", "bottom")
COLUMNS = ["case", "cell", "fill", *EDGES]

ORDER: tuple[str, ...] = (
    "wholeTable",
    "firstColumnStripe",
    "secondColumnStripe",
    "firstRowStripe",
    "secondRowStripe",
    "headerRow",
    "firstColumn",
    "firstHeaderCell",
    "lastHeaderCell",
    "firstTotalCell",
    "lastTotalCell",
    "firstSubtotalColumn",
    "secondSubtotalColumn",
    "thirdSubtotalColumn",
    "firstSubtotalRow",
    "secondSubtotalRow",
    "thirdSubtotalRow",
    "blankRow",
    "firstColumnSubheading",
    "secondColumnSubheading",
    "thirdColumnSubheading",
    "firstRowSubheading",
    "secondRowSubheading",
    "thirdRowSubheading",
    "pageFieldLabels",
    "pageFieldValues",
    "lastColumn",
    "totalRow",
)
"""The order tested, bottom first: ECMA-376's order of the element types, but the stripes, the
header row and the first column beneath the rest, and the last column and the total row over
everything."""

_DEEP = [
    {"row_axis_layout": "tabular"},
    {"field": "Size", "orientation": "rows", "position": 4},
]
TABLES: dict[str, tuple[str, list[dict[str, object]]]] = {
    # table: base (capture/pivot_regions.py's BASES), settings applied before the reading
    "compact": ("compact", []),
    "outline": ("outline", []),
    "tabular": ("tabular", []),
    "columns": ("columns", []),
    "deep_tabular": ("deep", _DEEP),
}


def cases() -> list[int]:
    """Each case's ``k``: how many elements at the top of :data:`ORDER` it leaves out."""
    return list(range(len(ORDER) + 1))


def bases(table: str, folder: Path) -> dict[str, Path]:
    """Each case's base for ``table`` written into ``folder``."""
    folder.mkdir(parents=True, exist_ok=True)
    data = (FILES / BASES[TABLES[table][0]]).read_bytes()
    out = {}
    for k in cases():
        kept = ORDER[: len(ORDER) - k]
        path = folder / f"{table}_{k:02d}.xlsx"
        path.write_bytes(_probe(data, True, True, kept=kept, borders=True))
        out[f"{table}_{k:02d}"] = path
    return out


def _props() -> list[str]:
    edges = [f"borders.{e}.{p}" for e in EDGES for p in ("line_style", "weight", "color")]
    return ["interior.color", "interior.pattern", *edges]


def _steps(table: str) -> dict[str, list[dict[str, object]]]:
    read = {"op": "read_format", "range": f"Pivot!{RANGE}", "props": _props(), "display": True}
    settings = TABLES[table][1]
    steps: list[dict[str, object]] = []
    if settings:
        steps = [
            {"op": "pivot_settings", "pivot": "PT", "settings": settings},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return {f"{table}_{k:02d}": [*steps, read] for k in cases()}


def windows_write(table: str, job_id: str, out: Path) -> Path:
    """The Windows job's folder for one table."""
    purpose = (
        f"{SUITE}: open each workbook (a pivot table whose style lists fewer elements from case "
        "to case), read each cell's displayed fill and borders"
    )
    return apply_job.write(job_id, out, purpose, _steps(table), bases(table, out / f"{job_id}.b"))


def _edge(cell: dict[str, object], edge: str) -> str:
    style = cell.get(f"borders.{edge}.line_style")
    value = cell.get(f"borders.{edge}.color")
    if style in (-4142, "xlNone", None) or not isinstance(value, (int, float)):
        return "-"
    v = int(value)
    rgb = f"{v & 0xFF:02X}{(v >> 8) & 0xFF:02X}{(v >> 16) & 0xFF:02X}"
    return f"{ELEMENTS.get(rgb, rgb)}:{cell.get(f'borders.{edge}.weight')}"


def windows_read(table: str, job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_layers_<table>.tsv`` and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        raise SystemExit(f"the job did not end ok: {outcome.get('status')!r}")
    lines = []
    for case, wb in zip(_steps(table), outcome["workbooks"], strict=True):
        failed = next((st for st in wb["steps"] if st["status"] != "ok"), None)
        if failed is not None:
            error = str(failed.get("result") or failed["status"]).replace("\t", " ")[:200]
            lines.append("\t".join([case, "", "refused: " + error.replace("\n", " ")]))
            continue
        step = next(st for st in wb["steps"] if st.get("op") == "read_format")
        for r, row in enumerate(step["result"]["cells"]):
            for c, cell in enumerate(row):
                fill = _named(_windows_fill(cell))
                edges = [_edge(cell, e) for e in EDGES]
                if fill == "none" and edges == ["-"] * 4:
                    continue  # outside the table
                name = f"{chr(ord('A') + c)}{r + 1}"
                lines.append("\t".join([case, name, fill, *edges]))
    suite = f"{SUITE}_{table}"
    head = [
        f"# suite: {suite} (capture/pivot_layers.py write, read); Excel for Windows",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in json.dumps(outcome.get("header", {}), indent=2).splitlines()),
        "# method: the job beside this file opens each case's base (written by",
        "#   capture/pivot_layers.py) and reads each cell's displayed fill and edges",
        "#   (read_format, display); cells with neither are left out",
        "\t".join(COLUMNS),
    ]
    folder = CAPTURES / "windows"
    write_capture(folder / f"{suite}.tsv", head + lines)
    (folder / f"{suite}.job.json").write_text(
        (job / "job.json").read_text(encoding="utf-8"), encoding="utf-8"
    )
    return folder / f"{suite}.tsv"


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["table", "job_id", "out:path"], "write one table's job"),
        "read": (windows_read, ["table", "job:path", "result:path"], "read its result"),
    })  # fmt: skip
