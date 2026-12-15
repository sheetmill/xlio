"""Every element of a pivot style that covers each cell of a pivot table, and their order.

    uv run python -m capture.pivot_layers write TABLE JOB_ID OUT_DIR     # one Windows job
    uv run python -m capture.pivot_layers read TABLE JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_layers write-alone TABLE JOB_ID OUT_DIR
    uv run python -m capture.pivot_layers read-alone TABLE JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_layers write-more TABLE JOB_ID OUT_DIR
    uv run python -m capture.pivot_layers read-more TABLE JOB_DIR RESULT_DIR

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

The second suite (``pivot_layers_alone_<table>``) gives each case a style listing one element
alone, so that it shows wherever it applies whatever lies above it elsewhere: each element's
extent, where the first suite shows only what the order leaves visible.

The third (``pivot_layers_more_<table>``, :data:`MORE`) takes the same methods to blank lines
after items (compact form peeled and alone, tabular form alone), to stripes wider than one line
(the two stripes of rows, or of columns, listed together, sizes 1 to 3), and to the style's row
and column headers and last column not shown (each element alone).
"""

from __future__ import annotations

import json
from collections.abc import Sequence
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


def _alone(table: str) -> dict[str, list[str]]:
    """Each case of the second suite: the one element its style lists."""
    return {f"{table}_alone_{name}": [name] for name in ORDER}


def cases() -> list[int]:
    """Each case's ``k``: how many elements at the top of :data:`ORDER` it leaves out."""
    return list(range(len(ORDER) + 1))


def _kept(table: str, alone: bool) -> dict[str, Sequence[str]]:
    if alone:
        return _alone(table)
    return {f"{table}_{k:02d}": ORDER[: len(ORDER) - k] for k in cases()}


def bases(table: str, folder: Path, alone: bool = False) -> dict[str, Path]:
    """Each case's base for ``table`` written into ``folder``."""
    folder.mkdir(parents=True, exist_ok=True)
    data = (FILES / BASES[TABLES[table][0]]).read_bytes()
    out = {}
    for case, kept in _kept(table, alone).items():
        path = folder / f"{case}.xlsx"
        path.write_bytes(_probe(data, True, True, kept=kept, borders=True))
        out[case] = path
    return out


_BLANK = [{"field": "Region", "blank_line": True}]
_SIZES = {"21": (2, 1), "12": (1, 2), "23": (2, 3), "31": (3, 1)}


def _peeled() -> dict[str, tuple[Sequence[str], dict[str, int]]]:
    return {f"peel_{k:02d}": (ORDER[: len(ORDER) - k], {}) for k in cases()}


def _alone_each() -> dict[str, tuple[Sequence[str], dict[str, int]]]:
    return {f"alone_{name}": ([name], {}) for name in ORDER}


def _bands(kind: str) -> dict[str, tuple[Sequence[str], dict[str, int]]]:
    first, second = f"first{kind}Stripe", f"second{kind}Stripe"
    out: dict[str, tuple[Sequence[str], dict[str, int]]] = {
        f"bands_{key}": ([first, second], {first: a, second: b}) for key, (a, b) in _SIZES.items()
    }
    out["alone_first2"] = ([first], {first: 2})
    out["alone_second2"] = ([second], {second: 2})
    return out


MORE: dict[
    str, tuple[str, list[dict[str, object]], bool, dict[str, tuple[Sequence[str], dict[str, int]]]]
] = {
    # table: base, settings, the style's headers and last column shown, cases (elements, sizes)
    "blank_compact": ("compact", _BLANK, True, {**_peeled(), **_alone_each()}),
    "blank_tabular": ("tabular", _BLANK, True, _alone_each()),
    "bands_rows": ("deep", _DEEP, True, _bands("Row")),
    "bands_columns": ("columns", [], True, _bands("Column")),
    "flags_off_deep": ("deep", _DEEP, False, _alone_each()),
    "flags_off_columns": ("columns", [], False, _alone_each()),
}


def more_bases(table: str, folder: Path) -> dict[str, Path]:
    """Each case's base for one table of the third suite, written into ``folder``."""
    folder.mkdir(parents=True, exist_ok=True)
    base, _, flags, which = MORE[table]
    data = (FILES / BASES[base]).read_bytes()
    out = {}
    for case, (kept, sizes) in which.items():
        out[f"{table}_{case}"] = path = folder / f"{table}_{case}.xlsx"
        path.write_bytes(_probe(data, True, True, flags, kept=kept, borders=True, sizes=sizes))
    return out


def _more_steps(table: str) -> dict[str, list[dict[str, object]]]:
    read = {"op": "read_format", "range": f"Pivot!{RANGE}", "props": _props(), "display": True}
    _, settings, _, which = MORE[table]
    steps: list[dict[str, object]] = []
    if settings:
        steps = [
            {"op": "pivot_settings", "pivot": "PT", "settings": settings},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return {f"{table}_{case}": [*steps, read] for case in which}


def more_write(table: str, job_id: str, out: Path) -> Path:
    """The third suite's Windows job for one table."""
    purpose = (
        f"{SUITE}: open each workbook (a pivot table whose style lists some elements, some of "
        "them with a band size), read each cell's displayed fill and borders"
    )
    return apply_job.write(job_id, out, purpose, _more_steps(table),
                           more_bases(table, out / f"{job_id}.b"))  # fmt: skip


def more_read(table: str, job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_layers_more_<table>.tsv`` and its job."""
    return windows_read(table, job, result, steps=_more_steps(table), suite="more")


def _props() -> list[str]:
    edges = [f"borders.{e}.{p}" for e in EDGES for p in ("line_style", "weight", "color")]
    return ["interior.color", "interior.pattern", *edges]


def _steps(table: str, alone: bool = False) -> dict[str, list[dict[str, object]]]:
    read = {"op": "read_format", "range": f"Pivot!{RANGE}", "props": _props(), "display": True}
    settings = TABLES[table][1]
    steps: list[dict[str, object]] = []
    if settings:
        steps = [
            {"op": "pivot_settings", "pivot": "PT", "settings": settings},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return {case: [*steps, read] for case in _kept(table, alone)}


def windows_write(table: str, job_id: str, out: Path, alone: bool = False) -> Path:
    """The Windows job's folder for one table."""
    purpose = (
        f"{SUITE}: open each workbook (a pivot table whose style lists "
        + ("one element, another from case to case" if alone
           else "fewer elements from case to case")
        + "), read each cell's displayed fill and borders"
    )  # fmt: skip
    return apply_job.write(job_id, out, purpose, _steps(table, alone),
                           bases(table, out / f"{job_id}.b", alone))  # fmt: skip


def alone_write(table: str, job_id: str, out: Path) -> Path:
    """The second suite's Windows job for one table."""
    return windows_write(table, job_id, out, True)


def alone_read(table: str, job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_layers_alone_<table>.tsv`` and its job."""
    return windows_read(table, job, result, True)


def _edge(cell: dict[str, object], edge: str) -> str:
    style = cell.get(f"borders.{edge}.line_style")
    value = cell.get(f"borders.{edge}.color")
    if style in (-4142, "xlNone", None) or not isinstance(value, (int, float)):
        return "-"
    v = int(value)
    rgb = f"{v & 0xFF:02X}{(v >> 8) & 0xFF:02X}{(v >> 16) & 0xFF:02X}"
    return f"{ELEMENTS.get(rgb, rgb)}:{cell.get(f'borders.{edge}.weight')}"


def windows_read(
    table: str,
    job: Path,
    result: Path,
    alone: bool = False,
    steps: dict[str, list[dict[str, object]]] | None = None,
    suite: str = "",
) -> Path:
    """``tests/captures/windows/pivot_layers_<table>.tsv`` and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        raise SystemExit(f"the job did not end ok: {outcome.get('status')!r}")
    lines = []
    steps = steps if steps is not None else _steps(table, alone)
    for case, wb in zip(steps, outcome["workbooks"], strict=True):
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
    kind = "more" if suite else ("alone" if alone else "")
    suite = f"{SUITE}_{kind}_{table}" if kind else f"{SUITE}_{table}"
    head = [
        f"# suite: {suite} (capture/pivot_layers.py "
        + (f"write-{kind}, read-{kind}" if kind else "write, read")
        + "); Excel for Windows",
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
        "write-alone": (alone_write, ["table", "job_id", "out:path"], "one table's second job"),
        "read-alone": (alone_read, ["table", "job:path", "result:path"], "read its result"),
        "write-more": (more_write, ["table", "job_id", "out:path"], "one table's third job"),
        "read-more": (more_read, ["table", "job:path", "result:path"], "read its result"),
    })  # fmt: skip
