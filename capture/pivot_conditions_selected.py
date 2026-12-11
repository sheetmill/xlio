"""Which of a pivot table's values a rule made over selected cells is for, by Excel's dialog.

    uv run python -m capture.pivot_conditions_selected write JOB_ID OUT_DIR PART     # a Windows job
    uv run python -m capture.pivot_conditions_selected read JOB_DIR RESULT_DIR PART  # its .tsv

``SELECTED``: the tables of capture ``pivot_conditions``, built anew without rules, and one of
them copied beside itself; in each, cells selected and a rule given them by a person's keys in
Home > Conditional Formatting > New Rule, the dialog's first choice, Selected cells, kept: one
color scale a selection, and rules by value and by formula. ``CLEARED``: the tables with the rules
of that capture; cells selected and Clear Rules > Clear Rules from Selected Cells, then the table
refreshed. A copy is saved after the rules, and after each step of the second kind, and recorded
as ``capture/pivot_conditions.py`` records its own.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_refresh
from capture import pivot_conditions as conditions
from capture.fixtures import strip
from capture.pivot_conditions import _LOOKS, _OPEN, SAME, _alt, _rule
from capture.pivot_field_moves import Step, _keys
from capture.pivot_load import anonymous

SUITE = "pivot_conditions_selected"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_WAIT = {"wait": 1}
# table: the cells selected, each given a color scale, the dialog's own first choice
SELECTED: dict[str, str] = {
    "one": "B6 B6:B7 C7:C8 B6:D8 B5:D8 B5:D5 B6:D6 B9:C9 D9 D5:D17 B17:D17 D17 B5:D17 B5:C17",
    "one_more": "B6:B16 B5:B17 C8:D10 B7:C11 D8:D9 B16:D17 C16:C17 A6:B6 A5:D17 B4:C6 B5:D19 D6:E6 "
    "A17:D17 D16:D17 B6:C16",
    "two": "B7:C7 B7:B9 C7:D7 B7:D8 F7:F9 F7:G7 B18:E18 B6:G18 B7:G7 E7:F8 B10:C10 G18 B6:C18 "
    "C18:D18 B6:B18",
    # not the lines of an item's name alone (row 5, 6): with one among them the keys stop, as the
    # dialog opens, on a window of no name
    "values_rows": "B7 B7:B8 B7:B11 B15 B15:C16 D7:D8 B41:D42 B7:D7 B13:B16 B7:C7",
    "tabular": "C5 C5:C7 C5:E7 C8 C5:D8 C7:D9 E5:E8 C17:E17 E17 C5:E17 C16:E17 B5:C5 C8:D8",
    "alone": "B4 B4:B6 B4:B7 B6:B7 B5",
    "columns": "B6 B6:D6 C6:E6 D6:D8 D6:G6 B9:C9 D9 G6:H7 B6:H6 B6:H9 F8:H9 H9 B6:G8 D9:H9",
    "deep": "B6:B7 B7:B8 B5:B8 B4:B7 B4 B12:B15 B32:B34 B4:B13 B8",
    "page": "B5 B4:B8 A1:B5",
    "beside": "B6:K8 D6:H6 I6:J8",  # two tables, A3:D17 and H3:K17
    "by_formula": "",  # _BY's
}
_FORMULA = (
    _alt("s"), _WAIT, {"key": "end"}, {"wait": 2}, _alt("o"), _WAIT, "=B6>100", _alt("f"),
    {"wait": 2}, _alt("o"), _WAIT, "Bold", {"key": "enter"}, _WAIT, {"key": "tab"},
)  # fmt: skip
_BY: dict[str, list[Step]] = {
    "by_formula": [_keys(c, *_OPEN, *_FORMULA, {"picture": "formula"}, {"key": "enter"}, _WAIT)
            for c in ("B6:C6", "B10:B12")] + [_keys("C6:C7", *_OPEN, *_LOOKS["than"],
                                                   {"key": "enter"}, _WAIT)],
}  # fmt: skip
_BESIDE: Step = {"op": "copy_range", "range": "Pivot!A3:D17", "destination": "Pivot!H3"}
_CLEAR = ({"key": "alt"}, _WAIT, "h", _WAIT, "l", _WAIT, "c", _WAIT, "s", _WAIT)
# case: (its table, the cells whose rules are cleared)
CLEARED: dict[str, tuple[str, str]] = {
    "clear_cell": ("one", "B7"), "clear_block": ("one", "B6:C8"),
    "clear_row": ("one", "B9:D9"),
    "clear_table": ("one", "B5:D17"),
    "clear_more": ("one", "A4:F20"),
    "clear_all": ("alone", "B4:B7"),
    "clear_one": ("alone", "B5"),
}  # fmt: skip


PARTS: dict[str, tuple[str, ...]] = {  # a job each, a hundred dialogs being many for one
    "1": ("one", "one_more", "two"), "2": ("values_rows", "tabular", "alone"),
    "3": ("columns", "deep", "page", "beside"), "4": (*CLEARED, "by_formula"),
}  # fmt: skip


def _layout(name: str) -> str:
    return {"one_more": "one", "beside": "one", "by_formula": "one"}.get(name, name)


def _steps(part: str) -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for name, cells in SELECTED.items():
        build = conditions.LAYOUTS[_layout(name)][0]
        out[name] = [
            *build, *([_BESIDE] if name == "beside" else []),
            {"op": "save_as", "name": f"{name}.0.xlsx", "format": "xlsx"},
            *(_rule(c, "selection", "scale") for c in cells.split()), *_BY.get(name, []),
        ]  # fmt: skip
    for case, (_, cells) in CLEARED.items():
        copy: Step = {"op": "save_as", "name": f"{case}.1.xlsx", "format": "xlsx"}
        out[case] = [_keys(cells, *_CLEAR), copy, *SAME]
    return {name: out[name] for name in PARTS[part]}


def bases(folder: Path, part: str) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for name in PARTS[part]:
        if name in CLEARED:
            out[name] = conditions.FILES / f"{CLEARED[name][0]}.xlsx"
            continue
        out[name] = folder / f"{SUITE}_{name}.xlsx"
        pivot_refresh._book(out[name], conditions._DATA)
    return out


def windows_write(job_id: str, out: Path, part: str) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}_{part}: build a pivot table and give selected cells conditional formats by the "
        "New Formatting Rule dialog's keys, or clear the rules of selected cells and refresh it"
    )
    return apply_job.write(job_id, out, purpose, _steps(part),
                           bases(out / f"{job_id}.bases", part))  # fmt: skip


def windows_read(job: Path, result: Path, part: str) -> Path:
    """``windows/pivot_conditions_selected_<part>.tsv``, its job, and the tables."""
    FILES.mkdir(parents=True, exist_ok=True)
    for name in (n for n in PARTS[part] if n in SELECTED):
        data = (result / "artifacts" / f"{name}.0.xlsx").read_bytes()
        (FILES / f"{name}.xlsx").write_bytes(strip(anonymous(data)))
    method = [
        "method: the job beside this file builds each table (kept stripped before its rules as",
        "  tests/files/pivot_conditions_selected/<table>.xlsx) and gives selected cells rules by",
        "  keys in the New Formatting Rule dialog (press_keys), or opens a table of",
        "  tests/files/pivot_conditions/, clears the rules of selected cells by the ribbon's keys",
        "  (recorded as 1) and refreshes it (2), and saves an .xlsx copy",
    ]

    def every(case: str, data: bytes) -> list[list[str]]:
        if case not in CLEARED:
            return conditions.records(data)
        first = (result / "artifacts" / f"{case}.1.xlsx").read_bytes()
        return [[f"{n}:{row[0]}", *row[1:]] for n, copy in ((1, first), (2, data))
                for row in conditions.records(copy)]  # fmt: skip

    generator = "capture/pivot_conditions_selected.py"
    return apply_job.read(f"{SUITE}_{part}", generator, method, job, result,
                          _steps(part), conditions.records, case_records=every)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path", "part"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path", "part"], "read its result"),
    })  # fmt: skip
