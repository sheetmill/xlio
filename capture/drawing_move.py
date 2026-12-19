"""Which drawings go with a block Excel copies, or cuts to another sheet, and what it writes.

    uv run python -m capture.drawing_move write JOB_ID OUT_DIR  # the Windows job
    uv run python -m capture.drawing_move read JOB_DIR RESULT   # windows/drawing_move.tsv
    uv run python -m capture.drawing_move mac                   # tests/captures/drawing_move.tsv

The base is ``tests/files/drawings/drawing_cut_base.xlsx`` with an empty sheet ``Other``: on
``Data``, pictures, shapes, a text box, a group and a chart, each exactly over ``D3:F8`` of its
own twenty rows, moving with its cells, sizing with them or fixed to the sheet. Each case
(``CASES``) copies or cuts the same block of every band through the object model, to ``L`` beside
it or to the same cells of ``Other``, and saves an ``.xlsx`` copy. Recorded per case: the parts'
names, and the drawing parts and their relationships whole. Nothing here drives Excel unless told
to.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_totals
from capture.pivot_load import _one_line

SUITE = "drawing_move"
BOOK = (Path(__file__).resolve().parent.parent / "tests" / "files" / "drawings"
        / "drawing_cut_base.xlsx")  # fmt: skip
BANDS, BAND = 9, 20
_BLOCKS = {"around": "C2:G9", "one_less": "E4:E7", "two_less": "D3:F6", "corner": "D3:D3",
           "middle": "E5:E6"}  # fmt: skip
# case: the act, the block in the first band, and the sheet it goes to
CASES: dict[str, tuple[str, str, str]] = {
    **{f"copy_{name}": ("copy", block, "Data") for name, block in _BLOCKS.items()},
    "copy_around_across": ("copy", _BLOCKS["around"], "Other"),
    "copy_corner_across": ("copy", _BLOCKS["corner"], "Other"),
    **{f"cut_{name}_across": ("cut", block, "Other") for name, block in _BLOCKS.items()},
}


def blocks(case: str) -> list[tuple[str, str]]:
    """Each band's block on ``Data`` and the cell it goes to, with its sheet."""
    _, block, sheet = CASES[case]
    found = re.fullmatch(r"([A-Z])(\d+):([A-Z])(\d+)", block)
    assert found is not None
    out = []
    for k in range(BANDS):
        top, bottom = int(found[2]) + BAND * k, int(found[4]) + BAND * k
        column = found[1] if sheet == "Other" else "L"
        out.append((f"Data!{found[1]}{top}:{found[3]}{bottom}", f"{sheet}!{column}{top}"))
    return out


def base(_: str = "") -> bytes:
    import xlio.edit

    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        package.book.create_sheet("Other", position=1)
        package.save_to(out)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in sorted(z.namelist()):
            out.append(["name", name, ""])
            if re.match(r"xl/(drawings|worksheets/_rels)/", name):
                out.append(["part", name, _one_line(z.read(name).decode())])
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": f"{CASES[case][0]}_range", "range": block, "destination": to}
                   for block, to in blocks(case)] for case in CASES}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: copy or cut blocks of cells under drawings, and save an .xlsx copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "base.xlsx"
    path.write_bytes(base())
    return apply_job.write(job_id, out, purpose, _steps(), path)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/drawing_move.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base (capture/drawing_move.py),",
        "  copies or cuts each band's block through the object model (Range.Copy and Range.Cut",
        "  with a destination), and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/drawing_move.py", method, job, result, _steps(),
                          records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/drawing_move.tsv``."""
    method = (
        "the base (capture/drawing_move.py) opened, each band's block copied (copy range, with a "
        "destination) or cut (cut range, then paste worksheet) through AppleScript, and an .xlsx "
        "copy saved"
    )

    def body(case: str) -> str:
        act, lines = CASES[case][0], ""
        for block, to in blocks(case):
            (a, b), (c, d) = block.split("!"), to.split("!")
            source = f'(range "{b}" of worksheet "{a}" of wb)'
            target = f'(range "{d}" of worksheet "{c}" of wb)'
            if act == "copy":
                lines += f"copy range {source} destination {target}\n"
            else:
                lines += f'cut range {source}\npaste worksheet (worksheet "{c}" of wb) '
                lines += f"destination {target}\n"
        return lines

    return pivot_totals.mac_refreshes(SUITE, "capture/drawing_move.py", list(CASES), base,
                                      lambda _: None, method, records, body=body)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
