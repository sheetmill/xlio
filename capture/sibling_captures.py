"""Captures another package of the family made, copied unchanged.

    uv run python -m capture.sibling_captures copy XLCRAFT

Copies ``FILES``, and the workbooks ``BOOKS``, as committed in a checkout of `xlcraft
<https://github.com/sheetmill/xlcraft>`_ (``git show HEAD:tests/captures/...``), byte for byte,
into ``tests/captures/xlcraft/`` and ``tests/files/xlcraft/``, where its own scripts
(``capture/chart_data_rule.py``, ``chart_change.py``, ``chart_copy.py``, ``drawing_cut.py`` and
``chart_defaults.py`` there) say how Excel was driven. Drives nothing itself.
"""

from __future__ import annotations

import subprocess
from pathlib import Path

from capture import cli

ROOT = Path(__file__).resolve().parent.parent / "tests" / "captures" / "xlcraft"
FILES = ("chart_data_rule_mac.tsv", "windows/chart_data_rule.tsv",
         "windows/chart_data_rule.job.json", "chart_change_mac.tsv", "windows/chart_change.tsv",
         "windows/chart_change.job.json", "chart_copy_mac.tsv", "windows/chart_copy.tsv",
         "windows/chart_copy.job.json", "drawing_cut_mac.tsv", "windows/drawing_cut.tsv",
         "windows/drawing_cut.job.json", "chart_defaults_mac.tsv", "windows/chart_defaults.tsv",
         "windows/chart_defaults.job.json")  # fmt: skip

BOOKS = ("chart_change_excel_mac.xlsx", "chart_copy_base.xlsx", "drawing_cut_base.xlsx")
BOOKS_ROOT = ROOT.parent.parent / "files" / "xlcraft"


def copy(xlcraft: Path) -> Path:
    """The files as committed at the checkout's HEAD."""
    for name in (*FILES, *BOOKS):
        done = subprocess.run(["git", "-C", str(xlcraft), "show", f"HEAD:tests/captures/{name}"],
                              capture_output=True, check=True)  # fmt: skip
        path = (BOOKS_ROOT if name in BOOKS else ROOT) / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(done.stdout)
    return ROOT


if __name__ == "__main__":
    cli.main(__doc__, {
        "copy": (copy, ["xlcraft:path"], "copy xlcraft's committed captures"),
    })  # fmt: skip
