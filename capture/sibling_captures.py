"""Captures another package of the family made, copied unchanged.

    uv run python -m capture.sibling_captures copy XLCRAFT

Copies ``FILES`` as committed in a checkout of `xlcraft <https://github.com/sheetmill/xlcraft>`_
(``git show HEAD:tests/captures/...``), byte for byte, into ``tests/captures/xlcraft/``, where its
own script (``capture/chart_data_rule.py`` there) says how Excel was driven. Drives nothing itself.
"""

from __future__ import annotations

import subprocess
from pathlib import Path

from capture import cli

ROOT = Path(__file__).resolve().parent.parent / "tests" / "captures" / "xlcraft"
FILES = ("chart_data_rule_mac.tsv", "windows/chart_data_rule.tsv",
         "windows/chart_data_rule.job.json")  # fmt: skip


def copy(xlcraft: Path) -> Path:
    """The files as committed at the checkout's HEAD."""
    for name in FILES:
        done = subprocess.run(["git", "-C", str(xlcraft), "show", f"HEAD:tests/captures/{name}"],
                              capture_output=True, check=True)  # fmt: skip
        path = ROOT / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(done.stdout)
    return ROOT


if __name__ == "__main__":
    cli.main(__doc__, {
        "copy": (copy, ["xlcraft:path"], "copy xlcraft's committed captures"),
    })  # fmt: skip
