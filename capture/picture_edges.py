"""Where exactly Excel's Insert Picture dialog starts marking a picture, around 220.5 ppi.

    uv run python -m capture.picture_edges mac                      # captures/picture_edges.tsv
    uv run python -m capture.picture_edges write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.picture_edges read JOB_DIR RESULT_DIR  # windows/picture_edges.tsv

``picture_bands`` found Excel for Windows marking a picture of 220.55 dpi but not one of 220.22,
and Excel for Mac marking one shown at 221.54 ppi but not one shown at 220.41 (the Mac's dialog
shows a picture in whole points, rounded down, so it is shown at its pixels over those points).
Here PNGs (``picture_bands``' images, a ``pHYs`` chunk of a given number of pixels per metre)
shown at resolutions between those: on Windows, 200 x 100 px at 220.37 to 220.52 dpi; on the
Mac, at 8661 pixels per metre (219.99 dpi), widths and heights that make the shown resolution
220.32, 220.5, 220.68 or 221.04 across, or 220.68 down only. Inserted and recorded as
``picture_bands`` inserts and records them.
"""

from __future__ import annotations

from pathlib import Path

from capture import cli, picture_bands
from capture.picture_bands import Image

SUITE = "picture_edges"
MAC: dict[str, Image] = {
    "png 612x300": ("png", 8661, 612, 300, 0),
    "png 441x300": ("png", 8661, 441, 300, 0),
    "png 613x300": ("png", 8661, 613, 300, 0),
    "png 614x300": ("png", 8661, 614, 300, 0),
    "png 300x613": ("png", 8661, 300, 613, 0),
}
WINDOWS: dict[str, Image] = {
    "png 8676": ("png", 8676, 200, 100, 0),
    "png 8679": ("png", 8679, 200, 100, 0),
    "png 8681": ("png", 8681, 200, 100, 0),
    "png 8682": ("png", 8682, 200, 100, 0),
}


def mac() -> Path:
    """The Mac capture: ``tests/captures/picture_edges.tsv``."""
    return picture_bands.mac(SUITE, MAC)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    return picture_bands.windows_write(job_id, out, SUITE, WINDOWS)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/picture_edges.tsv`` and its job."""
    return picture_bands.windows_read(job, result, SUITE, WINDOWS)


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
