"""A capture suite's workbooks kept as one archive, ``<suite>.tar.xz``.

    uv run python -m capture.archives list              # each archive, its workbooks and sizes
    uv run python -m capture.archives pack FOLDER...    # FOLDER.tar.xz in each folder's place

``tar xf <suite>.tar.xz`` gives the workbooks, which open as any others: their parts are stored
uncompressed, so that the archive compresses what they share. An archive is the same bytes from the
same files under one version of liblzma: its members sorted, without owners, every date fixed.
Scripts and tests read a suite through :func:`folder`, packed or not.
"""

from __future__ import annotations

import functools
import io
import lzma
import shutil
import tarfile
import tempfile
import zipfile
from pathlib import Path

from capture import cli

TESTS = Path(__file__).resolve().parents[1] / "tests"
FILES = TESTS / "files"
SUFFIX = ".tar.xz"
WORKBOOKS = (".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb")
_DATE = (1980, 1, 1, 0, 0, 0)
_UNPACKED: list[tempfile.TemporaryDirectory[str]] = []  # each removed as the process ends


def plain(data: bytes) -> bytes:
    """A workbook with its parts as they are, in their order, stored uncompressed and undated."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for held in src.infolist():
            info = zipfile.ZipInfo(held.filename, _DATE)
            info.create_system = 0  # as Excel's, on every platform
            dst.writestr(info, src.read(held))
    return out.getvalue()


def packed(files: dict[str, bytes]) -> bytes:
    """The archive of ``files``, by name."""
    out = io.BytesIO()
    with tarfile.open(fileobj=out, mode="w", format=tarfile.USTAR_FORMAT) as tar:
        for name in sorted(files):
            data = plain(files[name]) if name.endswith(WORKBOOKS) else files[name]
            info = tarfile.TarInfo(name)  # no owner, dated 1970, readable by all
            info.size = len(data)
            tar.addfile(info, io.BytesIO(data))
    return lzma.compress(out.getvalue(), preset=9)


def members(archive: Path) -> dict[str, bytes]:
    """An archive's files, by name."""
    out = {}
    with tarfile.open(archive) as tar:
        for info in tar:
            held = tar.extractfile(info)
            if held is None or Path(info.name).name != info.name:
                raise ValueError(f"{archive.name}: {info.name!r} is not a file of its own")
            out[info.name] = held.read()
    return out


def pack(suite: Path) -> Path:
    """Put the archive of the folder ``suite`` in its place."""
    archive = suite.with_name(suite.name + SUFFIX)
    archive.write_bytes(packed({p.name: p.read_bytes() for p in suite.iterdir()}))
    shutil.rmtree(suite)
    return archive


@functools.cache
def folder(suite: Path) -> Path:
    """The folder of a suite's files: ``suite`` itself, or its archive unpacked for this process."""
    if suite.is_dir():
        return suite
    files = members(suite.with_name(suite.name + SUFFIX))
    _UNPACKED.append(tempfile.TemporaryDirectory(prefix="xlio-captures-"))
    out = Path(_UNPACKED[-1].name) / suite.name
    out.mkdir()
    for name, data in files.items():
        (out / name).write_bytes(data)
    return out


def every_archive() -> list[Path]:
    """Every archive of the tests' files."""
    return sorted(FILES.rglob(f"*{SUFFIX}"))


def every_workbook(suffixes: tuple[str, ...] = WORKBOOKS, root: Path = FILES) -> list[Path]:
    """Every workbook under ``root``, those in archives unpacked for this process.

    In the order of :func:`label`, the same in every process, as the folder an archive is unpacked
    in is not.
    """
    loose = [p for p in root.rglob("*") if p.suffix in suffixes]
    suites = [folder(a.with_name(a.name.removesuffix(SUFFIX))) for a in every_archive()]
    packed_ones = [p for s in suites for p in s.iterdir() if p.suffix in suffixes]
    return sorted([*loose, *packed_ones], key=label)


def label(path: Path) -> str:
    """A workbook by its suite's folder and its name, whether it is in an archive or not."""
    return f"{path.parent.name}/{path.name}"


def _list() -> None:
    for archive in every_archive():
        books = [d for n, d in members(archive).items() if n.endswith(WORKBOOKS)]
        print(f"{archive.relative_to(FILES)}: {len(books)} workbooks, "
              f"{sum(map(len, books)):,} bytes in {archive.stat().st_size:,}")  # fmt: skip


def _pack(folders: list[str]) -> None:
    for name in folders:
        print(pack(Path(name)))


if __name__ == "__main__":
    cli.main(__doc__, {
        "list": (_list, [], "each archive, its workbooks and sizes"),
        "pack": (_pack, ["folders..."], "put each folder's archive in its place"),
    })  # fmt: skip
