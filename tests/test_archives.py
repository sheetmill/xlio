"""The archives of workbooks the tests start from, as ``capture/archives.py`` packs them."""

from __future__ import annotations

import io
import lzma
import tarfile
import zipfile

import pytest
from capture import archives

ARCHIVES = archives.every_archive()


def test_there_is_an_archive():
    assert ARCHIVES


@pytest.mark.parametrize("path", ARCHIVES, ids=lambda p: p.name)
def test_an_archive_is_packed_as_the_script_packs_it(path):
    """The same bytes again, but for what another version of liblzma compresses otherwise."""
    files = archives.members(path)
    assert lzma.decompress(archives.packed(files)) == lzma.decompress(path.read_bytes())
    for name, data in files.items():
        if name.endswith(archives.WORKBOOKS):
            with zipfile.ZipFile(io.BytesIO(data)) as book:
                assert {i.compress_type for i in book.infolist()} == {zipfile.ZIP_STORED}


def test_the_workbooks_of_archives_are_among_those_the_guards_read():
    held = {p.name for p in archives.every_workbook()}
    for path in ARCHIVES:
        assert {n for n in archives.members(path) if n.endswith(archives.WORKBOOKS)} <= held


def test_a_member_in_a_folder_is_refused(tmp_path):
    path = tmp_path / "x.tar.xz"
    with tarfile.open(path, "w:xz") as tar:
        tar.addfile(tarfile.TarInfo("../x.xlsx"))
    with pytest.raises(ValueError, match="not a file of its own"):
        archives.members(path)
