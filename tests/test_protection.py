"""Sheet and workbook protection: read, written and hashed as Excel does (capture ``protect``)."""

from __future__ import annotations

import base64
import io
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it

from capture import protect

import xlio
import xlio.edit
from xlio._protection import read_sheet_protection, read_workbook_protection, sheet_element

CAPTURES = Path(__file__).parent / "captures"
FILES = {"mac": CAPTURES / "protect.tsv", "windows": CAPTURES / "windows" / "protect.tsv"}


def _rows(platform: str) -> dict[tuple[str, str], str]:
    lines = FILES[platform].read_text(encoding="utf-8").splitlines()
    rows = [x.split("\t") for x in lines if x and not x.startswith("#")][1:]
    return {(r[0], r[2]): r[3] for r in rows if len(r) == 4}


def _salt(element: str, prefix: str = "") -> bytes:
    attrs = ET.fromstring(element).attrib
    return base64.b64decode(attrs[f"{prefix}SaltValue" if prefix else "saltValue"])


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_excels_protection_reads_and_writes_back_the_same(platform):
    for (case, name), xml in _rows(platform).items():
        if xml == "absent":
            continue
        element = ET.fromstring(xml)
        if name == "sheetProtection":
            protection = read_sheet_protection(element)
            assert sheet_element(protection, "") == xml, case
        else:
            assert read_workbook_protection(element).lock_structure
        password = (read_sheet_protection(element) if name == "sheetProtection"
                    else read_workbook_protection(element)).password  # fmt: skip
        if password is not None:
            assert password.verify("secret")
            assert not password.verify("Secret")


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_password_hash_is_excels(platform):
    xml = _rows(platform)["om password", "sheetProtection"]
    stored = read_sheet_protection(ET.fromstring(xml)).password
    assert xlio.password_hash("secret", salt=_salt(xml)) == stored


def _edited(tmp_path: Path, base: str, change) -> bytes:  # type: ignore[no-untyped-def]
    path = tmp_path / f"{base}.xlsx"
    protect._book(path, base)
    out = io.BytesIO()
    with xlio.edit.open(path) as package:
        change(package)
        package.save_to(out)
    return out.getvalue()


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_set_protection_writes_excels_element(tmp_path, platform):
    rows = _rows(platform)
    xml = rows["om password", "sheetProtection"]
    hashed = xlio.password_hash("secret", salt=_salt(xml))
    data = _edited(tmp_path, "plain", lambda p: p.sheet("Data").set_protection(
        xlio.SheetProtection(hashed)))  # fmt: skip
    assert protect.records(data)[0][2] == xml
    with xlio.open(io.BytesIO(data)) as book:
        assert book["Data"].protection == xlio.SheetProtection(hashed)
        assert "worksheet/sheetProtection" not in [u.path for u in book["Data"].unparsed]


def test_allowed_actions_as_windows_writes_them(tmp_path):
    xml = _rows("windows")["om allow", "sheetProtection"]
    hashed = xlio.password_hash("secret", salt=_salt(xml))
    allowed = xlio.SheetProtection(hashed, format_cells=False, insert_rows=False,
                                   delete_columns=False, sort=False, auto_filter=False,
                                   pivot_tables=False)  # fmt: skip
    data = _edited(tmp_path, "plain", lambda p: p.sheet("Data").set_protection(allowed))
    assert protect.records(data)[0][2] == xml


@pytest.mark.parametrize("base", ["legacy", "sha512"])
def test_unprotecting_removes_the_element(tmp_path, base):
    data = _edited(tmp_path, base, lambda p: p.sheet("Data").set_protection(None))
    assert protect.records(data)[0][2] == "absent"


def test_the_script_hashes_and_xlios_agree():
    assert xlio.password_hash("secret", salt=protect.SALT).hash == protect.sha512(
        "secret", protect.SALT, 100_000
    )


def test_legacy_hash():
    assert xlio.PasswordHash("legacy", "83AF").verify("password")


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_workbook_protection_as_excel_writes_it(tmp_path, platform):
    xml = _rows(platform)["workbook", "workbookProtection"]
    hashed = xlio.password_hash("secret", salt=_salt(xml, "workbook"))
    data = _edited(tmp_path, "plain",
                   lambda p: p.book.set_protection(xlio.WorkbookProtection(hashed)))  # fmt: skip
    assert protect.records(data)[1][2] == xml
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        book = z.read("xl/workbook.xml").decode()
    assert book.index("<workbookProtection") < book.index("<bookViews")
    with xlio.open(io.BytesIO(data)) as read:
        assert read.protection == xlio.WorkbookProtection(hashed)
