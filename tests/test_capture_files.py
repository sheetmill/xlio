"""Committed captures hold no path into someone's home directory or a temporary folder."""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.paths import HOME_PATH, write_capture

CAPTURES = sorted((Path(__file__).with_name("captures")).glob("*.tsv"))


def test_there_are_captures():
    assert len(CAPTURES) >= 15


@pytest.mark.parametrize("path", CAPTURES, ids=[p.name for p in CAPTURES])
def test_a_capture_holds_no_path(path):
    for number, line in enumerate(path.read_bytes().splitlines(), 1):
        assert HOME_PATH.search(line) is None, (path.name, number)


@pytest.mark.parametrize("path", CAPTURES, ids=[p.name for p in CAPTURES])
def test_a_capture_does_not_say_where_the_machine_is(path):
    assert b'"time_zone"' not in path.read_bytes()


@pytest.mark.parametrize(
    "planted",
    [
        "/Users/x/Library/a.xlsx",
        "/private/var/folders/ab/T/a.xlsx",
        "/var/folders/ab/a",
        "C:\\Users\\x",
    ],
)
def test_a_probe_does_not_write_a_row_with_a_path(tmp_path, planted):
    out = tmp_path / "x.tsv"
    with pytest.raises(SystemExit, match="holds a path"):
        write_capture(out, ["# suite: x", "case\toutcome", f"a\trefused\t{planted}: not open"])
    assert not out.exists()
    write_capture(out, ["# suite: x", "case\toutcome", "a\topened"])
    assert out.read_text(encoding="utf-8").endswith("a\topened\n")


# Accounts ---------------------------------------------------------------------------------------

import io  # noqa: E402
import re  # noqa: E402
import subprocess  # noqa: E402
import zipfile  # noqa: E402

from capture import archives  # noqa: E402
from capture.binary_parts import (  # noqa: E402
    device,
    narrowed,
    people,
    printer_settings,
    without_device,
)
from capture.fixtures import strip  # noqa: E402
from capture.identity import ANONYMOUS, allowed, anonymous, identities  # noqa: E402
from capture.paths import LOGIN  # noqa: E402

ROOT = Path(__file__).parents[1]
EVERY_CAPTURE = sorted((ROOT / "tests" / "captures").rglob("*.tsv"))
WORKBOOKS = archives.every_workbook()


def _xml_parts(path: Path) -> list[tuple[str, str]]:
    with zipfile.ZipFile(path) as z:
        return [(n, z.read(n).decode("utf-8", "replace")) for n in z.namelist()
                if n.endswith((".xml", ".vml"))]  # fmt: skip


def _binary_text(path: Path) -> list[tuple[str, str]]:
    """The UTF-16 text of a workbook's binary parts."""
    with zipfile.ZipFile(path) as z:
        return [(n, text.decode("latin-1")) for n in z.namelist() if n.endswith(".bin")
                for text in narrowed(z.read(n))]  # fmt: skip


@pytest.mark.parametrize("path", EVERY_CAPTURE, ids=[p.name for p in EVERY_CAPTURE])
def test_a_capture_names_no_account(path):
    for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
        for field, value in identities(line):
            assert allowed(field, value), (path.name, number, field)


@pytest.mark.parametrize("path", WORKBOOKS, ids=[p.name for p in WORKBOOKS])
def test_a_committed_workbook_names_no_account(path):
    assert people(path.read_bytes()) == []
    for part, text in _xml_parts(path):
        for field, value in identities(text):
            assert allowed(field, value), (path.name, part, field)


PRINTERS = {"", "PDFwriter"}
"""The device names a committed workbook may hold: none, and that of a driver of no one's."""


@pytest.mark.parametrize("path", WORKBOOKS, ids=[p.name for p in WORKBOOKS])
def test_a_committed_workbook_names_no_printer(path):
    with zipfile.ZipFile(path) as z:
        found = {device(z.read(n)) for n in z.namelist() if printer_settings(n)}
    assert found <= PRINTERS


def test_a_printer_s_name_is_blanked_when_a_workbook_is_stripped():
    settings = "\\\\office\\Copier 2".encode("utf-16-le").ljust(64, b"\0") + b"the rest"
    held = io.BytesIO()
    with zipfile.ZipFile(held, "w") as z:
        z.writestr("xl/workbook.xml", "<workbook/>")
        z.writestr("xl/printerSettings/printerSettings1.bin", settings)
    with zipfile.ZipFile(io.BytesIO(strip(held.getvalue()))) as z:
        kept = z.read("xl/printerSettings/printerSettings1.bin")
    assert device(settings) not in PRINTERS
    assert kept == bytes(64) + b"the rest" == without_device(settings)


def _git(key: str) -> str:
    """Git's setting ``key``; empty where git is missing (a container without it)."""
    try:
        run = subprocess.run(["git", "config", key], capture_output=True, text=True, check=False)
    except OSError:
        return ""
    return run.stdout.strip()


def test_the_account_running_this_is_in_no_capture_or_workbook():
    names = [n for n in (_git("user.name"), _git("user.email")) if len(n) >= 3]
    if not names and LOGIN is None:
        pytest.skip("no account to look for")
    pattern = re.compile("|".join(re.escape(n) for n in names) or "(?!)", re.IGNORECASE)
    for path in EVERY_CAPTURE:
        text = path.read_text(encoding="utf-8")
        assert pattern.search(text) is None, path.name
    for path in WORKBOOKS:
        for part, text in [*_xml_parts(path), *_binary_text(path)]:
            assert pattern.search(text) is None, (path.name, part)


def test_every_account_field_is_made_anonymous():
    planted = (
        "<cp:coreProperties><dc:creator>Pat Doe</dc:creator>"
        "<cp:lastModifiedBy>Pat Doe</cp:lastModifiedBy></cp:coreProperties>"
        "<authors><author>Pat Doe</author><author>Ann</author><author>tc={1-2}</author></authors>"
        '<personList><person displayName="Pat Doe" id="{9}" userId="abc123" '
        'providerId="Windows Live"/></personList>'
    )
    out = anonymous(planted)
    for account in ("Pat Doe", "abc123", "Windows Live"):
        assert account not in out
    assert out.count(ANONYMOUS) == 5
    assert "<author>Ann</author>" in out
    assert "<author>tc={1-2}</author>" in out
    assert all(allowed(f, v) for f, v in identities(out))
    assert not all(allowed(f, v) for f, v in identities(planted))


def test_write_capture_records_accounts_as_anonymous(tmp_path):
    out = tmp_path / "x.tsv"
    write_capture(out, ["case\tkind\tindex\txml", 'a\tpart\tpersons\t<person displayName="Pat"/>'])
    assert 'displayName="Author"' in out.read_text(encoding="utf-8")
