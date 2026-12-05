"""What must not be in a committed workbook or capture: a path into someone's home directory.

Shared by the fixture tooling, which refuses to write such a workbook, the probes, which refuse
to write such a capture (:func:`write_capture`), and the tests, which check every committed
workbook and capture. A cached value such as ``CELL("filename")`` holds the saved file's path,
and an error from AppleScript names the script's, so every part and row is searched, in each
form a path takes in XML, and with the temporary folders macOS gives. A VBA project is read
decompressed as well (``capture/vba.py``), and the login name of the person running the scan is
looked for beside paths.
"""

from __future__ import annotations

import getpass
import re
from pathlib import Path

HOME_PATH = re.compile(
    rb"/Users/|/home/|/private/var/|/var/folders/|[A-Za-z]:\\\\Users\\\\|[A-Za-z]:\\Users\\|file:///"
)

_GENERIC_LOGINS = {"root", "runner", "user", "admin", "administrator"}


def login_pattern(login: str) -> re.Pattern[bytes] | None:
    """The login name, as UTF-8 or UTF-16 text in any case; ``None`` for a generic or short one."""
    if len(login) < 3 or login.lower() in _GENERIC_LOGINS:
        return None
    forms = [login.encode("utf-8"), login.encode("utf-16-le")]
    return re.compile(b"|".join(re.escape(f) for f in forms), re.IGNORECASE)


LOGIN = login_pattern(getpass.getuser())
"""The name of the person running this, as a file could hold it (a VBA project stores some text
as UTF-16)."""


def write_capture(path: Path, lines: list[str]) -> None:
    """Write a capture's lines as a TSV, refusing any line that holds a path.

    Every account a line names (a workbook's creator or last editor, a note's author, a
    threaded comment's person) is recorded as anonymous (``capture/identity.py``).
    """
    from capture.identity import anonymous

    lines = [anonymous(line) for line in lines]
    for number, line in enumerate(lines, 1):
        if HOME_PATH.search(line.encode("utf-8")):
            raise SystemExit(f"{path.name}, line {number}, holds a path: not written; {line!r}")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
