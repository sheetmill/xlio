"""Who saved a workbook or wrote its comments, kept out of what the captures commit.

Excel writes the account it runs under into a workbook it saves: the file's creator and last
editor (``dc:creator``, ``cp:lastModifiedBy`` in ``docProps/core.xml``), the author of a note it
adds (``<author>`` in a comments part), and the person behind a threaded comment
(``displayName``, ``userId`` and ``providerId`` in the persons part). Those name the capturing
machine's account, not anything Excel does, so every capture and every workbook the scripts keep
records them as :data:`ANONYMOUS` (a provider as ``None``), except the authors a script gives
itself (:data:`SCRIPT_AUTHORS`) and a threaded comment's placeholder author (``tc={...}``).
:func:`write_capture` and the fixture tooling apply it; ``tests/test_capture_files.py`` checks
every committed capture and workbook.
"""

from __future__ import annotations

import io
import re
import zipfile
from collections.abc import Collection

ANONYMOUS = "Author"
"""What an account's name or id is recorded as."""
SCRIPT_AUTHORS = ("Ann", "Bob", "Writer")
"""The note authors and persons the capture scripts and fixtures name themselves."""
LIBRARIES = ("openpyxl",)
"""Creators that are a library writing a file, not an account (workbooks copied from xlrecalc)."""

_ELEMENTS = re.compile(r"<(dc:creator|cp:lastModifiedBy)>([^<]*)</\1>")
_AUTHOR = re.compile(r"<((?:[\w.-]+:)?author)>([^<]*)</\1>")
_PERSON = re.compile(r"<(?:[\w.-]+:)?person\b[^>]*>")
_PERSON_ATTRS = re.compile(r'\b(displayName|userId|providerId)="([^"]*)"')


def author_kept(name: str, authors: Collection[str]) -> bool:
    """Whether a note's author names no account: a script's, or a threaded comment's stand-in."""
    return name in authors or name.startswith("tc=")


def anonymous(text: str, *, authors: Collection[str] = SCRIPT_AUTHORS) -> str:
    """``text`` (XML, or a capture's line of it) with every account recorded as anonymous."""
    text = _ELEMENTS.sub(lambda m: f"<{m[1]}>{ANONYMOUS}</{m[1]}>" if m[2] else m[0], text)
    text = _AUTHOR.sub(
        lambda m: m[0] if author_kept(m[2], authors) else f"<{m[1]}>{ANONYMOUS}</{m[1]}>", text
    )

    def person(m: re.Match[str]) -> str:
        name = re.search(r'\bdisplayName="([^"]*)"', m[0])
        if name is not None and name[1] in authors:
            return m[0]  # a person a script named
        return _PERSON_ATTRS.sub(
            lambda a: f'{a[1]}="{"None" if a[1] == "providerId" else ANONYMOUS}"', m[0]
        )

    return _PERSON.sub(person, text)


def identities(text: str) -> list[tuple[str, str]]:
    """Every (field, value) of an account ``text`` holds, as :func:`anonymous` finds them."""
    out = [(m[1], m[2]) for m in _ELEMENTS.finditer(text) if m[2]]
    out += [("author", m[2]) for m in _AUTHOR.finditer(text)]
    for m in _PERSON.finditer(text):
        out += [(a[1], a[2]) for a in _PERSON_ATTRS.finditer(m[0])]
    return out


def allowed(field: str, value: str, authors: Collection[str] = SCRIPT_AUTHORS) -> bool:
    """Whether a value :func:`identities` found is one :func:`anonymous` leaves."""
    if field == "author":
        return value == ANONYMOUS or author_kept(value, authors)
    if field == "providerId":
        return value == "None"
    if field in ("displayName", "userId"):
        return value == ANONYMOUS or value in authors
    if field in ("dc:creator", "cp:lastModifiedBy"):
        return value in (ANONYMOUS, *LIBRARIES)
    return value == ANONYMOUS


def anonymous_package(data: bytes, *, authors: Collection[str] = SCRIPT_AUTHORS) -> bytes:
    """A workbook with :func:`anonymous` applied to every XML part, the rest as stored."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.endswith((".xml", ".vml")):
                text = body.decode("utf-8")
                new = anonymous(text, authors=authors)
                if new != text:
                    body = new.encode("utf-8")
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()
