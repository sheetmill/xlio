"""The random and clock values the writers draw, each counted in ``draws``.

A write that draws none gives the same bytes again from the same edits, so the editing package
may keep it (``xlio.edit.Package.save_to``); one that draws any is written afresh every time.
"""

from __future__ import annotations

import datetime
import os
import secrets
import time
import uuid

draws = 0
"""How many values have been drawn in this process."""


def _drawn() -> None:
    global draws
    draws += 1


def guid() -> str:
    """A new GUID in braces, upper case: ``{0F8E...}``."""
    _drawn()
    return "{" + str(uuid.uuid4()).upper() + "}"


def now(tz: datetime.tzinfo | None = None) -> datetime.datetime:
    """The time now (``datetime.datetime.now(tz)``)."""
    _drawn()
    return datetime.datetime.now(tz)


def today() -> datetime.date:
    """Today's date (``datetime.date.today()``)."""
    _drawn()
    return datetime.date.today()


def local_time() -> time.struct_time:
    """The local time now (``time.localtime()``)."""
    _drawn()
    return time.localtime()


def random_bytes(n: int) -> bytes:
    """``n`` random bytes (``os.urandom``)."""
    _drawn()
    return os.urandom(n)


def random_below(n: int) -> int:
    """A random integer in ``[0, n)`` (``secrets.randbelow``)."""
    _drawn()
    return secrets.randbelow(n)
