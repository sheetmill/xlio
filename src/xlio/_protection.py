"""Sheet and workbook protection, and the password hashes they store.

Excel protects with an iterated hash (capture ``protect``, alike on both platforms): SHA-512 of
a random 16-byte salt and the password's UTF-16LE bytes, then of each result and the iteration's
index as four little-endian bytes, 100,000 times ([MS-OFFCRYPTO] 2.3.7.4), stored in base64 as
``algorithmName``, ``hashValue``, ``saltValue`` and ``spinCount`` (the workbook's with a
``workbook`` prefix). Older files hold the legacy 16-bit hash (``password``, four hex digits,
ECMA-376 Part 4, 14.7.1), which Excel still takes when it unprotects. Excel writes a protection's
flags only where they differ from the schema's defaults.
"""

from __future__ import annotations

import base64
import binascii
import hashlib
import hmac
import xml.etree.ElementTree as ET
from dataclasses import dataclass, fields

from xlio import _fresh
from xlio._hooks import ORDER, Hook, Insert, Stage
from xlio._types import flag, unsigned

_ALGORITHMS = {"SHA-512": "sha512", "SHA-384": "sha384", "SHA-256": "sha256", "SHA-1": "sha1",
               "MD5": "md5"}  # fmt: skip


@dataclass(frozen=True, slots=True)
class PasswordHash:
    """A protection's stored password hash.

    Attributes:
        algorithm: The hash's algorithm as the file names it (``SHA-512``), or ``legacy`` for
            the 16-bit hash.
        hash: The hash as stored: base64, or four hexadecimal digits for ``legacy``.
        salt: The salt, base64 (empty for ``legacy``).
        spin_count: The iterations (0 for ``legacy``).
    """

    algorithm: str
    hash: str
    salt: str = ""
    spin_count: int = 0

    def verify(self, password: str) -> bool:
        """Whether ``password`` gives this hash.

        Raises:
            ValueError: The algorithm is one xlio does not compute.
        """
        if self.algorithm == "legacy":
            return _legacy(password) == self.hash.upper()
        try:
            salt = base64.b64decode(self.salt, validate=True)
            stored = base64.b64decode(self.hash, validate=True)
        except binascii.Error:
            return False
        return hmac.compare_digest(
            _iterated(password, salt, self.spin_count, self.algorithm), stored
        )


def _iterated(password: str, salt: bytes, spin_count: int, algorithm: str) -> bytes:
    name = _ALGORITHMS.get(algorithm)
    if name is None:
        raise ValueError(f"a hash xlio does not compute: {algorithm!r}")
    digest = hashlib.new(name, salt + password.encode("utf-16-le")).digest()
    for k in range(spin_count):
        digest = hashlib.new(name, digest + k.to_bytes(4, "little")).digest()
    return digest


def _legacy(password: str) -> str:
    data = password.encode("latin-1", "replace")
    value = 0
    for char in reversed(data):
        value = ((value >> 14) & 0x01) | ((value << 1) & 0x7FFF)
        value ^= char
    value = ((value >> 14) & 0x01) | ((value << 1) & 0x7FFF)
    value ^= len(data)
    value ^= 0xCE4B
    return f"{value:04X}"


def password_hash(
    password: str, *, salt: bytes | None = None, spin_count: int = 100_000
) -> PasswordHash:
    """The hash Excel stores for ``password``: SHA-512, a 16-byte salt, 100,000 iterations.

    Args:
        password: The password.
        salt: The salt; ``None``: 16 random bytes, as Excel draws.
        spin_count: The iterations, Excel's 100,000 by default.

    Raises:
        ValueError: A negative ``spin_count``.
    """
    if spin_count < 0:
        raise ValueError("spin_count is 0 or more")
    salt = _fresh.random_bytes(16) if salt is None else salt
    digest = _iterated(password, salt, spin_count, "SHA-512")
    return PasswordHash("SHA-512", base64.b64encode(digest).decode(),
                        base64.b64encode(salt).decode(), spin_count)  # fmt: skip


@dataclass(frozen=True, slots=True)
class SheetProtection:
    """A sheet's protection (``sheetProtection``).

    Each flag is the attribute of that name, as the file means it: ``True`` protects (for
    ``format_cells`` and the others from it on, ``True`` forbids the action; Excel's dialog
    calls ``False`` allowing it).

    Attributes:
        password: The password's hash, or ``None`` for none.
        sheet: The sheet is protected (``sheet``).
        objects: Objects are protected.
        scenarios: Scenarios are protected.
        format_cells: Formatting cells is forbidden.
        format_columns: Formatting columns is forbidden.
        format_rows: Formatting rows is forbidden.
        insert_columns: Inserting columns is forbidden.
        insert_rows: Inserting rows is forbidden.
        insert_hyperlinks: Inserting hyperlinks is forbidden.
        delete_columns: Deleting columns is forbidden.
        delete_rows: Deleting rows is forbidden.
        select_locked_cells: Selecting locked cells is forbidden.
        sort: Sorting is forbidden.
        auto_filter: Filtering is forbidden.
        pivot_tables: Using pivot tables is forbidden.
        select_unlocked_cells: Selecting unlocked cells is forbidden.
    """

    password: PasswordHash | None = None
    sheet: bool = True
    objects: bool = True
    scenarios: bool = True
    format_cells: bool = True
    format_columns: bool = True
    format_rows: bool = True
    insert_columns: bool = True
    insert_rows: bool = True
    insert_hyperlinks: bool = True
    delete_columns: bool = True
    delete_rows: bool = True
    select_locked_cells: bool = False
    sort: bool = True
    auto_filter: bool = True
    pivot_tables: bool = True
    select_unlocked_cells: bool = False


@dataclass(frozen=True, slots=True)
class WorkbookProtection:
    """A workbook's protection (``workbookProtection``).

    Attributes:
        password: The password's hash, or ``None`` for none.
        lock_structure: Sheets cannot be added, moved, hidden or deleted.
        lock_windows: The workbook's windows are locked.
    """

    password: PasswordHash | None = None
    lock_structure: bool = True
    lock_windows: bool = False


def _camel(name: str) -> str:
    head, *rest = name.split("_")
    return head + "".join(r.title() for r in rest)


# The schema's defaults for each flag (ECMA-376 Part 1, 18.3.1.85); the constructor's are Excel's
# for a sheet it protects.
_SHEET_DEFAULTS = dict.fromkeys(
    ("sheet", "objects", "scenarios", "select_locked_cells", "select_unlocked_cells"), False
)
_SHEET_FLAGS = [f.name for f in fields(SheetProtection) if f.name != "password"]


def _hash(element: ET.Element, prefix: str) -> PasswordHash | None:
    get = element.get
    value = get(f"{prefix}HashValue" if prefix else "hashValue")
    if value is not None:
        name = "AlgorithmName" if prefix else "algorithmName"
        salt = "SaltValue" if prefix else "saltValue"
        spins = "SpinCount" if prefix else "spinCount"
        return PasswordHash(get(prefix + name, ""), value, get(prefix + salt, ""),
                            unsigned(get(prefix + spins), 0))  # fmt: skip
    legacy = get(f"{prefix}Password" if prefix else "password")
    return PasswordHash("legacy", legacy) if legacy else None


def read_sheet_protection(element: ET.Element) -> SheetProtection:
    """A ``sheetProtection`` element."""
    values = {
        name: flag(element.get(_camel(name)), _SHEET_DEFAULTS.get(name, True))
        for name in _SHEET_FLAGS
    }
    return SheetProtection(_hash(element, ""), **values)


def read_workbook_protection(element: ET.Element) -> WorkbookProtection:
    """A ``workbookProtection`` element."""
    return WorkbookProtection(
        _hash(element, "workbook"),
        flag(element.get("lockStructure"), False),
        flag(element.get("lockWindows"), False),
    )


def _attrs(password: PasswordHash | None, prefix: str) -> str:
    if password is None:
        return ""
    if password.algorithm == "legacy":
        return f' {prefix + "Password" if prefix else "password"}="{password.hash}"'
    names = (("AlgorithmName", "algorithmName"), ("HashValue", "hashValue"),
             ("SaltValue", "saltValue"), ("SpinCount", "spinCount"))  # fmt: skip
    values = (password.algorithm, password.hash, password.salt, str(password.spin_count))
    return "".join(
        f' {prefix + upper if prefix else lower}="{value}"'
        for (upper, lower), value in zip(names, values, strict=True)
    )


def sheet_element(protection: SheetProtection, prefix: str) -> str:
    """The ``sheetProtection`` element Excel writes: the hash, then each flag not its default."""
    out = _attrs(protection.password, "")
    for name in _SHEET_FLAGS:
        value = getattr(protection, name)
        if value != _SHEET_DEFAULTS.get(name, True):
            out += f' {_camel(name)}="{1 if value else 0}"'
    return f"<{prefix}sheetProtection{out}/>"


def workbook_element(protection: WorkbookProtection, prefix: str) -> str:
    """The ``workbookProtection`` element Excel writes (capture ``protect``)."""
    out = _attrs(protection.password, "workbook")
    if protection.lock_structure:
        out += ' lockStructure="1"'
    if protection.lock_windows:
        out += ' lockWindows="1"'
    return f"<{prefix}workbookProtection{out}/>"


def sheet_stage(protection: SheetProtection | None) -> Stage:
    """The hook and insert that set (or, for ``None``, remove) a sheet's ``sheetProtection``."""
    after = ORDER[ORDER.index("sheetProtection") + 1 :]

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        if protection is None:
            return b""
        return sheet_element(protection, prefix.decode()).encode()

    def made(prefix: bytes) -> bytes:
        return sheet_element(protection, prefix.decode()).encode() if protection else b""

    hooks: dict[str, Hook] = {"sheetProtection": hook}
    inserts: dict[str, Insert] = {"sheetProtection": (after, made)}
    return hooks, inserts
