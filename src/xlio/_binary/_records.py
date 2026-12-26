"""The records of a binary part ([MS-XLSB] 2.1.4), and a record's fields.

Every read is checked against the bytes there are: a record that claims more than its part holds,
and a field past its record's end, are a :class:`~xlio._package.PackageError`. Nothing is
allocated for a size or a count the file states before the bytes behind it are there.
"""

from __future__ import annotations

import struct
from collections.abc import Iterator
from typing import BinaryIO

from xlio._package import PackageError

__all__ = [
    "LONGEST_NAME",
    "MAX_RECORD",
    "Fields",
    "double",
    "limited",
    "records",
    "stored",
    "utf16",
]

_CHUNK = 1 << 18
MAX_RECORD = 1 << 24
"""The longest record read, in bytes. The longest one the format describes, the sheet names of an
external workbook (65,534 of 31 characters), takes about 4.3 MB."""

LONGEST_NAME = 255
"""The most characters of a sheet's, a defined name's, a style's or a font's name."""

_U16 = struct.Struct("<H")
_I16 = struct.Struct("<h")
_U32 = struct.Struct("<I")
_I32 = struct.Struct("<i")
_F64 = struct.Struct("<d")
_NULL = 0xFFFFFFFF
_MOST_HUNDREDTHS = (1 << 29) / 100


def records(stream: BinaryIO, part: str) -> Iterator[tuple[int, bytes]]:
    """Each record's type and data, in order, read as the part streams past.

    A type takes one or two bytes and a size one to four, seven bits to a byte, the high bit
    saying that another follows.
    """
    held = b""
    at = 0
    while True:
        if len(held) - at < 6:  # the longest header
            held = held[at:] + stream.read(_CHUNK)
            at = 0
            if not held:
                return
        try:
            kind = held[at]
            at += 1
            if kind & 0x80:
                kind = kind & 0x7F | (held[at] & 0x7F) << 7
                at += 1
            size = held[at]
            at += 1
            if size & 0x80:
                size &= 0x7F
                for shift in (7, 14, 21):
                    more = held[at]
                    at += 1
                    size |= (more & 0x7F) << shift
                    if not more & 0x80:
                        break
        except IndexError:
            raise PackageError(f"{part}: the part ends inside a record's header") from None
        end = at + size
        if end > len(held):
            if size > MAX_RECORD:
                raise PackageError(f"{part}: a record of {size} bytes, longer than any there is")
            held = held[at:]
            held += stream.read(max(_CHUNK, size - len(held)))
            at, end = 0, size
            if end > len(held):
                raise PackageError(
                    f"{part}: a record of type {kind} claims {size} bytes; {len(held)} are left"
                )
        yield kind, held[at:end]
        at = end


class Fields:
    """A record's fields, read one after the other from ``at``."""

    __slots__ = ("at", "data", "part")

    def __init__(self, data: bytes, part: str, at: int = 0) -> None:
        self.data = data
        self.part = part
        self.at = at

    def short(self) -> PackageError:
        """The error for a record shorter than its own fields."""
        return PackageError(f"{self.part}: a record shorter than its fields")

    def _one(self, form: struct.Struct) -> int:
        try:
            value: int = form.unpack_from(self.data, self.at)[0]
        except struct.error:
            raise self.short() from None
        self.at += form.size
        return value

    def u8(self) -> int:
        """An unsigned byte."""
        if self.at >= len(self.data):
            raise self.short()
        self.at += 1
        return self.data[self.at - 1]

    def u16(self) -> int:
        """An unsigned 16-bit integer."""
        return self._one(_U16)

    def i16(self) -> int:
        """A signed 16-bit integer."""
        return self._one(_I16)

    def u32(self) -> int:
        """An unsigned 32-bit integer."""
        return self._one(_U32)

    def i32(self) -> int:
        """A signed 32-bit integer."""
        return self._one(_I32)

    def f64(self) -> float:
        """A double."""
        return self._one(_F64)

    def take(self, size: int) -> bytes:
        """The next ``size`` bytes."""
        end = self.at + size
        if end > len(self.data):
            raise self.short()
        out = self.data[self.at : end]
        self.at = end
        return out

    def skip(self, size: int) -> None:
        """Pass over ``size`` bytes, which must be there."""
        self.at += size
        if self.at > len(self.data):
            raise self.short()

    def wide(self) -> bytes | None:
        """A string's UTF-16 bytes behind its 32-bit count; ``None`` for a null string."""
        count = self.u32()
        return None if count == _NULL else self.take(2 * count)

    def text(self) -> str:
        """A string behind its 32-bit count; a null string is empty."""
        data = self.wide()
        return "" if data is None else utf16(data)

    def short_text(self) -> str:
        """A string behind a 16-bit count."""
        return utf16(self.take(2 * self.u16()))

    def formula(self) -> tuple[bytes, bytes]:
        """A parsed formula: its tokens and the data that goes with some of them."""
        tokens = self.take(self.u32())
        return tokens, self.take(self.u32())


def utf16(data: bytes) -> str:
    """UTF-16 text; a surrogate without its other half is kept as one character."""
    return data.decode("utf-16-le", "surrogatepass")


def limited(name: str, part: str, what: str) -> str:
    if len(name) > LONGEST_NAME:
        raise PackageError(f"{part}: {what} of {len(name)} characters")
    return name


def stored(value: float, part: str, *, short: bool = True) -> str:
    """A number as Excel writes it into an xlsx file, for where its text is read.

    Seventeen digits, with an exponent below 0.1 and from 1E+16 on; the shortest text for a
    number of hundredths that a record holds in 32 bits, 0.1 for one (capture ``binary_twins``:
    ``constants``, ``cells``, ``filters``). Without ``short``, as in a pivot cache, only where a
    hundred times the number is whole as computed: -0.1, not 74.99 (capture ``binary_pivots``).
    """
    text = double(value, part)
    hundredths = value * 100
    if abs(value) < _MOST_HUNDREDTHS and (
        round(hundredths) / 100 == value if short else hundredths.is_integer()
    ):
        return text.removesuffix(".0")
    digits, _, power = f"{value:.16e}".partition("e")
    place = int(power)
    if value and not -2 < place < 16:
        head = digits.rstrip("0").rstrip(".")
        return f"{head}E{place:+d}"
    text = f"{value:.{max(16 - place, 0)}f}"
    return text.rstrip("0").rstrip(".") if "." in text else text


def double(value: float, part: str) -> str:
    if value - value != 0:  # NaN or an infinity
        raise PackageError(f"{part}: a number that is not finite")
    return repr(value)
