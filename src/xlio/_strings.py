"""Text written to the shared-strings part, as Excel writes it (private).

What Excel does when it is given text, then saves (capture ``string_apply``, Excel for Mac): a
text the part holds as a plain string (one ``<t>``, no runs or phonetic text), in the same case,
is reused; any other text is appended and takes the next index; ``count`` is the number of cells
that refer to the part and ``uniqueCount`` the number of entries. Excel also drops a string no
cell refers to any more when it saves, renumbering the rest; this writer keeps it, since
renumbering would rewrite every sheet, and Excel drops it at its next save.

The part is read once, streamed, to find the entries the new texts can reuse and to count the
entries; when written, it is copied as stored with ``count`` and ``uniqueCount`` set and the new
entries inserted before its end tag, so existing entries, rich text and phonetic runs included,
stay byte for byte.
"""

from __future__ import annotations

import re
import tempfile
import xml.parsers.expat
from collections.abc import Callable, Collection
from typing import BinaryIO

from xlio._cells import unescape
from xlio._package import PackageError

SHARED_STRINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_CHUNK = 1 << 16
_SPOOL = 8 << 20
_SPACE = " \t\n\r"


class SharedStrings:
    """The shared strings as a write changes them: indexes for new texts, and the counts.

    ``open_part`` opens the part as stored (``None``: the workbook has none); ``wanted`` are the
    texts the write may give cells, the only ones looked for among the entries.
    """

    def __init__(
        self,
        open_part: Callable[[], BinaryIO] | None,
        wanted: Collection[str],
        escape: Callable[[str], str],
    ) -> None:
        self._open = open_part
        self._escape = escape
        self.entries = 0  # <si> elements the part holds
        self._found: dict[str, int] = {}
        if open_part is not None and wanted:  # only a text to place needs the entries
            self._scan(set(wanted))
        self._added: dict[str, int] = {}
        self.references = 0  # cells given a string
        self.released = 0  # cells that referred to the part and no longer do

    def _scan(self, wanted: set[str]) -> None:
        depth = 0
        plain = True
        texts: list[str] = []
        in_t = False

        def start(name: str, attrs: dict[str, str]) -> None:
            nonlocal depth, plain, in_t
            depth += 1
            local = name.rpartition(":")[2]
            if depth == 2 and local == "si":
                plain, in_t = True, False
                texts.clear()
            elif depth == 3:
                if local == "t":
                    in_t = True
                else:  # a run, phonetic text or properties: not a plain string
                    plain = False
            elif depth > 3 and local != "t":
                plain = False

        def end(name: str) -> None:
            nonlocal depth, in_t
            local = name.rpartition(":")[2]
            if depth == 3 and local == "t":
                in_t = False
            if depth == 2 and local == "si":
                text = unescape("".join(texts))  # as the cell shows it
                if plain and text in wanted and text not in self._found:
                    self._found[text] = self.entries
                self.entries += 1
            depth -= 1

        def data(chunk: str) -> None:
            if in_t:
                texts.append(chunk)

        parser = xml.parsers.expat.ParserCreate()
        parser.buffer_text = True
        parser.StartElementHandler, parser.EndElementHandler = start, end
        parser.CharacterDataHandler = data
        assert self._open is not None
        try:
            with self._open() as stream:
                while chunk := stream.read(_CHUNK):
                    parser.Parse(chunk, False)
                parser.Parse(b"", True)
        except xml.parsers.expat.ExpatError as exc:
            raise PackageError(f"shared strings: {exc}") from exc

    def index(self, text: str) -> int:
        """The index of ``text``: a plain entry the part holds, or one appended for it."""
        self.references += 1
        if text in self._found:
            return self._found[text]
        if text not in self._added:
            self._added[text] = self.entries + len(self._added)
        return self._added[text]

    @property
    def changed(self) -> bool:
        return bool(self.references or self.released)

    def _new_entries(self, prefix: bytes = b"") -> bytes:
        out = bytearray()
        for text in self._added:
            space = (
                b' xml:space="preserve"'
                if text and (text[0] in _SPACE or text[-1] in _SPACE)
                else b""
            )
            held = self._escape(text).encode("utf-8")
            out += b"<%ssi><%st%s>%s</%st></%ssi>" % (prefix, prefix, space, held, prefix, prefix)
        return bytes(out)

    def new_part(self) -> bytes:
        """The part for a workbook that had none."""
        unique = len(self._added)
        return (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            + f'<sst xmlns="{_MAIN}" count="{self.references}" uniqueCount="{unique}">'.encode()
            + self._new_entries()
            + b"</sst>"
        )

    def write_part(self, spool: BinaryIO) -> None:
        """The part as stored, its counts set and the new entries before its end tag.

        An empty one (``<sst/>``), as other programs write it, gets an end tag with them. The
        entries take the root's prefix, where it has one.
        """
        assert self._open is not None
        unique = self.entries + len(self._added)
        head = True
        tail = b""
        with self._open() as stream:
            while chunk := stream.read(_CHUNK):
                if head:
                    chunk, head = self._start_tag(chunk, unique), False
                data = tail + chunk
                tail, data = data[-64:], data[:-64]  # the end tag is looked for in the last bytes
                spool.write(data)
        ends = list(re.finditer(rb"</([\w.-]+:)?sst\s*>", tail))
        if not ends:
            raise PackageError("shared strings: no end tag")
        at = ends[-1].start()
        spool.write(tail[:at] + self._new_entries(ends[-1][1] or b"") + tail[at:])

    def _start_tag(self, chunk: bytes, unique: int) -> bytes:
        m = re.search(rb"<([\w.-]+:)?sst\b[^>]*>", chunk)
        if m is None:
            raise PackageError("shared strings: no <sst> start tag in the first bytes")
        tag = m[0]
        count = re.search(rb'\bcount="(\d+)"', tag)
        if count is not None:
            total = max(int(count[1]) + self.references - self.released, 0)
            tag = tag[: count.start()] + b'count="%d"' % total + tag[count.end() :]
        if self._added:
            tag = re.sub(rb'\buniqueCount="\d*"', b'uniqueCount="%d"' % unique, tag)
        if tag.endswith(b"/>"):
            tag = tag[:-2].rstrip() + b"></" + (m[1] or b"") + b"sst>"
        return chunk[: m.start()] + tag + chunk[m.end() :]


def spool() -> BinaryIO:
    """A temporary file the rewritten part goes to."""
    return tempfile.SpooledTemporaryFile(max_size=_SPOOL)  # type: ignore[return-value]
