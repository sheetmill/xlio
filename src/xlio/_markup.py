"""A part's elements by their namespaces, each with its place in the bytes.

For edits that change a few places of a part and keep every other byte, whatever prefixes, quotes or
spaces the program that wrote it chose: Excel writes ``<xdr:row>3</xdr:row>``, openpyxl
``<row>3</row>`` under a default namespace.
"""

from __future__ import annotations

import contextlib
import re
import xml.parsers.expat
from collections.abc import Iterable, Iterator, Mapping
from dataclasses import dataclass, field

from xlio._package import PackageError

__all__ = ["Element", "applied", "fitted", "parse"]

_ATTRIBUTE = re.compile(rb"""([^\s=<>"']+)\s*=\s*("[^"]*"|'[^']*')""")
# attributes whose values name prefixes (mc:AlternateContent)
_NAMING = {"Requires", "Ignorable", "MustUnderstand", "ProcessContent"}


@dataclass(eq=False, slots=True)
class Element:
    """An element: its namespace and local name, its prefix as written and its bytes' places.

    Attributes:
        start: Where its start tag starts.
        head: Where its start tag ends.
        close: Where its end tag starts; ``head`` for an element written as one tag.
        end: Where it ends.
        scope: The namespaces in scope, by prefix (``""`` the default one).
        declared: The prefixes its own start tag declares.
    """

    data: bytes = field(repr=False)
    uri: str
    name: str
    prefix: str
    start: int
    scope: Mapping[str, str]
    declared: frozenset[str]
    head: int = 0
    close: int = 0
    end: int = 0
    empty: bool = False
    children: list[Element] = field(default_factory=list, repr=False)

    def walk(self) -> Iterator[Element]:
        """The element and all it holds, in the part's order."""
        waiting = [self]
        while waiting:
            element = waiting.pop()
            yield element
            waiting.extend(reversed(element.children))

    def find(self, uri: str, *names: str) -> Iterator[Element]:
        """The elements of namespace ``uri`` named one of ``names``, itself among them."""
        return (e for e in self.walk() if e.uri == uri and e.name in names)

    def child(self, name: str) -> Element | None:
        """The first child ``name`` of its own namespace."""
        return next((e for e in self.children if e.uri == self.uri and e.name == name), None)

    def attributes(self) -> Iterator[tuple[str, str, int, int]]:
        """Each attribute's prefix, local name, and its value's place between the quotes."""
        at = self.start + 1 + len((self.prefix + ":" if self.prefix else "").encode())
        for m in _ATTRIBUTE.finditer(self.data, at + len(self.name.encode()), self.head):
            prefix, _, name = m[1].decode().rpartition(":")
            yield prefix, name, m.start(2) + 1, m.end(2) - 1

    def attribute(self, name: str, uri: str = "") -> tuple[int, int] | None:
        """Where the value of attribute ``name`` (of namespace ``uri``) is, or ``None``."""
        for prefix, local, start, end in self.attributes():
            if local == name and (self.scope.get(prefix, "") if prefix else "") == uri:
                return start, end
        return None

    def value(self, name: str, uri: str = "") -> bytes | None:
        """Attribute ``name``'s value as written, or ``None``."""
        at = self.attribute(name, uri)
        return self.data[at[0] : at[1]] if at is not None else None

    def number(self) -> int:
        """The integer it holds.

        Raises:
            ValueError: It holds none.
        """
        return int(self.data[self.head : self.close])

    def tag(self, name: str) -> bytes:
        """``name`` with its prefix, as a tag names it."""
        return (f"{self.prefix}:{name}" if self.prefix else name).encode()


def parse(data: bytes, part: str, scope: Mapping[str, str] | None = None) -> Element:
    """The part's (or a fragment's) root element; ``scope``: what a fragment stood in.

    Raises:
        PackageError: Not well-formed, a prefix bound to nothing, a DTD, or another encoding than
            UTF-8.
    """
    parser = xml.parsers.expat.ParserCreate("UTF-8")
    if b"\0" in data[:4] or data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        raise PackageError(f"{part}: not in UTF-8")
    stack: list[Element] = []
    roots: list[Element] = []
    outer = dict(scope or {})
    outer.setdefault("xml", "http://www.w3.org/XML/1998/namespace")

    def start(tag: str, attributes: dict[str, str]) -> None:
        around = stack[-1].scope if stack else outer
        own = {k.partition(":")[2]: v for k, v in attributes.items()
               if k == "xmlns" or k.startswith("xmlns:")}  # fmt: skip
        here = {**around, **own} if own else around
        prefix, _, name = tag.rpartition(":")
        if prefix and prefix not in here:
            raise PackageError(f"{part}: prefix {prefix!r} bound to nothing")
        at = parser.CurrentByteIndex
        element = Element(data, here.get(prefix, ""), name, prefix, at, here, frozenset(own))
        element.head = _tag_end(data, at)
        element.empty = data[element.head - 2 : element.head] == b"/>"
        (stack[-1].children if stack else roots).append(element)
        stack.append(element)

    def end(_: str) -> None:
        element = stack.pop()
        if element.empty:
            element.close = element.end = element.head
        else:
            element.close = parser.CurrentByteIndex
            element.end = data.index(b">", element.close) + 1

    def doctype(*_: object) -> None:
        raise PackageError(f"{part}: a DTD, which xlio does not read")

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.StartDoctypeDeclHandler = doctype
    parser.EntityDeclHandler = doctype
    try:
        parser.Parse(data, True)
    except xml.parsers.expat.ExpatError as exc:
        raise PackageError(f"{part}: {exc}") from exc
    return roots[0]


def _tag_end(data: bytes, at: int) -> int:
    """Where the start tag at ``at`` ends: the first ``>`` outside an attribute's value."""
    m = re.compile(rb"""(?:[^"'>]|"[^"]*"|'[^']*')*>""").match(data, at)
    assert m is not None  # expat has read it
    return m.end()


def applied(data: bytes, changes: Iterable[tuple[int, int, bytes]]) -> bytes:
    """``data`` with each span ``(start, end)`` given its new bytes; the spans do not meet."""
    out, at = [], 0
    for start, end, new in sorted(changes):
        assert start >= at
        out += [data[at:start], new]
        at = end
    return b"".join((*out, data[at:]))


def fitted(fragment: bytes, part: str, scope: Mapping[str, str], into: Mapping[str, str]) -> bytes:
    """An element that stood in ``scope``, as it reads the same in ``into``: its own spelling kept.

    Each prefix it uses that ``into`` binds otherwise, or not at all, is declared on its start tag.
    """
    root = parse(fragment, part, scope)
    used: set[str] = set()
    inside: list[tuple[Element, frozenset[str]]] = [(root, root.declared)]
    while inside:
        element, own = inside.pop()
        names = {element.prefix}
        for prefix, name, start, end in element.attributes():
            if prefix and prefix != "xmlns":
                names.add(prefix)
            if name in _NAMING:
                names.update(w.partition(":")[0] for w in fragment[start:end].decode().split())
        used |= names - own
        inside += [(c, own | c.declared) for c in element.children]
    missing = sorted(p for p in used if p != "xml" and scope.get(p, "") != into.get(p, "")
                     and (p in scope or not p))  # fmt: skip
    if not missing:
        return fragment
    at = root.start + 1 + len(root.tag(root.name))
    said = b"".join(
        (f' xmlns:{p}="' if p else ' xmlns="').encode() + scope.get(p, "").encode() + b'"'
        for p in missing
    )
    return fragment[:at] + said + fragment[at:]


class Respelled:
    """A part spelled as Excel spells it, for an edit, and what the edit left spelled back.

    The prefixes ``wanted`` gives its namespaces, double quotes and ``/>`` without a space. A part
    another program wrote in one way throughout (openpyxl: a default namespace, ``<x />``) gets
    that way back, the edit's additions with it, every byte the edit left as it was; one spelled
    in several ways stays as Excel would spell it.
    """

    def __init__(self, data: bytes, part: str, wanted: Mapping[str, str]) -> None:
        self._part, self._wanted = part, wanted
        root = parse(data, part)
        used: dict[str, set[str]] = {uri: set() for uri in wanted.values()}
        for e in root.walk():
            if e.uri in used:
                used[e.uri].add(e.prefix)
            for prefix, uri in wanted.items():
                if e.scope.get(prefix, uri) != uri:
                    raise ValueError(f"{part}: the prefix {prefix!r} names another namespace")
        self._own = {
            uri: next(iter(held)) if len(held) == 1 else next(
                (p for p, u in root.scope.items() if u == uri), prefix)
            for prefix, uri in wanted.items() for held in (used[uri],)
        }  # fmt: skip
        self._spaced = b" />" in data
        self._quote = b"'" if re.search(rb"<[^>\"]*='", data) else b'"'
        missing = [p for p in wanted if p not in root.scope]
        self._said = b"".join(f' xmlns:{p}="{wanted[p]}"'.encode() for p in missing)
        self.data = self._spelled(root, {u: p for p, u in wanted.items()}, b"/>", b'"', self._said)
        self._back = self._restored(self.data) == data

    def back(self, data: bytes) -> bytes:
        """``data``, the part as edited, in the spelling the part had."""
        return self._restored(data) if self._back else data

    def _restored(self, data: bytes) -> bytes:
        root = parse(data, self._part)
        close = b" />" if self._spaced else b"/>"
        own = {uri: p for uri, p in self._own.items() if root.scope.get(p) == uri}
        out = self._spelled(root, own, close, self._quote, b"")
        for prefix, uri in self._wanted.items():  # a declaration added and not needed goes
            said = f' xmlns:{prefix}="{uri}"'.encode()
            if said in self._said:
                head = parse(out, self._part).head
                bare = out[:head].replace(said.replace(b'"', self._quote), b"", 1) + out[head:]
                with contextlib.suppress(PackageError):  # used, where nothing else declares it
                    parse(bare, self._part)
                    out = bare
        return out

    @staticmethod
    def _spelled(
        root: Element, prefixes: Mapping[str, str], close: bytes, quote: bytes, said: bytes
    ) -> bytes:
        data, changes = root.data, []
        for e in root.walk():
            prefix = prefixes.get(e.uri, e.prefix)
            if prefix != e.prefix and e.scope.get(prefix, e.uri) != e.uri:
                prefix = e.prefix
            name = (f"{prefix}:{e.name}" if prefix else e.name).encode()
            old = e.start + 1 + len(e.tag(e.name))
            changes.append((e.start + 1, old, name + (said if e is root else b"")))
            for _, _, start, end in e.attributes():
                if data[end : end + 1] != quote and quote not in data[start:end]:
                    changes += [(start - 1, start, quote), (end, end + 1, quote)]
            if e.empty:
                at = e.head - 2
                while data[at - 1 : at].isspace():
                    at -= 1
                changes.append((at, e.head, close))
            else:
                changes.append((e.close + 2, e.close + 2 + len(e.tag(e.name)), name))
        return applied(data, changes)


def as_excel_spells(data: bytes, prefixes: Mapping[str, str]) -> bool:
    """Whether a part is spelled as Excel spells it, its root's prefix the first of ``prefixes``.

    As far as a search tells: no space before ``/>``, no attribute in single quotes.
    """
    root = re.search(rb"<([\w.-]+):\w[^>]*>", data)  # past the declaration
    return (
        root is not None
        and root[1].decode() == next(iter(prefixes))
        and all(f'xmlns:{p}="{uri}"'.encode() in root[0] for p, uri in prefixes.items())
        and b" />" not in data
        and b"='" not in data
    )
