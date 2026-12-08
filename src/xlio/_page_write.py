"""A sheet's page setup, margins, print options, headers and footers, written as Excel writes them.

Excel for Mac and for Windows write the same elements for the same properties (capture
``page_setup``, through the object model): ``pageSetup`` with its attributes in the schema's order
and ``orientation`` always, ``fitToPage`` on ``sheetPr``'s ``pageSetUpPr``, ``pageMargins`` in
inches, ``printOptions`` with the options set, and ``headerFooter`` with its texts. What Excel
takes from the machine's printer (Windows: ``paperSize`` and a printer settings part; the Mac:
``horizontalDpi`` and ``verticalDpi``) is not written; such values the sheet holds are kept.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, fields, replace
from typing import Literal

from xlio._hooks import ORDER, Hook, Insert, Stage
from xlio._print import HeaderFooter, PageMargins, PrintOptions

_ATTR = re.compile(rb"""([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""")
# CT_PageSetup's attributes in the schema's order (ECMA-376 Part 1, 18.3.1.63).
_SETUP_ORDER = ("paperSize", "paperHeight", "paperWidth", "scale", "firstPageNumber",
                "fitToWidth", "fitToHeight", "pageOrder", "orientation", "usePrinterDefaults",
                "blackAndWhite", "draft", "cellComments", "useFirstPageNumber", "errors",
                "horizontalDpi", "verticalDpi", "copies")  # fmt: skip
_DEFAULT_MARGINS = PageMargins(0.7, 0.7, 0.75, 0.75, 0.3, 0.3)


@dataclass(frozen=True, kw_only=True)
class PageSetupChange:
    """A change to a sheet's page setup; ``None`` leaves that part as it is.

    Attributes:
        paper_size: The paper's number (``paperSize``: 1 is Letter, 9 is A4).
        orientation: ``portrait`` or ``landscape`` (``default`` leaves it to the printer).
        scale: The zoom, 10 to 400 percent.
        fit_to_width: Pages across when fitting (``fitToWidth``), 0 for automatic.
        fit_to_height: Pages down when fitting (``fitToHeight``), 0 for automatic.
        fit_to_page: Fit to pages rather than scale (``sheetPr``'s ``pageSetUpPr fitToPage``).
        first_page_number: The first page's number (with ``useFirstPageNumber``).
        page_order: ``downThenOver`` or ``overThenDown``.
        black_and_white: Print in black and white.
        draft: Print in draft quality.
        cell_comments: How notes print (``none``, ``asDisplayed``, ``atEnd``).
        errors: How error values print (``displayed``, ``blank``, ``dash``, ``NA``).
        margins: The margins in inches, whole (a field ``None`` takes Excel's default).
        options: The print options, whole.
        header_footer: The headers and footers, whole.
    """

    paper_size: int | None = None
    orientation: Literal["default", "portrait", "landscape"] | None = None
    scale: int | None = None
    fit_to_width: int | None = None
    fit_to_height: int | None = None
    fit_to_page: bool | None = None
    first_page_number: int | None = None
    page_order: Literal["downThenOver", "overThenDown"] | None = None
    black_and_white: bool | None = None
    draft: bool | None = None
    cell_comments: Literal["none", "asDisplayed", "atEnd"] | None = None
    errors: Literal["displayed", "blank", "dash", "NA"] | None = None
    margins: PageMargins | None = None
    options: PrintOptions | None = None
    header_footer: HeaderFooter | None = None

    def __post_init__(self) -> None:
        if self.scale is not None and not 10 <= self.scale <= 400:
            raise ValueError("a scale is 10 to 400 percent")
        for name in ("fit_to_width", "fit_to_height"):
            value = getattr(self, name)
            if value is not None and not 0 <= value <= 32767:
                raise ValueError(f"{name} is 0 to 32767")

    def merged(self, later: PageSetupChange) -> PageSetupChange:
        """This change with ``later``'s given fields over it."""
        given = {f.name: getattr(later, f.name) for f in fields(later)}
        return replace(self, **{k: v for k, v in given.items() if v is not None})


def _number(value: float) -> str:
    text = repr(float(value))
    return text[:-2] if text.endswith(".0") else text


def _attrs(element: bytes) -> dict[str, str]:
    head = element[: element.index(b">")]
    return {m[1].decode(): (m[2] if m[2] is not None else m[3]).decode()
            for m in _ATTR.finditer(head)}  # fmt: skip


def _flag(attrs: dict[str, str], key: str, value: bool | None, default: bool = False) -> None:
    if value is None:
        return
    if value == default:
        attrs.pop(key, None)
    else:
        attrs[key] = "1" if value else "0"


def _setup(element: bytes | None, prefix: str, change: PageSetupChange) -> str:
    attrs = _attrs(element) if element else {}
    if change.paper_size is not None:
        attrs["paperSize"] = str(change.paper_size)
    if change.scale is not None:
        if change.scale == 100:
            attrs.pop("scale", None)
        else:
            attrs["scale"] = str(change.scale)
    if change.first_page_number is not None:
        attrs["firstPageNumber"] = str(change.first_page_number)
        attrs["useFirstPageNumber"] = "1"
    for key, value in (("fitToWidth", change.fit_to_width), ("fitToHeight", change.fit_to_height)):
        if value is not None:
            if value == 1:
                attrs.pop(key, None)
            else:
                attrs[key] = str(value)
    if change.page_order is not None:
        if change.page_order == "downThenOver":
            attrs.pop("pageOrder", None)
        else:
            attrs["pageOrder"] = change.page_order
    if change.orientation is not None:
        attrs["orientation"] = change.orientation
    attrs.setdefault("orientation", "portrait")
    _flag(attrs, "blackAndWhite", change.black_and_white)
    _flag(attrs, "draft", change.draft)
    for key, text, default in (("cellComments", change.cell_comments, "none"),
                               ("errors", change.errors, "displayed")):  # fmt: skip
        if text is not None:
            if text == default:
                attrs.pop(key, None)
            else:
                attrs[key] = text
    keys = [k for k in _SETUP_ORDER if k in attrs] + [k for k in attrs if k not in _SETUP_ORDER]
    return f"<{prefix}pageSetup" + "".join(f' {k}="{attrs[k]}"' for k in keys) + "/>"


def _margins(prefix: str, margins: PageMargins) -> str:
    values = [
        ("left", margins.left, 0.7), ("right", margins.right, 0.7), ("top", margins.top, 0.75),
        ("bottom", margins.bottom, 0.75), ("header", margins.header, 0.3),
        ("footer", margins.footer, 0.3),
    ]  # fmt: skip
    body = "".join(f' {k}="{_number(v if v is not None else d)}"' for k, v, d in values)
    return f"<{prefix}pageMargins{body}/>"


def _options(prefix: str, options: PrintOptions) -> str:
    pairs = [("horizontalCentered", options.horizontal_centered),
             ("verticalCentered", options.vertical_centered), ("headings", options.headings),
             ("gridLines", options.grid_lines)]  # fmt: skip
    body = "".join(f' {k}="1"' for k, v in pairs if v)
    return f"<{prefix}printOptions{body}/>" if body else ""


def _esc(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _header_footer(prefix: str, hf: HeaderFooter) -> str:
    attrs = ""
    if hf.different_odd_even:
        attrs += ' differentOddEven="1"'
    if hf.different_first:
        attrs += ' differentFirst="1"'
    if not hf.scale_with_doc:
        attrs += ' scaleWithDoc="0"'
    if not hf.align_with_margins:
        attrs += ' alignWithMargins="0"'
    texts = [("oddHeader", hf.odd_header), ("oddFooter", hf.odd_footer),
             ("evenHeader", hf.even_header), ("evenFooter", hf.even_footer),
             ("firstHeader", hf.first_header), ("firstFooter", hf.first_footer)]  # fmt: skip
    body = "".join(f"<{prefix}{k}>{_esc(v)}</{prefix}{k}>" for k, v in texts if v)
    if not body and not attrs:
        return ""
    return f"<{prefix}headerFooter{attrs}>{body}</{prefix}headerFooter>"


def _fit(element: bytes | None, prefix: str, fit: bool) -> bytes:
    """``sheetPr`` with ``pageSetUpPr``'s ``fitToPage`` set or removed."""
    p = prefix.encode()
    if element is None:
        if not fit:
            return b""
        return b"<" + p + b"sheetPr><" + p + b'pageSetUpPr fitToPage="1"/></' + p + b"sheetPr>"
    found = re.search(rb"<(?:[\w.-]+:)?pageSetUpPr\b([^>]*?)/>", element)
    if found is not None:
        attrs = re.sub(rb'\s+fitToPage="[^"]*"', b"", found[1])
        if fit:
            attrs += b' fitToPage="1"'
        tag = b"<" + p + b"pageSetUpPr" + attrs + b"/>" if attrs.strip() else b""
        return element[: found.start()] + tag + element[found.end() :]
    if not fit:
        return element
    tag = b"<" + p + b'pageSetUpPr fitToPage="1"/>'
    if element.endswith(b"/>"):
        return element[:-2] + b">" + tag + b"</" + p + b"sheetPr>"
    close = element.rindex(b"</")
    return element[:close] + tag + element[close:]


def stage(change: PageSetupChange) -> Stage:
    """The hooks and inserts that write ``change`` into a sheet."""
    hooks: dict[str, Hook] = {}
    inserts: dict[str, Insert] = {}

    def after(name: str) -> tuple[str, ...]:
        return ORDER[ORDER.index(name) + 1 :]

    def setup(element: bytes, prefix: bytes) -> bytes | None:
        return _setup(element or None, prefix.decode(), change).encode()

    hooks["pageSetup"] = setup
    inserts["pageSetup"] = (after("pageSetup"), lambda prefix: setup(b"", prefix) or b"")

    margins = change.margins

    def margin(element: bytes, prefix: bytes) -> bytes | None:
        return _margins(prefix.decode(), margins).encode() if margins is not None else None

    hooks["pageMargins"] = margin
    inserts["pageMargins"] = (
        after("pageMargins"),
        lambda prefix: _margins(prefix.decode(), margins or _DEFAULT_MARGINS).encode(),
    )
    if change.options is not None:
        options = change.options

        def made_options(prefix: bytes) -> bytes:
            return _options(prefix.decode(), options).encode()

        hooks["printOptions"] = lambda e, prefix: made_options(prefix)
        inserts["printOptions"] = (after("printOptions"), made_options)
    if change.header_footer is not None:
        hf = change.header_footer

        def made_hf(prefix: bytes) -> bytes:
            return _header_footer(prefix.decode(), hf).encode()

        hooks["headerFooter"] = lambda e, prefix: made_hf(prefix)
        inserts["headerFooter"] = (after("headerFooter"), made_hf)
    if change.fit_to_page is not None:
        fit = change.fit_to_page
        hooks["sheetPr"] = lambda e, prefix: _fit(e, prefix.decode(), fit)
        inserts["sheetPr"] = (after("sheetPr"), lambda prefix: _fit(None, prefix.decode(), fit))
    return hooks, inserts


def _outline_pr(element: bytes | None, prefix: str, changes: dict[str, bool | None]) -> bytes:
    """``sheetPr`` with ``outlinePr``'s attributes changed (``True``, the default, removes one)."""
    p = prefix.encode()
    found = re.search(rb"<(?:[\w.-]+:)?outlinePr\b([^>]*?)/>", element or b"")
    attrs = found[1] if found else b""
    for key, value in changes.items():
        if value is None:
            continue
        attrs = re.sub(rb"\s+" + key.encode() + rb'="[^"]*"', b"", attrs)
        if not value:
            attrs += b" " + key.encode() + b'="0"'
    tag = b"<" + p + b"outlinePr" + attrs + b"/>" if attrs.strip() else b""
    if element is None:
        return b"<" + p + b"sheetPr>" + tag + b"</" + p + b"sheetPr>" if tag else b""
    if found is not None:
        out = element[: found.start()] + tag + element[found.end() :]
        # emptied, it goes, as Excel drops it (and as a tab color's removal does)
        bare = rb"<(?:[\w.-]+:)?sheetPr\s*(?:/>|>\s*</(?:[\w.-]+:)?sheetPr>)"
        return b"" if re.fullmatch(bare, out) else out
    if not tag:
        return element
    if element.endswith(b"/>"):
        return element[:-2] + b">" + tag + b"</" + p + b"sheetPr>"
    setup = re.search(rb"<(?:[\w.-]+:)?pageSetUpPr\b", element)
    at = setup.start() if setup else element.rindex(b"</")
    return element[:at] + tag + element[at:]


def outline_stage(summary_below: bool | None, summary_right: bool | None) -> Stage:
    """The hook and insert that set ``sheetPr``'s ``outlinePr``."""
    changes = {"summaryBelow": summary_below, "summaryRight": summary_right}
    after = ORDER[ORDER.index("sheetPr") + 1 :]
    hooks: dict[str, Hook] = {"sheetPr": lambda e, prefix: _outline_pr(e, prefix.decode(), changes)}
    inserts: dict[str, Insert] = {
        "sheetPr": (after, lambda prefix: _outline_pr(None, prefix.decode(), changes))
    }
    return hooks, inserts
