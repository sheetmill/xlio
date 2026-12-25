"""The records of an ``.xlsb`` part that are not converted, and what an xlsx file has for each.

The numbers are those of [MS-XLSB] 2.3.2.
"""

from __future__ import annotations

from xlio._binary._markup import NotRead

__all__ = ["counted", "extension", "kinds", "opened", "within"]

# What a record stands for that is not converted: the path an xlsx file has it at, below the
# part's root. A block ends with the record given; what is inside it goes with it.
_FUTURE = {35: ("extLst", 36)}  # records of versions after the format's first
_BLOCKS: dict[str, dict[int, tuple[str, int]]] = {
    "worksheet": _FUTURE | {
        500: ("scenarios", 501),
        495: ("dataConsolidate", 496), 422: ("customSheetViews", 425),
        653: ("customSheetViews", 654),
        594: ("smartTags", 595), 638: ("oleObjects", 640), 643: ("controls", 645),
        554: ("webPublishItems", 555),
    },
    "workbook": _FUTURE | {
        664: ("functionGroups", 666),
        597: ("smartTagTypes", 598), 554: ("webPublishObjects", 555),
        608: ("crashErrors", 609),
    },
    "styleSheet": _FUTURE,
    "metadata": {380: ("metadataStrings", 381), 372: ("mdxMetadata", 373)},
}  # fmt: skip
_COUNTED = {639: "oleObjects", 644: "controls"}
"""The things a list is counted by, where it is not the list that counts: the path of each."""
_LISTS = frozenset({638, 643})  # the lists of those
_URIS = {
    1103: "{FC87AEE6-9EDD-4A0A-B7FB-166176984837}",  # protected ranges
    1104: "{FC87AEE6-9EDD-4A0A-B7FB-166176984837}",
    1169: "{01252117-D84E-4E92-8308-4BE1C098FCBB}",  # errors not to be marked
    2068: "{F7C9EE02-42E1-4005-9D12-6889AFFD525C}",  # web extensions
    2091: "{140A7094-0E35-4892-8432-C4D2E57EDEB5}",  # the workbook's properties of Excel 2013
}
"""The URI an xlsx file has an extension under that is not converted, by its first record."""
_SINGLE: dict[str, dict[int, str]] = {
    "worksheet": {625: "customProperties"},
    "workbook": {397: "customWorkbookViews", 154: "smartTagPr", 553: "webPublishing"},
    "styleSheet": {},
    "metadata": {},
}
_SILENT: dict[str, frozenset[int]] = {
    # Alternate content (37, 38) is read as what stands around it. 3072 is a record's unique id,
    # 1024 and 1045 the font's descent, kept to place the text of a row Excel has not laid out.
    "worksheet": frozenset({37, 38, 129, 1024, 1045, 3072}),
    # 155 asks for a repair, 2071 is the folder the file was saved in, 3073 a document's revision.
    "workbook": frozenset({37, 38, 131, 143, 144, 155, 353, 354, 2071, 3072, 3073}),
    # The records that open and close lists, and 1025, the fonts Excel knows.
    "styleSheet": frozenset({278, 473, 474, 505, 506, 509, 511, 565, 566, 569, 570, 603, 604, 611,
                             612, 613, 614, 615, 616, 619, 620, 1025, 3072}),
    "metadata": frozenset({37, 38, 332, 334, 336, 338, 340}),
}  # fmt: skip


def kinds(
    root: str,
) -> tuple[dict[int, tuple[str, int]], dict[int, str], frozenset[int]]:
    return _BLOCKS[root], _SINGLE[root], _SILENT[root]


def opened(blocks: dict[int, tuple[str, int]], kind: int, out: NotRead) -> tuple[int, int, int]:
    """A block that is left out, from its first record: its first and last, and how deep."""
    path, last = blocks[kind]
    if kind not in _LISTS:
        out.add(path)
    return kind, last, 1


def counted(inside: tuple[int, int, int], kind: int, out: NotRead) -> None:
    """Say a record of the block left out, if it is what the block's list is counted by."""
    path = _COUNTED.get(kind)
    if path is not None and inside[0] in _LISTS:
        out.add(path)


def extension(kind: int, out: NotRead) -> tuple[int, int, int] | None:
    """A later version's block that is left out, from the first record in it."""
    path, last = _FUTURE[35]
    if kind == last:
        out.add(path)
        return None
    out.add_extension(path, kind, _URIS.get(kind))
    return within((35, last, 1), kind)


def within(inside: tuple[int, int, int], kind: int) -> tuple[int, int, int] | None:
    first, last, depth = inside
    if kind == first:
        return first, last, depth + 1
    if kind != last:
        return inside
    return (first, last, depth - 1) if depth > 1 else None
