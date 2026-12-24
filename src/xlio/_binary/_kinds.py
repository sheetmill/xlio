"""The records of an ``.xlsb`` part that are not converted, and what an xlsx file has for each.

The numbers are those of [MS-XLSB] 2.3.2.
"""

from __future__ import annotations

from xlio._binary._markup import NotRead

__all__ = ["kinds", "opened", "within"]

# What a record stands for that is not converted: the path an xlsx file has it at, below the
# part's root. A block ends with the record given; what is inside it goes with it.
_FUTURE = {35: ("extLst", 36)}  # records of versions after the format's first
_BLOCKS: dict[str, dict[int, tuple[str, int]]] = {
    "worksheet": _FUTURE | {
        133: ("sheetViews", 134), 139: ("sheetViews", 140), 390: ("cols", 391),
        500: ("scenarios", 501), 161: ("autoFilter", 162), 530: ("sortState", 531),
        495: ("dataConsolidate", 496), 422: ("customSheetViews", 425),
        653: ("customSheetViews", 654), 461: ("conditionalFormatting", 462),
        573: ("dataValidations", 574), 479: ("headerFooter", 480), 392: ("rowBreaks", 393),
        394: ("colBreaks", 395), 605: ("cellWatches", 606), 648: ("ignoredErrors", 650),
        594: ("smartTags", 595), 638: ("oleObjects", 640), 643: ("controls", 645),
        554: ("webPublishItems", 555), 660: ("tableParts", 662),
    },
    "workbook": _FUTURE | {
        135: ("bookViews", 136), 664: ("functionGroups", 666), 384: ("pivotCaches", 385),
        597: ("smartTagTypes", 598), 554: ("webPublishObjects", 555),
        608: ("crashErrors", 609),
    },
    "styleSheet": _FUTURE,
    "metadata": {380: ("metadataStrings", 381), 372: ("mdxMetadata", 373)},
}  # fmt: skip
_SINGLE: dict[str, dict[int, str]] = {
    "worksheet": {
        147: "sheetPr", 651: "sheetPr", 485: "sheetFormatPr", 663: "sheetCalcPr",
        536: "protectedRanges", 680: "protectedRanges", 678: "sheetProtection",
        669: "sheetProtection", 679: "sheetProtection", 537: "phoneticPr", 494: "hyperlinks",
        477: "printOptions", 476: "pageMargins", 478: "pageSetup", 652: "pageSetup",
        625: "customProperties", 550: "drawing", 551: "legacyDrawing", 552: "legacyDrawingHF",
        562: "picture",
    },
    "workbook": {
        548: "fileSharing", 676: "fileSharing", 534: "workbookProtection",
        677: "workbookProtection", 549: "oleSize", 397: "customWorkbookViews", 154: "smartTagPr",
        553: "webPublishing",
    },
    "styleSheet": {},
    "metadata": {},
}  # fmt: skip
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
    out.add(path)
    return kind, last, 1


def within(inside: tuple[int, int, int], kind: int) -> tuple[int, int, int] | None:
    first, last, depth = inside
    if kind == first:
        return first, last, depth + 1
    if kind != last:
        return inside
    return (first, last, depth - 1) if depth > 1 else None
