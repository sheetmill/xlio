"""Pivot tables: a sheet's pivot table parts and the cache definitions they read from.

Read as the file stores them, values spelled as the file spells them; elements not modeled
(conditional formats, extensions) are kept in ``unparsed``. The
cache's records are streamed on demand (``PivotCache.records``).
"""

from __future__ import annotations

import datetime
import xml.etree.ElementTree as ET
from collections.abc import Callable, Iterator, Sequence
from dataclasses import dataclass, field
from typing import Any, BinaryIO, ClassVar, Literal, TypeAlias, cast, overload

from xlio._cells import unescape
from xlio._errors import ErrorCode
from xlio._styles import DifferentialFormat
from xlio._tables import AutoFilter, TableStyleElementType, read_autofilter
from xlio._types import Unparsed, choice, double, finite, flag, integer, local, unsigned

CacheValue: TypeAlias = "str | float | bool | datetime.datetime | ErrorCode | None"
"""A cache's item: text (``s``), a number (``n``), a boolean (``b``), a date (``d``), an error
(``e``; an error text Excel does not show is kept as text) or a missing value (``m``, ``None``)."""

SubtotalFunction = Literal[
    "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP",
    "var", "varP",
]  # fmt: skip
"""A field's subtotal function, as the file names it (``default``: the data field's own)."""

ItemType = Literal[
    "data", "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev",
    "stdDevP", "var", "varP", "grand", "blank",
]  # fmt: skip
"""What an item or a line is: an item of the field (``data``), a subtotal, the grand total, or a
blank line."""

DataFunction = Literal[
    "sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var",
    "varp",
]  # fmt: skip
"""How a data field summarizes its values, as the file names it."""

SortType = Literal["manual", "ascending", "descending"]
"""How a field's items are ordered (``sortType``)."""

GroupBy = Literal["range", "seconds", "minutes", "hours", "days", "months", "quarters", "years"]
"""What a field's items are grouped by (``groupBy``): ``range`` for numbers, a period for dates."""
_GROUP_BY: tuple[GroupBy, ...] = (
    "range", "seconds", "minutes", "hours", "days", "months", "quarters", "years",
)  # fmt: skip

Axis = Literal["axisRow", "axisCol", "axisPage", "axisValues"]
SourceType = Literal["worksheet", "external", "consolidation", "scenario"]
_SOURCES: tuple[SourceType, ...] = ("worksheet", "external", "consolidation", "scenario")
_AXES: tuple[Axis, ...] = ("axisRow", "axisCol", "axisPage", "axisValues")
_ITEM_TYPES: tuple[ItemType, ...] = (
    "data", "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev",
    "stdDevP", "var", "varP", "grand", "blank",
)  # fmt: skip
_DATA_FUNCTIONS: tuple[DataFunction, ...] = (
    "sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var",
    "varp",
)  # fmt: skip
_SUBTOTALS: tuple[SubtotalFunction, ...] = (
    "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP", "var", "varP",
)  # fmt: skip


@dataclass(frozen=True, slots=True)
class PivotLocation:
    """Where a pivot table is drawn (``location``).

    Attributes:
        ref: The range of its body, the page fields above it left out.
        first_header_row: The header row, counted from the range's first row (0).
        first_data_row: The first row of values, counted the same way.
        first_data_column: The first column of values, counted from the range's first column.
        rows_per_page: Page fields per column of the page area (``rowPageCount``).
        columns_per_page: Page fields per row of the page area (``colPageCount``).
    """

    ref: str
    first_header_row: int
    first_data_row: int
    first_data_column: int
    rows_per_page: int = 0
    columns_per_page: int = 0


@dataclass(frozen=True, slots=True)
class PivotItem:
    """An item of a pivot field (``item``).

    Attributes:
        type: What the item is (``t``; ``data`` for an item of the field's values).
        index: The cache field's item it shows (``x``), or ``None``.
        value: That item's value, or ``None`` for a total, a missing value or an item the cache
            does not hold.
        caption: A name given to the item (``n``), or ``None``.
        hidden: Hidden by a filter (``h``).
        show_details: Its details shown (``sd``).
        missing: No record holds it now (``m``): an item a refresh keeps though its value is gone.
        calculated: A calculated item (``f``; its formula in ``PivotTable.calculated_items``).
    """

    type: ItemType
    index: int | None
    value: CacheValue
    caption: str | None = None
    hidden: bool = False
    show_details: bool = True
    missing: bool = False
    calculated: bool = False


@dataclass(frozen=True, slots=True)
class PivotSortScope:
    """Where a field's items are sorted by a data field's values (``autoSortScope``).

    Attributes:
        data_field: The data field whose values order the items, by its index among the
            table's data fields.
        line: The line of the other axis whose values order them, as each of its fields' item:
            pairs of a pivot field's index and an item's index among that field's items; empty
            for the grand total's line.
    """

    data_field: int
    line: tuple[tuple[int, int], ...] = ()


@dataclass(frozen=True, slots=True)
class PivotField:
    """A field of a pivot table (``pivotField``), joined with the cache field it reads.

    The reader fills every attribute; ``compact``, ``outline``, ``show_all`` and
    ``multiple_items`` are never ``None`` when read. To :meth:`xlio.edit.Sheet.add_pivot_table`,
    which takes the fields' settings as this type, ``None`` (and ``()`` for ``items``, ``False``
    for ``data_field``) means "not given": the build derives ``axis``, ``data_field`` and
    ``items`` from its rows, columns, pages and values and its computation, ``show_all`` as
    Excel builds a field (``showAll="0"``), ``compact`` and ``outline`` from the table's form,
    and ``multiple_items`` from the page field's items shown (two or more, one hidden at least);
    a value given is taken as written, and one that contradicts the build is refused.

    Attributes:
        name: The cache field's name (the source column's header).
        caption: A name given to the field in the pivot table (its ``name``), or ``None``.
        axis: The area it is placed in, or ``None`` for none.
        data_field: It is summarized as a data field.
        items: Its items, in the order shown.
        subtotals: Its subtotal functions: ``default`` while ``defaultSubtotal`` holds, which
            it does unless it says otherwise or another function is named.
        compact: Shown in compact form.
        outline: Shown in outline form.
        subtotal_top: Subtotals above the items.
        show_all: Items without data shown.
        number_format: Its number format's id (``numFmtId``), or ``None``.
        sort_type: How its items are ordered (``sortType``): ``manual`` keeps them in the order
            stored, which a refresh keeps.
        repeat_labels: Its item labels repeated on each line (the ``x14`` extension's
            ``fillDownLabels``).
        blank_line: A blank line after each of its items (``insertBlankRow``).
        sort_by: Its items sorted by a data field's values (``autoSortScope``), in the order
            ``sort_type`` gives, or ``None``.
        multiple_items: A page field allowing several items to be chosen
            (``multipleItemSelectionAllowed``).
        include_new_items: An item new in the source is shown though others are hidden ("Include
            new items in manual filter", ``includeNewItemsInFilter``); off, it is hidden.
        page_break: "Insert page break after each item" (``insertPageBreak``).
    """

    name: str
    caption: str | None = None
    axis: Axis | None = None
    data_field: bool = False
    items: tuple[PivotItem, ...] = ()
    subtotals: tuple[SubtotalFunction, ...] = ("default",)
    compact: bool | None = None
    outline: bool | None = None
    subtotal_top: bool = True
    show_all: bool | None = None
    number_format: int | None = None
    sort_type: SortType = "manual"
    repeat_labels: bool = False
    blank_line: bool = False
    sort_by: PivotSortScope | None = None
    multiple_items: bool | None = None
    include_new_items: bool = False
    page_break: bool = False


def cache_field_names(headers: Sequence[str]) -> tuple[str, ...]:
    """The names a pivot cache gives the fields of a source with these headers, in column order.

    As Excel names them (capture ``pivot_source_change``, case ``ins_named``, both platforms): a
    header repeated, whatever its case, takes the next number its name is free with (``Units``,
    ``Units2``); the others keep their text (a header that is itself a numbered name taken, as
    ``a2`` after ``a`` and ``A``, is numbered the same way: not captured).
    ``PivotRefresh.source`` and the computation's inputs key on these names.

    Raises:
        ValueError: An empty header (Excel makes no pivot table of a source with one).
    """
    out: list[str] = []
    taken: set[str] = set()
    for header in headers:
        if not header:
            raise ValueError("a source column without a header")
        name, k = header, 1
        while name.casefold() in taken:
            k += 1
            name = f"{header}{k}"
        taken.add(name.casefold())
        out.append(name)
    return tuple(out)


ALL_ITEMS = 1048832
"""A line's member standing for every item of its field (``<x v="1048832"/>``): the outer members
of the innermost field's subtotal-by-function lines, which follow every group."""


@dataclass(frozen=True, slots=True)
class PivotLine:
    """A row or column of a pivot table's body (``i`` in ``rowItems`` or ``colItems``).

    Attributes:
        type: What the line is: ``data`` for items, a subtotal function, ``grand`` or ``blank``.
        repeat: How many leading members it repeats from the line before (``r``).
        members: The rest, each an index into the items of the axis's next field (``x v``).
        data_field: The data field it shows, where the values field is on this axis (``i``).
    """

    type: ItemType
    repeat: int
    members: tuple[int, ...]
    data_field: int = 0


@dataclass(frozen=True, slots=True)
class DataField:
    """A data field (``dataField``).

    Attributes:
        name: Its caption (``Sum of Amount``).
        field: The pivot field it summarizes, by index (``fld``).
        function: How it summarizes (``subtotal``).
        show_data_as: How its values are shown (``showDataAs``, ``normal`` by default), or by the
            x14 extension's ``pivotShowAs`` where present: ``percentOfParentRow``,
            ``percentOfParentCol``, ``percentOfParent``, ``percentOfRunningTotal``,
            ``rankAscending``, ``rankDescending``.
        base_field: The field a shown-as calculation refers to (``baseField``).
        base_item: The item it refers to (``baseItem``).
        number_format: Its number format's id (``numFmtId``), or ``None``.
    """

    name: str
    field: int
    function: DataFunction = "sum"
    show_data_as: str = "normal"
    base_field: int = -1
    base_item: int = 1048832
    number_format: int | None = None


@dataclass(frozen=True, slots=True)
class PageField:
    """A field in the page area (``pageField``).

    Attributes:
        field: The pivot field, by index (``fld``).
        item: The item chosen, by index, or ``None`` for all.
        name: Its OLAP name (``name``), or ``None``.
        caption: Its caption (``cap``), or ``None``.
    """

    field: int
    item: int | None = None
    name: str | None = None
    caption: str | None = None


@dataclass(frozen=True, slots=True)
class PivotFilter:
    """A filter on a field of a pivot table (``filter``): by label, value, date or Top 10.

    The items hidden one by one, or by a slicer, are not filters: ``PivotItem.hidden``.

    The reader fills ``id`` and ``eval_order``, and gives ``value1`` and ``value2`` as texts. Given
    to :mod:`xlio.edit`, ``None`` there and for ``auto_filter`` means "derive it", in the form Excel
    writes for the type: the next id, an ``eval_order`` of -1 (Excel applies filters in their order
    and ignores it), and the comparison made of ``value1`` and ``value2``.

    Attributes:
        field: The pivot field, by index (``fld``).
        filter_type: What it compares, as the file names it (``type``: ``captionEqual``,
            ``valueGreaterThan``, ``dateBetween``, ``count``, ...).
        id: Its id in the table.
        eval_order: When it is applied among the filters (``evalOrder``).
        name: Its name, or ``None``; a timeline's filter has the field's.
        auto_filter: The comparison and its values, as an autofilter of one column, or ``None``.
        whole_day: Dates compared by whole days (the ``x15`` extension's ``useWholeDay``);
            without it, "equals" a day keeps its midnight alone. Excel's menus, and its object
            model unless asked, write no mark
            (https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/windows/pivot_whole_day.tsv).
        data_field: For a value or Top 10 filter, the data field whose totals it compares, by its
            place among the table's data fields (``iMeasureFld``), or ``None``.
        value1: The value it compares with, as the file stores it, a text (``stringValue1``), or
            ``None``: a label or value filter's; the others' are in ``auto_filter`` alone. Of a new
            filter, a text or number for a label filter (the file keeps no difference between
            ``"5"`` and 5), a number for a value filter, a ``datetime`` for a date filter. A Top 10
            filter's is in its ``auto_filter`` (:class:`Top10`), which it needs.

            A new ``captionEqual`` without an ``auto_filter`` is written as Excel's object model
            writes it, a list of one text (``FilterColumn.values``), which Excel matches with the
            whole text an item shows, never by value: ``0.5`` does not match a half shown as
            ``50%``. For a comparison of values, as Excel's menus write one by a number, give
            ``auto_filter`` with a :class:`CustomFilter`
            (https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/windows/pivot_number_format.tsv).
        value2: The second, where it has two (``stringValue2``), or ``None``.
    """

    field: int
    filter_type: str
    id: int | None = None
    eval_order: int | None = None
    name: str | None = None
    auto_filter: AutoFilter | None = None
    whole_day: bool = False
    data_field: int | None = None
    value1: str | float | datetime.datetime | None = None
    value2: str | float | datetime.datetime | None = None


@dataclass(frozen=True, slots=True)
class CalculatedItem:
    """A calculated item (``calculatedItem``): an item of a field that is a formula.

    Attributes:
        field: The field it is an item of, by index.
        name: The item's name.
        formula: Its formula as stored, without ``=``: items as ``Region[East]``, or by their
            place (``Region[1]``, ``Region[-1]``).
    """

    field: int
    name: str
    formula: str


@dataclass(frozen=True, slots=True)
class PivotStyleInfo:
    """A pivot table's style and its options (``pivotTableStyleInfo``)."""

    name: str | None
    show_row_headers: bool = False
    show_column_headers: bool = False
    show_row_stripes: bool = False
    show_column_stripes: bool = False
    show_last_column: bool = False


@dataclass(frozen=True, slots=True)
class PivotSource:
    """Where a cache reads its data (``cacheSource`` and its ``worksheetSource``).

    Attributes:
        type: The kind of source.
        sheet: The source sheet's name, or ``None``.
        ref: The source range, or ``None``.
        name: A table or defined name the source is given by, or ``None``.
    """

    type: SourceType
    sheet: str | None = None
    ref: str | None = None
    name: str | None = None


@dataclass(frozen=True, slots=True)
class GroupRange:
    """How a grouped field's items are grouped by ranges (``rangePr``).

    Excel groups dates by periods into fields it adds, numbers by steps in place
    (capture ``pivot_group``): the groups run from ``start`` to ``end`` by ``interval``,
    values outside them under ``<start`` and ``>end``.

    Attributes:
        group_by: Numbers by ``range``, dates by a period (``groupBy``).
        start: The first group's start (``startNum``, or ``startDate`` for dates), or ``None``.
        end: The last group's end (``endNum`` or ``endDate``), or ``None``.
        interval: The step (``groupInterval``): numbers, or days.
        auto_start: The start follows the data on a refresh (``autoStart``).
        auto_end: The end follows the data on a refresh (``autoEnd``).
    """

    group_by: GroupBy = "range"
    start: float | datetime.datetime | None = None
    end: float | datetime.datetime | None = None
    interval: float = 1
    auto_start: bool = True
    auto_end: bool = True


@dataclass(frozen=True, slots=True)
class FieldGroup:
    """A cache field's grouping (``fieldGroup``).

    A field Excel adds when it groups dates (``Years (Date)``) or by hand (``Num2``) has a
    ``base``, the field grouped, and the groups' ``items``; the field grouped names the coarsest
    such field as its ``parent``; numbers grouped by steps are grouped in place (their own
    ``base``). Group membership is computed, never stored in the records.

    Attributes:
        parent: The field grouping this one's items, by index (``par``), or ``None``.
        base: The field whose values this one groups, by index (``base``), or ``None``.
        range: Grouping by ranges (``rangePr``), or ``None``.
        discrete: Grouping by hand (``discretePr``): each of the base field's shared items' group,
            an index into ``items``.
        items: The groups (``groupItems``): texts for ranges (``<start``, the groups, ``>end``);
            by hand, the values left alone, then the groups' names.
    """

    parent: int | None = None
    base: int | None = None
    range: GroupRange | None = None
    discrete: tuple[int, ...] = ()
    items: tuple[CacheValue, ...] = ()


@dataclass(frozen=True, slots=True)
class CacheField:
    """A field of a pivot cache (``cacheField``).

    Attributes:
        name: Its name (the source column's header).
        items: Its shared items, in file order (the values its records and items point to).
        number_format: Its number format's id.
        formula: A calculated field's formula, or ``None``.
        grouped: The field takes part in a grouping (``fieldGroup``: see ``group``).
        contains_blank: Its values include blanks (``sharedItems containsBlank``).
        contains_date: They include dates (``containsDate``).
        contains_integer: Its numbers are all whole (``containsInteger``).
        contains_mixed_types: They are of more than one type (``containsMixedTypes``).
        contains_non_date: They include values other than dates (``containsNonDate``).
        contains_number: They include numbers (``containsNumber``).
        contains_semi_mixed_types: They include text, or blanks among other values
            (``containsSemiMixedTypes``).
        contains_string: They include text (``containsString``).
        long_text: Some text is longer than 255 characters (``longText``).
        min_value: The least number, or ``None`` (``minValue``).
        max_value: The greatest number, or ``None`` (``maxValue``).
        min_date: The earliest date, or ``None`` (``minDate``).
        max_date: The latest date, or ``None`` (``maxDate``; a whole day's, the day after).
        group: Its grouping (``fieldGroup``), or ``None``.
        database_field: It has a column of the source, and values in the records
            (``databaseField``); a field grouping adds has none.
    """

    name: str
    items: tuple[CacheValue, ...]
    number_format: int = 0
    formula: str | None = None
    grouped: bool = False
    contains_blank: bool = False
    contains_date: bool = False
    contains_integer: bool = False
    contains_mixed_types: bool = False
    contains_non_date: bool = True
    contains_number: bool = False
    contains_semi_mixed_types: bool = True
    contains_string: bool = True
    long_text: bool = False
    min_value: float | None = None
    max_value: float | None = None
    min_date: datetime.datetime | None = None
    max_date: datetime.datetime | None = None
    group: FieldGroup | None = None
    database_field: bool = True


@dataclass(frozen=True, slots=True)
class PivotCache:
    """A pivot cache's definition (``pivotCacheDefinition``).

    Attributes:
        id: The workbook's id for it (``cacheId`` in ``pivotCaches``), or ``None``.
        source: Where it reads its data, or ``None``.
        fields: Its fields.
        refresh_on_load: Excel refreshes it when it opens the workbook (``refreshOnLoad``;
            capture ``pivot_load``).
        save_data: Its records are saved with it (``saveData``).
        record_count: The count of its records, or ``None``.
        created_version: The version of the program that made it.
        refreshed_version: The version of the program that last refreshed it.
        part: The definition's part.
        pivot_cache_id: The number slicer and timeline caches name it by (``pivotCacheId`` in
            its ``x14`` extension), or ``None``; not ``id``.
        refreshed: When it was last refreshed (``refreshedDate``, local time), or ``None``.
        auto_refresh: Excel refreshes it as its source's cells change ("Auto Refresh", an
            extension of Microsoft 365's), for every pivot table on it.
        missing_items_limit: How many items gone from the source a field keeps ("Number of items
            to retain per field", ``missingItemsLimit``); 0 for none, ``None`` for automatic.
        unparsed: Its elements not modeled, its fields' among them (``cacheField/fieldGroup``).
    """

    id: int | None
    source: PivotSource | None
    fields: tuple[CacheField, ...]
    refresh_on_load: bool = False
    save_data: bool = True
    record_count: int | None = None
    created_version: int = 0
    refreshed_version: int = 0
    part: str = ""
    unparsed: tuple[Unparsed, ...] = ()
    pivot_cache_id: int | None = None
    refreshed: datetime.datetime | None = None
    auto_refresh: bool = False
    missing_items_limit: int | None = None
    _calculated: tuple[CalculatedItem, ...] = field(default=(), repr=False)
    _records: Callable[[], Iterator[tuple[CacheValue, ...]]] | None = field(
        default=None, repr=False, compare=False
    )

    def records(self) -> Iterator[tuple[CacheValue, ...]]:
        """The cache's records (``pivotCacheRecords``), streamed one at a time, in file order.

        Each a value per field, a shared item's index resolved to the item. Nothing without a
        records part (a cache saved without its data).

        Raises:
            LimitError: The records hold more values than ``ReadLimits.max_cells``.
            PackageError: The part is refused.
        """
        return self._records() if self._records is not None else iter(())


@dataclass(frozen=True, slots=True)
class PivotAreaReference:
    """One field's part in a pivot area (``reference``): which of its items the area takes.

    Attributes:
        field: The field, by index; ``-2`` is the values field.
        selected: The field's items are part of the area (``selected``); off, the reference only
            places it.
        items: The items, each an index into the field's items (the values field's: into the
            data fields), in file order; empty for every item.
        subtotals: The subtotal lines the area takes, by function (the flags ``defaultSubtotal``,
            ``sumSubtotal``, ...), in the order of ``SubtotalFunction``.
    """

    field: int
    selected: bool = True
    items: tuple[int, ...] = ()
    subtotals: tuple[SubtotalFunction, ...] = ()


@dataclass(frozen=True, slots=True)
class PivotFormat:
    """A pivot table's own format of part of it (``formats/format``).

    A differential format and the area it covers (``pivotArea``), the area's settings as stored.

    Attributes:
        dxf_id: The differential format's index as written (``dxfId``), or ``None``.
        dxf: The differential format, or ``None`` when ``dxf_id`` leads nowhere.
        type: The kind of area (``type``): ``normal`` (by references), ``data``, ``all``,
            ``origin``, ``button``, ``topEnd``, ``topRight`` or ``none``.
        data_only: Only value cells (``dataOnly``).
        label_only: Only label cells (``labelOnly``).
        outline: The area in outline form (``outline``).
        grand_row: The grand total row (``grandRow``).
        grand_col: The grand total column (``grandCol``).
        field: A field, by index (``-2`` the values field), or ``None``.
        axis: The axis it is on, or ``None``.
        offset: A cell or range within the area (``offset``), such as ``A1`` or ``IV1``, or
            ``None``.
        references: Its fields' parts, in file order.
        field_position: The field's place on its axis (``fieldPosition``), or ``None``.
        collapsed_levels_are_subtotals: Collapsed items' lines count as their totals
            (``collapsedLevelsAreSubtotals``).
    """

    dxf_id: int | None
    dxf: DifferentialFormat | None
    type: Literal["none", "normal", "data", "all", "origin", "button", "topEnd", "topRight"] = (
        "normal"
    )
    data_only: bool = True
    label_only: bool = False
    outline: bool = True
    grand_row: bool = False
    grand_col: bool = False
    field: int | None = None
    axis: Axis | None = None
    offset: str | None = None
    references: tuple[PivotAreaReference, ...] = ()
    field_position: int | None = None
    collapsed_levels_are_subtotals: bool = False


@dataclass(frozen=True, slots=True)
class PivotCellRegion:
    """Which parts of its style a pivot table's cell takes, and where it stands in the table.

    Attributes:
        elements: The style's element types that cover the cell, spelled as stored, lowest first:
            Excel draws the last over the others, in the order of :attr:`ORDER` (captures
            ``pivot_regions``, the top one in each cell, and ``pivot_layers_compact`` with its
            twins, every one beneath).
        row_line: The row line it is on, an index into ``PivotTable.row_items``, or ``None``
            (a header row, a page field).
        column_line: The column line it is in, an index into ``PivotTable.column_items``, or
            ``None`` (a row label's column, a page field).
        row_stripe: The row stripe a cell of a row line is in, ``1`` or ``2``, its label cells
            included, where the style shows row stripes; otherwise ``None``. Lines of every
            kind are counted from the first row line, in bands of the first stripe's size, then
            the second's (each 1 unless the style sets it; capture
            ``pivot_layers_more_bands_rows``).
        column_stripe: The column stripe a value cell of a row line is in, the same way,
            columns counted from the first value column (capture
            ``pivot_layers_more_bands_columns``).
    """

    ORDER: ClassVar[tuple[TableStyleElementType, ...]] = (
        "wholeTable",
        "firstColumnStripe",
        "secondColumnStripe",
        "firstRowStripe",
        "secondRowStripe",
        "firstColumn",
        "headerRow",
        "firstHeaderCell",
        "lastHeaderCell",
        "firstTotalCell",
        "lastTotalCell",
        "firstSubtotalColumn",
        "secondSubtotalColumn",
        "thirdSubtotalColumn",
        "firstSubtotalRow",
        "secondSubtotalRow",
        "thirdSubtotalRow",
        "blankRow",
        "firstColumnSubheading",
        "secondColumnSubheading",
        "thirdColumnSubheading",
        "firstRowSubheading",
        "secondRowSubheading",
        "thirdRowSubheading",
        "pageFieldLabels",
        "pageFieldValues",
        "lastColumn",
        "totalRow",
    )
    """The order Excel draws a pivot style's elements in where two cover one cell, bottom
    first: the order of ``elements``. ECMA-376's order of the element types, but the stripes
    (the columns' beneath the rows'), the first column and the header row beneath the rest,
    and the last column and the total row over everything (captures ``pivot_layers_compact``
    and ``pivot_layers_alone_compact``, with their outline, tabular, columns and deep_tabular
    twins: each element's extent, and in every cell the element shown the highest listed)."""

    elements: tuple[TableStyleElementType, ...]
    row_line: int | None = None
    column_line: int | None = None
    row_stripe: Literal[1, 2] | None = None
    column_stripe: Literal[1, 2] | None = None


@dataclass(frozen=True, slots=True)
class PivotTable:
    """A pivot table (a pivot table part, through the sheet's relationships).

    Attributes:
        name: Its name.
        cache: The cache it reads from.
        location: Where it is drawn.
        fields: Its fields, one per cache field.
        row_fields: The fields on rows, by index; ``-2`` is the values field.
        column_fields: The fields on columns, the same way.
        page_fields: The fields in the page area.
        data_fields: Its data fields.
        row_items: The rows of its body, as stored.
        column_items: Its columns, as stored.
        data_caption: The values field's caption (``dataCaption``).
        grand_total_caption: The grand totals' caption, or ``None`` (Excel's own).
        row_header_caption: The row labels' caption (``rowHeaderCaption``), or ``None``
            (Excel's own, ``Row Labels``; capture ``pivot_captions``).
        row_grand_totals: The grand total row at the bottom shown (``rowGrandTotals``; the
            line Excel's UI calls grand totals for columns).
        column_grand_totals: The grand total column at the right shown (``colGrandTotals``;
            Excel's UI: grand totals for rows).
        compact: Compact form.
        outline: Outline form.
        data_on_rows: The values field is on rows.
        style: Its style, or ``None``.
        part: Its part.
        unparsed: Its elements not modeled, its fields' among them (``pivotField/extLst``
            beyond repeated labels, ``dataField/extLst``).
        filters: Its filters by label, value, date or Top 10, in file order; a timeline's is one.
        calculated_items: The calculated items of its fields (its cache's ``calculatedItems``),
            in file order, the solve order: where two meet, the later one is computed.
        custom_list_sort: Its fields sorted in the order of custom lists, days and months among
            them ("Use Custom Lists when sorting", ``customListSort``).
        multiple_field_filters: A field may have filters of several kinds ("Allow multiple
            filters per field", ``multipleFieldFilters``).
        empty_text: The text shown in empty cells (``missingCaption``), or ``None``.
        show_empty: Empty cells show ``empty_text`` ("For empty cells show", ``showMissing``);
            unchecked, they show 0.
        error_text: The text shown for error values (``errorCaption`` where ``showError`` is on;
            ``""`` for none), or ``None``: the errors are shown.
        merge_labels: Item labels merged and centered (``mergeItem``). With ``show_field_headers``
            off and two values or more, Excel merges the column labels a row too low, over the
            captions below them (capture ``pivot_hidden_merges``).
        show_values_row: "Show the Values row": two or more values alone on the columns have a row
            above their names (capture ``pivot_values_row``); on unless the ``x14`` extension's
            ``hideValuesRow`` says otherwise, as Excel writes it for a new table.
        autofit_columns: "Autofit column widths on update" (``useAutoFormatting``).
        preserve_formatting: "Preserve cell formatting on update" (``preserveFormatting``); off, a
            refresh drops the table's own formats.
        show_field_headers: "Display field captions and filter drop downs" (``showHeaders``). Off
            with ``merge_labels``, captions are covered, as that says.
        show_expand_buttons: "Show expand/collapse buttons" (``showDrill``).
        show_tooltips: "Show contextual tooltips" (``showDataTips``).
        classic_layout: "Classic PivotTable layout" (``gridDropZones``).
        enable_show_details: "Enable show details" (``enableDrill``).
        sort_field_list: The field list sorted A to Z (``fieldListSortAscending``); off, in the
            source's order.
        pages_per_line: "Report filter fields per column", or per row where they run over, then
            down (``pageWrap``); 0 for all of them in one.
        pages_over_then_down: The report filters run "Over, Then Down" (``pageOverThenDown``).
        compact_indent: "When in compact form indent row labels": how many characters, 0 to 127;
            one more than the file's ``indent``, whose 127 is none (capture
            ``pivot_hidden_merges``).
        print_expand_buttons: "Print expand/collapse buttons" (``printDrill``).
        print_titles: "Set print titles" (``fieldPrintTitles``): the sheet's print titles are the
            table's labels.
        repeat_labels_on_pages: "Repeat row labels on each printed page" (``itemPrintTitles``).
        alt_title: The alternative text's title (the ``x14`` extension's ``altText``), or ``None``.
        alt_text: Its description (``altTextSummary``), or ``None``.
        column_header_caption: The column labels' caption (``colHeaderCaption``: in compact form,
            the header over the column fields), or ``None`` (Excel's own, ``Column Labels``).
            Excel writes it when the caption is set or the header cell typed over, and keeps it
            typed back as ``Column Labels`` (capture ``pivot_captions``).
        formats: Its own formats of parts of it (``formats``), in file order, a later one
            winning what both set. A record of a shape not modeled (an area by position or by
            cache index, an action other than formatting, an extension) is kept in ``unparsed``
            instead (``formats/format``).

    The options are as a file that does not name them has them; a table Excel makes has
    ``autofit_columns`` and ``repeat_labels_on_pages`` on and a ``compact_indent`` of 1.
    """

    name: str
    cache: PivotCache
    location: PivotLocation
    fields: tuple[PivotField, ...]
    row_fields: tuple[int, ...]
    column_fields: tuple[int, ...]
    page_fields: tuple[PageField, ...]
    data_fields: tuple[DataField, ...]
    row_items: tuple[PivotLine, ...]
    column_items: tuple[PivotLine, ...]
    data_caption: str
    grand_total_caption: str | None = None
    row_header_caption: str | None = None
    row_grand_totals: bool = True
    column_grand_totals: bool = True
    compact: bool = True
    outline: bool = False
    data_on_rows: bool = False
    style: PivotStyleInfo | None = None
    part: str = ""
    unparsed: tuple[Unparsed, ...] = ()
    filters: tuple[PivotFilter, ...] = ()
    calculated_items: tuple[CalculatedItem, ...] = ()
    custom_list_sort: bool = True
    multiple_field_filters: bool = True
    empty_text: str | None = None
    show_empty: bool = True
    error_text: str | None = None
    merge_labels: bool = False
    show_values_row: bool = True
    autofit_columns: bool = False
    preserve_formatting: bool = True
    show_field_headers: bool = True
    show_expand_buttons: bool = True
    show_tooltips: bool = True
    classic_layout: bool = False
    enable_show_details: bool = True
    sort_field_list: bool = False
    pages_per_line: int = 0
    pages_over_then_down: bool = False
    compact_indent: int = 2
    print_expand_buttons: bool = False
    print_titles: bool = False
    repeat_labels_on_pages: bool = False
    alt_title: str | None = None
    alt_text: str | None = None
    column_header_caption: str | None = None
    formats: tuple[PivotFormat, ...] = ()
    _compact_data: bool = field(default=True, repr=False)  # compactData, outlineData: the values
    _outline_data: bool = field(default=False, repr=False)  # field's own form on the rows
    _bands: tuple[int, int, int, int] = field(default=(1, 1, 1, 1), repr=False, compare=False)
    # its style's stripe sizes (first and second row, first and second column), as the sheet
    # reads them from the style the table names; 1 where it names none
    _data_position: int | None = field(default=None, repr=False)  # dataPosition: the values
    # field's place on its axis, kept while it is on none; None: the last

    def regions(self) -> dict[tuple[int, int], PivotCellRegion]:
        """Each cell of the table and its page fields, by (row, column), 1-based: its region.

        Read from the table as stored, its location and its row and column lines, with no
        refresh; the elements are those of its style's options (``style``), whichever style it
        names. Cells of the location past what its stored lines reach (Excel's placeholder of an
        empty table) are left out.

        Raises:
            ValueError: Header offsets past the location (``firstDataRow``,
                ``firstDataColumn``): a file that contradicts itself.
        """
        from xlio._pivot_regions import regions

        return regions(self)

    def format_cells(self, format: PivotFormat) -> frozenset[tuple[int, int]]:  # noqa: A002
        """The cells, by (row, column), 1-based, that one of the table's formats covers.

        Read from the table as stored, its location and its row and column lines, with no
        refresh, by the rules Excel's refresh lays the formats by (``xlio.edit``'s
        ``refresh_pivot``).

        Raises:
            ValueError: An area or a table of a shape whose cells have not been captured
                (named in the message).
        """
        from xlio._pivot_formats import format_cells

        return format_cells(self, format)


_NO_INDENT = 127
"""The ``indent`` of a compact form whose labels are not indented."""

OPTIONS: dict[str, tuple[str, bool]] = {
    "pages_over_then_down": ("pageOverThenDown", False),
    "classic_layout": ("gridDropZones", False),
    "autofit_columns": ("useAutoFormatting", False),
    "preserve_formatting": ("preserveFormatting", True),
    "show_expand_buttons": ("showDrill", True),
    "show_tooltips": ("showDataTips", True),
    "show_field_headers": ("showHeaders", True),
    "enable_show_details": ("enableDrill", True),
    "sort_field_list": ("fieldListSortAscending", False),
    "print_expand_buttons": ("printDrill", False),
    "print_titles": ("fieldPrintTitles", False),
    "repeat_labels_on_pages": ("itemPrintTitles", False),
    "custom_list_sort": ("customListSort", True),
}
"""A table's options that are one attribute each: its name, and what a file without it says."""


@overload
def _x(text: str) -> str: ...
@overload
def _x(text: str | None) -> str | None: ...
def _x(text: str | None) -> str | None:
    """A text attribute as Excel reads it, ``_xHHHH_`` escapes decoded.

    As Excel writes text in a pivot cache and a table (capture ``pivot_control_text``).
    """
    return None if text is None else unescape(text)


def _value(item: ET.Element) -> CacheValue:
    kind, text = local(item.tag), item.get("v")
    if kind == "m" or text is None:
        return None
    if kind == "n":
        return double(text)
    if kind == "b":
        return flag(text, False)
    if kind == "e":
        try:
            return ErrorCode(text)
        except ValueError:
            return text
    if kind == "d":
        try:
            return datetime.datetime.fromisoformat(text)
        except ValueError:
            return text
    return unescape(text)


_FLAGS = {
    "contains_blank": ("containsBlank", False),
    "contains_date": ("containsDate", False),
    "contains_integer": ("containsInteger", False),
    "contains_mixed_types": ("containsMixedTypes", False),
    "contains_non_date": ("containsNonDate", True),
    "contains_number": ("containsNumber", False),
    "contains_semi_mixed_types": ("containsSemiMixedTypes", True),
    "contains_string": ("containsString", True),
    "long_text": ("longText", False),
}


def _date(text: str | None) -> datetime.datetime | None:
    if text is None:
        return None
    try:
        return datetime.datetime.fromisoformat(text)
    except ValueError:
        return None


def _flags(shared: ET.Element | None) -> dict[str, Any]:
    """A ``sharedItems`` element's flags and bounds, as ``CacheField`` takes them."""
    if shared is None:
        return {}
    out: dict[str, Any] = {k: flag(shared.get(a), d) for k, (a, d) in _FLAGS.items()}
    out["min_value"] = double(shared.get("minValue")) if shared.get("minValue") else None
    out["max_value"] = double(shared.get("maxValue")) if shared.get("maxValue") else None
    out["min_date"] = _date(shared.get("minDate"))
    out["max_date"] = _date(shared.get("maxDate"))
    return out


def _number_or_date(number: str | None, date: str | None) -> float | datetime.datetime | None:
    if date is not None:
        return _date(date)
    return double(number) if number is not None else None


def _group(element: ET.Element, unparsed: list[Unparsed]) -> FieldGroup:
    """A ``fieldGroup`` element; children not modeled listed in ``unparsed``."""
    span: GroupRange | None = None
    discrete: tuple[int, ...] = ()
    items: tuple[CacheValue, ...] = ()
    for c in element:
        name = local(c.tag)
        if name == "rangePr":
            get = c.get
            span = GroupRange(
                choice(get("groupBy"), _GROUP_BY, "range"),
                _number_or_date(get("startNum"), get("startDate")),
                _number_or_date(get("endNum"), get("endDate")),
                float(double(get("groupInterval")) or 1),
                flag(get("autoStart"), True),
                flag(get("autoEnd"), True),
            )
        elif name == "discretePr":
            discrete = tuple(unsigned(x.get("v"), 0) for x in c if local(x.tag) == "x")
        elif name == "groupItems":
            items = tuple(_value(i) for i in c)
        else:
            unparsed.append(Unparsed(f"fieldGroup/{name}", c))
    return FieldGroup(integer(element.get("par")), integer(element.get("base")), span, discrete,
                      items)  # fmt: skip


_CHUNK = 1 << 16
_KEPT = 65_536  # the readings read_records keeps, whatever a part holds


def read_records(
    stream: BinaryIO, part: str, fields: tuple[CacheField, ...], limit: int
) -> Iterator[tuple[CacheValue, ...]]:
    """The records of a ``pivotCacheRecords`` part, streamed one ``<r>`` at a time.

    A part repeats a few tags and item indexes many times: each is read once and kept (up to
    ``_KEPT`` of each).
    """
    from xlio._package import LimitError, PackageError

    parser: ET.XMLPullParser[ET.Element] = ET.XMLPullParser(events=("start", "end"))
    root: ET.Element | None = None
    seen = 0
    names: dict[str, str] = {}  # tag -> its local name
    indexes: dict[str | None, int] = {}  # an <x>'s v -> the item index read from it

    with stream:
        try:
            while True:
                chunk = stream.read(_CHUNK)
                if chunk:
                    parser.feed(chunk)
                else:
                    parser.close()
                for pair in parser.read_events():
                    event, element = cast(tuple[str, ET.Element], pair)
                    if root is None:
                        root = element
                        continue
                    if event != "end":
                        continue
                    name = names.get(element.tag)
                    if name is None:
                        name = local(element.tag)
                        if len(names) < _KEPT:
                            names[element.tag] = name
                    if name != "r":
                        continue
                    record: list[CacheValue] = []
                    for k, value in enumerate(element):
                        name = names.get(value.tag)
                        if name is None:
                            name = local(value.tag)
                            if len(names) < _KEPT:
                                names[value.tag] = name
                        if name == "x":
                            items = fields[k].items if k < len(fields) else ()
                            v = value.get("v")
                            index = indexes.get(v)
                            if index is None:
                                index = unsigned(v, 0)
                                if len(indexes) < _KEPT:
                                    indexes[v] = index
                            record.append(items[index] if index < len(items) else None)
                        else:
                            record.append(_value(value))
                    seen += max(len(record), 1)
                    if seen > limit:
                        raise LimitError(f"{part}: more than the limit of {limit} values")
                    root.clear()
                    yield tuple(record)
                if not chunk:
                    return
        except ET.ParseError as exc:
            raise PackageError(f"{part}: {exc}") from exc


_CACHE_MODELED = frozenset({"cacheSource", "cacheFields", "calculatedItems"})
_CACHE_EXT = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"  # x14:pivotCacheDefinition, Excel's case


def _slicer_id(ext_list: ET.Element) -> int | None:
    """The cache's number for slicers and timelines, in its ``x14`` extension, or ``None``."""
    for ext in ext_list:
        if ext.get("uri") == _CACHE_EXT:
            for x14 in (x for x in ext if local(x.tag) == "pivotCacheDefinition"):
                return integer(x14.get("pivotCacheId"))
    return None


_AUTO_REFRESH_EXT = "{DA1E1B2C-A1EE-400B-A0BD-712935E3C959}"  # xlpar:autoRefresh, Excel's case


def _auto_refresh(ext_list: ET.Element) -> bool:
    """Auto Refresh, the text of an extension of the cache's."""
    return any(flag((x.text or "").strip(), False)
               for ext in ext_list if ext.get("uri") == _AUTO_REFRESH_EXT
               for x in ext if local(x.tag) == "autoRefresh")  # fmt: skip


def _calculated(
    element: ET.Element, fields: Sequence[CacheField], unparsed: list[Unparsed]
) -> Iterator[CalculatedItem]:
    """The ``calculatedItems``: each its formula and the item its ``pivotArea`` names."""
    for c in element:
        references = [r for r in c.iter() if local(r.tag) == "reference"]
        xs = [x for r in references for x in r if local(x.tag) == "x"]
        k = integer(references[0].get("field")) if len(references) == 1 else None
        item = integer(xs[0].get("v")) if len(xs) == 1 else None
        formula = _x(c.get("formula"))
        if (
            formula is not None
            and k is not None
            and 0 <= k < len(fields)
            and item is not None
            and 0 <= item < len(fields[k].items)
            and isinstance(name := fields[k].items[item], str)
        ):
            yield CalculatedItem(k, name, formula)
        else:
            unparsed.append(Unparsed(f"calculatedItems/{local(c.tag)}", c))


def _refreshed(text: str | None) -> datetime.datetime | None:
    serial = finite(text, float("nan"))
    if not 0 <= serial < 2_958_466:  # past 9999-12-31; not a number
        return None
    return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=serial)


def read_cache(root: ET.Element, part: str, cache_id: int | None) -> PivotCache:
    """A cache definition part's root element."""
    get = root.get
    source = None
    fields: list[CacheField] = []
    unparsed: list[Unparsed] = []
    slicer_id = None
    auto_refresh = False
    calculated: tuple[CalculatedItem, ...] = ()
    for child in root:
        name = local(child.tag)
        if name == "cacheSource":
            sheet = next((c for c in child if local(c.tag) == "worksheetSource"), None)
            source = PivotSource(
                choice(child.get("type"), _SOURCES, "worksheet"),
                _x(sheet.get("sheet")) if sheet is not None else None,
                sheet.get("ref") if sheet is not None else None,
                _x(sheet.get("name")) if sheet is not None else None,
            )
            unparsed += [
                Unparsed(f"cacheSource/{local(c.tag)}", c)
                for c in child
                if local(c.tag) != "worksheetSource"
            ]
        elif name == "cacheFields":
            for f in child:
                if local(f.tag) != "cacheField":
                    continue
                items: tuple[CacheValue, ...] = ()
                grouped = False
                group: FieldGroup | None = None
                shared: ET.Element | None = None
                for c in f:
                    if local(c.tag) == "sharedItems":
                        items = tuple(_value(i) for i in c)
                        shared = c
                    elif local(c.tag) == "fieldGroup":
                        grouped = True
                        group = _group(c, unparsed)
                    else:
                        unparsed.append(Unparsed(f"cacheField/{local(c.tag)}", c))
                fields.append(
                    CacheField(
                        _x(f.get("name", "")),
                        items,
                        unsigned(f.get("numFmtId"), 0),
                        _x(f.get("formula")),
                        grouped,
                        **_flags(shared),
                        group=group,
                        database_field=flag(f.get("databaseField"), True),
                    )
                )
        elif name == "calculatedItems":
            calculated = tuple(_calculated(child, fields, unparsed))
        elif name == "extLst":
            slicer_id = _slicer_id(child)
            auto_refresh = _auto_refresh(child)
        if name not in _CACHE_MODELED:
            unparsed.append(Unparsed(f"pivotCacheDefinition/{name}", child))
    return PivotCache(
        cache_id,
        source,
        tuple(fields),
        flag(get("refreshOnLoad"), False),
        flag(get("saveData"), True),
        integer(get("recordCount")),
        unsigned(get("createdVersion"), 0),
        unsigned(get("refreshedVersion"), 0),
        part,
        tuple(unparsed),
        slicer_id,
        _refreshed(get("refreshedDate")) or _date(get("refreshedDateIso")),
        auto_refresh,
        integer(get("missingItemsLimit")),
        calculated,
    )


def _signed(text: str | None, default: int) -> int:
    value = integer(text)
    return value if value is not None else default


_DATA_FIELD_EXT = "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}"  # x14:dataField, Excel's case


def _show_as(element: ET.Element) -> str:
    """A data field's way of showing its values.

    ``pivotShowAs`` in its x14 extension (the six forms Excel stores there), else
    ``showDataAs``.
    """
    for ext_list in (c for c in element if local(c.tag) == "extLst"):
        for ext in (e for e in ext_list if local(e.tag) == "ext"):
            if ext.get("uri") != _DATA_FIELD_EXT:
                continue
            for x14 in (x for x in ext if local(x.tag) == "dataField"):
                shown = x14.get("pivotShowAs")
                if shown:
                    return shown
    return element.get("showDataAs", "normal")


def _indexes(element: ET.Element) -> tuple[int, ...]:
    return tuple(_signed(c.get("x"), 0) for c in element if local(c.tag) == "field")


def _line(element: ET.Element) -> PivotLine:
    return PivotLine(
        choice(element.get("t"), _ITEM_TYPES, "data"),
        unsigned(element.get("r"), 0),
        tuple(unsigned(x.get("v"), 0) for x in element if local(x.tag) == "x"),
        unsigned(element.get("i"), 0),
    )


def _field(element: ET.Element, cache: CacheField | None, unparsed: list[Unparsed]) -> PivotField:
    if cache is None:
        shared: tuple[CacheValue, ...] = ()
    elif cache.group is not None and cache.group.items:  # grouped: its items are the groups
        shared = cache.group.items
    else:
        shared = cache.items
    items = []
    repeat = False
    sort_by = None
    for group in element:
        tag = local(group.tag)
        if tag == "extLst":
            repeat, modeled = _field_extensions(group)
            if not modeled:
                unparsed.append(Unparsed("pivotField/extLst", group))
            continue
        if tag == "autoSortScope":
            sort_by = _sort_scope(group)
            if sort_by is None:
                unparsed.append(Unparsed("pivotField/autoSortScope", group))
            continue
        if tag != "items":
            unparsed.append(Unparsed(f"pivotField/{tag}", group))
            continue
        for item in group:
            if local(item.tag) != "item":
                continue
            kind = choice(item.get("t"), _ITEM_TYPES, "data")
            index = integer(item.get("x"))
            value = (
                shared[index]
                if kind == "data" and index is not None and 0 <= index < len(shared)
                else None
            )
            items.append(
                PivotItem(
                    kind,
                    index,
                    value,
                    _x(item.get("n")),
                    flag(item.get("h"), False),
                    flag(item.get("sd"), True),
                    flag(item.get("m"), False),
                    flag(item.get("f"), False),
                )
            )
    named: list[SubtotalFunction] = [
        s for s in _SUBTOTALS if flag(element.get(f"{s}Subtotal"), False)
    ]
    # Excel writes a field's functions without defaultSubtotal="0": a named function replaces
    # the automatic subtotal unless the file says it holds
    default = flag(element.get("defaultSubtotal"), not named)
    subtotals: list[SubtotalFunction] = ["default"] if default else []
    subtotals += named
    axis = element.get("axis")
    return PivotField(
        cache.name if cache is not None else "",
        _x(element.get("name")),
        choice(axis, _AXES, "axisRow") if axis in _AXES else None,
        flag(element.get("dataField"), False),
        tuple(items),
        tuple(subtotals),
        flag(element.get("compact"), True),
        flag(element.get("outline"), True),
        flag(element.get("subtotalTop"), True),
        flag(element.get("showAll"), True),
        integer(element.get("numFmtId")),
        choice(element.get("sortType"), ("manual", "ascending", "descending"), "manual"),
        repeat,
        flag(element.get("insertBlankRow"), False),
        sort_by,
        flag(element.get("multipleItemSelectionAllowed"), False),
        flag(element.get("includeNewItemsInFilter"), False),
        flag(element.get("insertPageBreak"), False),
    )


_FIELD_EXTENSION = "{2946ED86-A175-432a-8AC1-64E0C546D7DE}"  # x14:pivotField, Excel's case
_DATA_FIELD_INDEX = 4294967294  # a reference's field: the values field (the data fields)


def _field_extensions(element: ET.Element) -> tuple[bool, bool]:
    """A pivot field's ``extLst`` read: its labels repeated, and whether that is all it holds.

    Excel 2010's ``x14:pivotField`` extension, ``fillDownLabels`` alone.
    """
    repeat = False
    modeled = len(element) > 0
    for ext in element:
        inner = list(ext)
        if (
            local(ext.tag) != "ext"
            or ext.get("uri") != _FIELD_EXTENSION
            or len(inner) != 1
            or local(inner[0].tag) != "pivotField"
            or list(inner[0])
            or set(inner[0].attrib) - {"fillDownLabels"}
        ):
            modeled = False
            continue
        repeat = flag(inner[0].get("fillDownLabels"), False)
    return repeat, modeled


def _sort_scope(element: ET.Element) -> PivotSortScope | None:
    """A field's ``autoSortScope`` in the one form Excel writes for it, or ``None``."""
    areas = list(element)
    if len(areas) != 1 or local(areas[0].tag) != "pivotArea":
        return None
    area = areas[0]
    plain = {"dataOnly": "0", "outline": "0", "fieldPosition": "0"}
    if any(plain.get(k) != v for k, v in area.attrib.items()):
        return None
    data = None
    line = []
    for references in area:
        if local(references.tag) != "references":
            return None
        for reference in references:
            xs = [x for x in reference if local(x.tag) == "x"]
            field = integer(reference.get("field"))
            if (
                local(reference.tag) != "reference"
                or len(xs) != 1
                or len(reference) != 1
                or set(reference.attrib) - {"field", "count", "selected"}
                or reference.get("selected", "0") != "0"
                or field is None
            ):
                return None
            index = integer(xs[0].get("v"))
            if index is None or index < 0 or set(xs[0].attrib) != {"v"}:
                return None
            if field == _DATA_FIELD_INDEX:
                data = index
            elif 0 <= field < _DATA_FIELD_INDEX:
                line.append((field, index))
            else:
                return None
    return PivotSortScope(data, tuple(line)) if data is not None else None


_FILTER_EXT = "{0605FD5F-26C8-4aeb-8148-2DB25E43C511}"  # x15:pivotFilter, Excel's case


def _filter(element: ET.Element, unparsed: list[Unparsed]) -> PivotFilter:
    auto_filter = None
    whole_day = False
    for c in element:
        if local(c.tag) == "autoFilter":
            auto_filter = read_autofilter(c)
            continue
        inner = [x for ext in c for x in ext]
        if (
            local(c.tag) == "extLst"
            and [e.get("uri") for e in c] == [_FILTER_EXT]
            and len(inner) == 1
            and local(inner[0].tag) == "pivotFilter"
        ):
            whole_day = flag(inner[0].get("useWholeDay"), False)
        else:
            unparsed.append(Unparsed(f"filter/{local(c.tag)}", c))
    return PivotFilter(
        unsigned(element.get("fld"), 0),
        element.get("type", "unknown"),
        unsigned(element.get("id"), 0),
        _signed(element.get("evalOrder"), 0),
        _x(element.get("name")),
        auto_filter,
        whole_day,
        integer(element.get("iMeasureFld")),
        _x(element.get("stringValue1")),
        _x(element.get("stringValue2")),
    )


_TABLE_MODELED = frozenset({
    "location", "pivotFields", "rowFields", "colFields", "pageFields", "dataFields", "rowItems",
    "colItems", "pivotTableStyleInfo", "filters", "formats",
})  # fmt: skip


_TABLE_EXT = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}"  # x14:pivotTableDefinition, Excel's case


def _extended(ext_list: ET.Element) -> dict[str, str]:
    """The attributes of a table's ``x14:pivotTableDefinition``."""
    return {k: v for ext in ext_list if ext.get("uri") == _TABLE_EXT
            for x in ext if local(x.tag) == "pivotTableDefinition"
            for k, v in x.attrib.items()}  # fmt: skip


def read_pivot_table(
    root: ET.Element,
    part: str,
    cache: PivotCache,
    dxfs: Sequence[DifferentialFormat] = (),
) -> PivotTable:
    """A pivot table part's root element, read with the cache it names.

    ``dxfs``: the workbook's differential formats, which its formats' ``dxfId`` index.
    """
    get = root.get
    location = PivotLocation("", 0, 0, 0)
    fields: list[PivotField] = []
    rows: tuple[int, ...] = ()
    columns: tuple[int, ...] = ()
    pages: list[PageField] = []
    data: list[DataField] = []
    row_items: tuple[PivotLine, ...] = ()
    column_items: tuple[PivotLine, ...] = ()
    style = None
    more: dict[str, str] = {}
    filters: tuple[PivotFilter, ...] = ()
    formats: list[PivotFormat] = []
    unparsed: list[Unparsed] = []
    for child in root:
        name = local(child.tag)
        if name == "location":
            location = PivotLocation(
                child.get("ref", ""),
                unsigned(child.get("firstHeaderRow"), 0),
                unsigned(child.get("firstDataRow"), 0),
                unsigned(child.get("firstDataCol"), 0),
                unsigned(child.get("rowPageCount"), 0),
                unsigned(child.get("colPageCount"), 0),
            )
        elif name == "pivotFields":
            found = [f for f in child if local(f.tag) == "pivotField"]
            fields = [
                _field(f, cache.fields[k] if k < len(cache.fields) else None, unparsed)
                for k, f in enumerate(found)
            ]
        elif name == "rowFields":
            rows = _indexes(child)
        elif name == "colFields":
            columns = _indexes(child)
        elif name == "pageFields":
            pages = [
                PageField(
                    unsigned(p.get("fld"), 0),
                    integer(p.get("item")),
                    _x(p.get("name")),
                    p.get("cap"),
                )
                for p in child
                if local(p.tag) == "pageField"
            ]
        elif name == "dataFields":
            data = [
                DataField(
                    _x(d.get("name", "")),
                    unsigned(d.get("fld"), 0),
                    choice(d.get("subtotal"), _DATA_FUNCTIONS, "sum"),
                    _show_as(d),
                    _signed(d.get("baseField"), -1),
                    unsigned(d.get("baseItem"), 1048832),
                    integer(d.get("numFmtId")),
                )
                for d in child
                if local(d.tag) == "dataField"
            ]
        if name in ("pageFields", "dataFields"):
            unparsed += [
                Unparsed(f"{local(f.tag)}/{local(c.tag)}", c)
                for f in child
                if local(f.tag) in ("pageField", "dataField")
                for c in f
            ]
        if name == "rowItems":
            row_items = tuple(_line(i) for i in child if local(i.tag) == "i")
        elif name == "colItems":
            column_items = tuple(_line(i) for i in child if local(i.tag) == "i")
        elif name == "filters":
            filters = tuple(_filter(f, unparsed) for f in child if local(f.tag) == "filter")
        elif name == "pivotTableStyleInfo":
            style = PivotStyleInfo(
                child.get("name"),
                flag(child.get("showRowHeaders"), False),
                flag(child.get("showColHeaders"), False),
                flag(child.get("showRowStripes"), False),
                flag(child.get("showColStripes"), False),
                flag(child.get("showLastColumn"), False),
            )
        elif name == "extLst":
            more = _extended(child)
        elif name == "formats":
            from xlio._pivot_formats import read_record

            for record in child:
                try:
                    formats.append(read_record(record, dxfs))
                except ValueError:  # a shape not modeled: kept whole
                    unparsed.append(Unparsed(f"formats/{local(record.tag)}", record))
        if name not in _TABLE_MODELED:
            unparsed.append(Unparsed(f"pivotTableDefinition/{name}", child))
    options: dict[str, Any] = {k: flag(get(name), absent) for k, (name, absent) in OPTIONS.items()}
    custom_lists = options.pop("custom_list_sort")
    indent = unsigned(get("indent"), 1)
    return PivotTable(
        _x(get("name", "")),
        cache,
        location,
        tuple(fields),
        rows,
        columns,
        tuple(pages),
        tuple(data),
        row_items,
        column_items,
        _x(get("dataCaption", "Values")),
        _x(get("grandTotalCaption")),
        _x(get("rowHeaderCaption")),
        flag(get("rowGrandTotals"), True),
        flag(get("colGrandTotals"), True),
        flag(get("compact"), True),
        flag(get("outline"), False),
        flag(get("dataOnRows"), False),
        style,
        part,
        tuple(unparsed),
        filters,
        cache._calculated,
        custom_lists,
        flag(get("multipleFieldFilters"), True),
        _x(get("missingCaption")),
        flag(get("showMissing"), True),
        _x(get("errorCaption") or "") if flag(get("showError"), False) else None,
        flag(get("mergeItem"), False),
        not flag(more.get("hideValuesRow"), False),
        _compact_data=flag(get("compactData"), True),
        _outline_data=flag(get("outlineData"), False),
        _data_position=integer(get("dataPosition")),
        pages_per_line=unsigned(get("pageWrap"), 0) or 0,
        compact_indent=0 if indent == _NO_INDENT else (1 if indent is None else indent) + 1,
        alt_title=more.get("altText"),
        alt_text=more.get("altTextSummary"),
        column_header_caption=_x(get("colHeaderCaption")),
        formats=tuple(formats),
        **options,
    )
