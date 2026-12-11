# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added
- `Sheet.pivot_tables`: a sheet's pivot tables read from their parts, each with the cache it reads
  from (`PivotTable`, `PivotCache` and their parts: `PivotLocation`, `PivotField`, `PivotItem`,
  `PivotLine`, `DataField`, `PageField`, `PivotStyleInfo`, `PivotSource`, `CacheField`, with the
  types `CacheValue` and `SubtotalFunction`): the location, fields and their items with the cached
  values they show, the rows and columns of the body as stored, the data fields, the style, and
  the cache's source, fields, shared items with their flags and bounds, and `refreshOnLoad`; an
  item's missing flag and a field's `sort_type`; and `PivotCache.records()`, the cache's records
  streamed under `ReadLimits.max_cells`. The elements of a field not modeled (a pivot field's
  `autoSortScope`, a data field's `extLst`, a cache field's `mpMap`) are listed in `unparsed`. A
  cache field's grouping is read (`CacheField.group`, `FieldGroup`, `GroupRange`, `GroupBy`: its
  parent and base fields, ranges by number or date period, groups by hand, the groups' items), as
  is `CacheField.database_field`, false for the fields grouping adds. A field's subtotal functions written without
  `defaultSubtotal="0"`, as Excel writes them, replace the automatic subtotal
  (`PivotField.subtotals`); a field's repeated labels (`PivotField.repeat_labels`, the `x14`
  extension's `fillDownLabels`), blank line after each item (`blank_line`, `insertBlankRow`) and
  sort by a data field's values (`sort_by`, `PivotSortScope`: the data field and the other
  axis's line, `autoSortScope`); `PivotField`'s attributes after `name` take defaults, and
  `compact`, `outline` and `show_all` are `bool | None` (the reader always fills them; `None`
  is a build's "not given"); `DataField.show_data_as` reads the six forms Excel stores in the data
  field's x14 extension (`percentOfParentRow`, `percentOfParentCol`, `percentOfParent`,
  `percentOfRunningTotal`, `rankAscending`, `rankDescending`).
- Slicers and timelines read: `Workbook.slicer_caches` and `Workbook.timeline_caches`
  (`SlicerCache` with its `SlicerItem`s, `TimelineCache`: the pivot tables each filters, the items
  or dates chosen; a data model's slicer cache is listed, `olap` true, its selection in
  `unparsed`), `Sheet.slicers` and `Sheet.timelines` (`Slicer`, its `row_height` in points, and
  `Timeline`), and `PivotCache.pivot_cache_id`, the number those caches name a pivot cache by.
- `PivotTable.filters` (`PivotFilter`): a pivot table's filters by label, value, date or Top 10, a
  timeline's among them, with the data field a value filter compares (`data_field`) and the values
  a label or value filter compares with (`value1`, `value2`); `PivotTable.calculated_items` (`CalculatedItem`, in the solve order) and
  `PivotItem.calculated`; `PivotTable.custom_list_sort` and `multiple_field_filters`; and
  `PivotCache.refreshed`, when the cache was last refreshed.
- `xlio.edit.Workbook.set_pivot_table(table, definition, refreshes, *, cell=None)`: an existing pivot table
  changed to the definition given, the reader's `PivotTable` with what changes replaced, as Excel
  changes one (capture `pivot_changes`, over the records its cache holds): its form, totals,
  captions, texts, merged labels and style; a field's subtotals, form, labels, sort, caption and
  items; the data fields, their function, name (`""` for Excel's), number format and Show Values
  As; its filters by label, value, date and Top 10, as Excel's object model writes them; its
  source (a table that shares its cache then gets one of its own); its name, and with `cell` its
  place, on another sheet too (capture `pivot_moved`); its fields moved between the rows, the
  columns and the page fields, taken off and put back, with the table's own formats following them
  as Excel rewrites them (capture `pivot_field_moves`). A definition that contradicts itself is
  refused, naming where, before anything is written. Dates, numbers and items by hand are grouped
  and ungrouped in every table on the cache (capture `pivot_regroup`). `add_pivot_table(filters=,
  multiple_field_filters=)` takes the same `PivotFilter`s, whose `None`s are derived: the type and
  the values alone give the comparison Excel writes. A date filter has whole days (`whole_day`)
  only where asked, as from Excel's menus.
- `PivotField.include_new_items` ("Include new items in manual filter"), `PivotTable.show_values_row`
  ("Show the Values row"), `PivotCache.auto_refresh` ("Auto Refresh") and
  `PivotCache.missing_items_limit` ("Number of items to retain per field"): read, and
  written by `set_pivot_table`. `add_pivot_table(show_values_row=False, auto_refresh=None)`
  takes two of them as Excel's dialog leaves them; `auto_refresh` belongs to the cache: `None` is on
  for a new one and its own setting for a shared one, where another value is refused.
- `add_pivot_table(share_cache_with=(sheet, table))`: a new pivot table on the cache of one over the
  same source, as Excel puts it there (capture `pivot_join`); a computation over other values than
  the cache's records, or one that contradicts the cache, is refused.
- `xlio.edit.Workbook.stale_pivot_caches()`: the pivot caches whose source does not hold what their
  records say, each with its tables, whether a refresh would read another number of records, or why
  it cannot be compared (`xlio.edit.StaleSource`); `StaleSource.cells()` gives the cells that differ,
  read as the caller goes.
- The options of Excel's PivotTable Options dialog, read (`PivotTable`), changed by
  `set_pivot_table` and taken by `add_pivot_table`: `autofit_columns`, `preserve_formatting`,
  `show_field_headers`, `show_expand_buttons`, `show_tooltips`, `classic_layout`,
  `enable_show_details`, `sort_field_list`, `pages_per_line`, `pages_over_then_down`,
  `compact_indent`, `print_expand_buttons`, `print_titles` (the sheet's print titles with it),
  `repeat_labels_on_pages`, `alt_title` and `alt_text`, with `PivotField.page_break` (capture
  `pivot_table_options`). `set_pivot_table` writes the cache's `refresh_on_load`, `save_data` and
  `missing_items_limit` too, and `add_pivot_table` takes them, `custom_list_sort`, and a
  `PivotStyleInfo` as its `style`.
- `xlio.edit.Sheet.set_slicer` and `set_timeline`: a slicer or a timeline changed to the one given,
  its name, caption, style, place and what its tab sets; and
  `xlio.edit.Workbook.set_slicer_cache(definition, refreshes)`: what the Slicer Settings dialog sets
  (capture `pivot_slicer_settings`). Read with them: `Slicer.show_header`; `Timeline.show_header`,
  `show_selection_label`, `show_time_level` and `show_scrollbar`; `SlicerCache.custom_list_sort` and
  `hide_items_with_no_data`.
- A pivot table of more than 5,000,000 value cells, the empty ones counted, is refused before anything
  is written: Excel writes each with its format, and so would xlio, at half a kilobyte of memory.
- A merge over cells of a shared formula is taken where no cell is left without its text: it keeps
  the group's first cell, or empties the whole group. Otherwise the message names the cell whose
  own formula is to be written first.
- The conditional formats of a pivot table's fields (Excel's "Apply Rule To" choices; captures
  `pivot_conditions` and `pivot_conditions_more`): such a table is refreshed, changed, grouped and
  moved, its rules kept and applied where their cells are now. Rules naming a field or a value that
  leaves go with it, and a table that moves to another sheet takes its rules there. The sheet's other
  rules no longer cover the cells of a refreshed table's values, as in Excel. A rule added first to a
  sheet moves its pivot tables' rules down in their parts too.
- Pivot tables with page fields alone, and empty ones wherever they are, are refreshed and changed
  (capture `pivot_bare`), and rows and columns come back to a table whose definition held no lines.
- Slicers and timelines on grouped fields (capture `pivot_grouped_slicers`): pivot tables with a slicer
  on months, quarters, years, steps of numbers or groups by hand, or a timeline on dates grouped
  too, are refreshed and changed (both platforms); such a slicer is added by `add_slicer` and chosen
  in by `set_slicer_items`, its items the groups' names; and a field that has a slicer or a
  timeline is grouped and ungrouped by `set_pivot_table`: the slicers of the fields that go leave
  with them, one on numbers grouped in place chooses every group. A slicer cache's name ends
  without the `_` of a last character no name takes (`Slicer_Months__Date`), as Excel names it.
- `add_pivot_table` takes a source of whole columns (`Data!A:D`, or a name of them) and a range that
  ends below its data: its records go down to the last used cell of its columns, and a blank one
  more, as Excel keeps them (capture `pivot_open_ranges`, both platforms).
- An edit of a pivot cache's source that leaves it different from the records takes Excel's mark for a
  source unchanged (`dataSourceClean`) off the cache, and a refresh puts it back, as Excel does.
- `xlio.edit.Workbook.pivot_formats_dropped(table, definition)`: the table's own formats that a
  change by `set_pivot_table` drops for good, each as the names of its fields; nothing is written.
- Collapsed items among a pivot table's column fields: one column, or one per data field, labeled
  as a shown item, and the table's own formats beside them, the values field on the columns too
  (capture `pivot_collapsed_columns`, both platforms). A refresh lists anew the items of a field off
  the table that a value is shown relative to an item of (capture `pivot_off_base`).
- Pivot tables whose row fields are in different forms, compact, outline and tabular, each laid out by
  its own, and the classic layout with two or more values alone (capture `pivot_mixed_forms`, both
  platforms), the table's own formats, blank lines, subtotals by function and the values on the rows
  beside them too (capture `pivot_forms_more`). A field in outline form that repeats its labels
  repeats them on the lines inside its items.
- `set_pivot_table` writes the pivot cache's `refresh_on_load`, `save_data` (without its records when
  off) and `missing_items_limit`. A refresh follows the options of a table's dialog that change the
  sheet (capture `pivot_table_options`, both platforms): field headers hidden, its print titles
  set, formats not preserved dropped, the source's data not saved.
- `PivotTable.empty_text`, `show_empty`, `error_text` and `merge_labels`: what empty cells and
  error values show, and item labels merged, as `add_pivot_table` takes them.
  The text, or 0, goes on the lines that hold values alone, not on an item's own line whose totals
  stand elsewhere or on a blank one (capture `pivot_empty_cells`, both platforms).
- `xlio.edit.Workbook.set_slicer_items(cache, items, refreshes)` and
  `set_timeline_selection(cache, selection, refreshes)`: a slicer's items or a timeline's dates
  chosen, with every pivot table it filters, as Excel writes a choice made in the view.
- `xlio.edit.Sheet.add_slicer`, `add_timeline`, `remove_slicer` and `remove_timeline`, and
  `xlio.edit.Workbook.set_slicer_tables` and `set_timeline_tables`: slicers and timelines put on a
  sheet, taken away, and connected to other pivot tables, with every part, name and shape Excel
  gives them (capture `pivot_slicer_edits`, Excel for Windows) and the tables that change.
- A pivot table without a style gets the borders Excel draws in its cells, at each refresh and when
  built (capture `pivot_no_style`, both platforms: gray on an area's outline, white inside,
  whatever borders the cells had); a table in the classic layout (`gridDropZones`) without column
  or row fields keeps Excel's extra header row or column and its `Total`; a refresh stamps the
  table and its cache as of today's Excel (`updatedVersion`, `refreshedVersion` 8). A table with
  one of Excel 2003's table AutoFormats instead of a style is refused. A field's caption heads its
  column and its page cell in every form, where its source's name was written; formats of the
  values' captions follow the classic layout's extra row; a built-in number format in a table's own
  format is written by its number.
- A pivot table's labels of times of day and dates with a time keep their number and take Excel's
  formats for them (19 and 22, where 14 was written and a date before March 1900 was one day less);
  the alignment of the workbook's Normal style stays in a pivot table's cells; borders of a table's
  own format end between a line's labels and its values; a format of the values field's label alone
  marks no cell of a table with one data field (captures `pivot_old_formats`, `pivot_old_headers`).
- `xlio.edit.Sheet.remove_pivot_table(name)`: a pivot table taken away as Excel's Clear All over its
  whole range does it: its part, its cells with their formats, notes, links, rules and merges, the
  page fields above it, and its cache and connections unless another pivot table, slicer or
  timeline reads the cache (capture `pivot_remove`, both platforms). Slicers connected to it stay,
  without it; a pivot table with a PivotChart is refused.
- `xlio.edit.Workbook.set_calculated_fields(calculated_fields, refreshes, *, added_values=None)` and
  `set_calculated_items(refreshes)`: the calculated fields or items of a pivot cache replaced, with
  every pivot table on it, as Excel's dialogs write them (capture `pivot_calc_edits`, Excel for
  Windows); and `add_pivot_table` writes the calculated items its refresh gives.
- `xlio.cache_field_names(headers)`: the names a pivot cache gives a source's fields, a repeated
  header numbered as Excel numbers it (`Units`, `Units2`), for `PivotRefresh.source` and
  `xlrecalc.pivot.compute`'s inputs.
- `xlio.edit.Sheet.set_selection(areas, *, active_cell=None)`: the sheet's saved selection, on the
  first view's active pane, as Excel saves one. `Table.insert_row` (`insertRow`).
- `xlio.edit.Sheet.freeze(rows, columns)` and `unfreeze()`: frozen panes in the sheet's first view,
  as View > Freeze Panes writes them from the sheet scrolled to A1 (a pane or split the view holds
  is replaced).
- `xlio.edit.Sheet.add_reply(row, column, text, *, author, when=None)`: a reply to a cell's threaded
  comment, stored or added in the same edit, as Excel's Reply writes one (after the thread's last
  reply, with a `Reply:` line in the placeholder note).
- `outline_level` and `collapsed` on `xlio.edit.ColumnChange` and `RowChange`: grouped and
  collapsed lines as Data > Group and Hide Detail write them, the sheet's `outlineLevelRow` and
  `outlineLevelCol` kept at the deepest level. A new `<col>` takes the default width the same
  edit gives the sheet.
- `xlio.edit.Sheet.set_page_setup(PageSetupChange)`: paper, orientation, scale and fitting, the
  first page number, page order, black and white, draft, notes and errors in print, margins, print
  options, headers and footers, written as Excel writes them; what Excel takes from the machine's
  printer (a paper size, resolutions, a printer settings part) is not written.
- `xlio.edit.Sheet.set_autofilter(AutoFilter | None)` and `set_sort_state(SortState | None)`: a
  sheet's AutoFilter with its criteria, and the sort state of a range (the `xlrd2` namespace
  declared on it), written as Excel writes them, with the hidden `_xlnm._FilterDatabase` name Excel keeps for a sheet's filter, even once it
  is removed; which rows a filter hides is the caller's.
- `xlio.edit.Sheet.set_table_sort_state(table, state)`: a table's own sort state (`None`
  removes it), in the table's part after its `autoFilter`, as Excel writes it when a person sorts
  a table; the rows are the caller's to move.
- `style` on `xlio.edit.ColumnChange` and `RowChange` (a line's cell format set outright),
  `xlio.edit.Sheet.reset_columns` and `reset_rows` (lines back to the sheet's defaults, as Excel
  leaves lines cut away), and `set_outline_properties(summary_below=, summary_right=)`.
- `Workbook.external_books`: the workbook each external link reads (its `externalBook`
  relationship's target, as stored), in the order formulas number links (`[1]` first); `None` for a
  link to no workbook.
- `xlio.edit.Styles.add_differential(dxf)`: a differential format added to the workbook's list, its
  index returned, for a colour filter (`ColorFilter(dxf_id=...)`); each is its own, as Excel gives
  each colour filter one (a solid fill of the colour over white, for a font colour too).
- `xlio.edit.Sheet.refresh_pivot(name, refresh)` with `xlio.edit.PivotRefresh`: a pivot table of the
  core subset (one source range of the workbook (a range of another workbook is refused), by
  reference or by a table's or a defined name's, row and
  column fields, two or more data fields beside them, sum, count, average, max
  and min, fields sorted by their items, compact
  layout flagged `outline` or not, or tabular form, automatic subtotals on, off or at the bottom,
  grand totals on or off, page fields showing every item or one, items hidden, dates and numbers
  grouped by ranges or by hand (`PivotRefresh.groups`, a group by hand's `discrete` and `items`
  written as `discretePr` and `groupItems`; capture `pivot_group`; a refresh in which a date
  grouped by hand leaves a field of dates alone is refused, as Excel then removes the whole
  grouping), items keeping a caption they had (a renamed item or group), calculated fields
  (a cache field with a `formula`, `databaseField="0"`) kept as they were, their cells'
  values the refresh's (`tests/files/pivot_calc`, Excel's refreshes); a table with
  conditional formats of its own is refused) refreshed
  from a computed result as Excel writes a refresh (its row and column lines given as the reader's
  `PivotLine`s, typed as the file types them, members as the file writes them or whole): the cache definition with its shared items and
  flags, the records, the table's items, lines and location, and its cells with Excel's formats;
  returns the table's new range. A table's own formats (`<formats>`: parts of the table a person
  formatted) are kept and laid on the cells they cover after the refresh, as Excel lays them
  (labels, values, grand lines, the origin, buttons, offsets; fills, fonts and number formats);
  an item's values are its whole block of lines, or with `outline` on its first one, its totals
  with `collapsedLevelsAreSubtotals` alone (capture `pivot_function_formats`);
  shapes whose cells are not captured are refused by name (outline form with the values field
  elsewhere than on the rows, ...); beside a collapsed item, whose line in tabular form is a data line labeled as an item, its
  label covers that line across the label columns (capture `pivot_collapsed_formats`). Where the
  cache drops items no longer in the source (`missingItemsLimit="0"`), the records' items are
  renumbered to their new places and a record naming only items gone is removed, the list too
  when none is left (capture `pivot_missing_formats`); the same renumbering follows items that
  move, in a sorted field (capture `pivot_more_formats`). A border's inner lines (`<vertical>`,
  `<horizontal>`) are drawn between the record's cells, and a format on the values field's button
  covers the cell where it sits. Beside two or more data fields among the column fields, formats
  are laid with the values field a column level whose member is each line's data field: an outer
  column item's values are its block's item lines (not its totals, unlike the rows), subtotal
  flags select its subtotal lines with the values field a filter, `collapsedLevelsAreSubtotals`
  the lines holding the matching items' totals at the deepest level referenced; column labels by
  the deepest referenced level, a subtotal's and the grand columns' down the header rows;
  references to the values field filter a grand line, a grand column's row references pick its
  rows; offsets apply to each contiguous piece, column `IV` its last column and row 256 its last row; page references beside the
  values field are conditions; a references pair on both axes labels the axis of its selected
  ones; and a refresh places each record of an axis that names a field at that field's index
  among the axis's fields (`fieldPosition`) and sorts a record's references by field, the values
  field's first (`tests/files/pivot_formats_columns`, Excel's refreshes; capture
  `pivot_formats_columns`, `collapsedLevelsAreSubtotals` left out). Formats beside the values
  field between two column fields, or beside collapsed column items and the values field, are
  refused. With two or more column fields a format of column labels selects the
  deepest referenced field's labels in its header row, a subtotal's or the grand column's label
  down to the last header row, a column field's button a cell of its own in compact form too, and
  an area of labels without references nothing (capture `pivot_col_formats`). Tabular form is taken from the fields on the table's
  axes, as Excel takes it; with the table's own `compact` flag on, each axis's first header shows
  its caption (`Row Labels`, `Column Labels`). A refresh whose lines go deeper than the table's
  fields or past their items is refused (before, it could fail with an `IndexError`). Outline
  form lays each field that is not compact's next field in a column of its own, under the field's
  name, each item on a line of its own as in compact form; a table without data fields shows its
  labels and no value cells, with column fields alone only its header rows (capture
  `pivot_outline`).
  Tabular form takes dates and numbers on its rows, with their field's number format (a date
  without one as `m/d/yyyy`), the grand total's label with the outer field's; a subtotal label of a
  date or number takes its text from the new
  `PivotRefresh.item_texts` (the caller's, as the field's number format shows each item; refused
  naming the field without it), in compact layout too. Excel for Windows keeps
  the cache's `autoRefresh` extension on refresh unless the cache groups fields.
  A pivot format's differential fill of no pattern clears the cell's fill, and a solid one giving
  both colors is laid with them swapped, as Excel lays them. Pivot formats are laid on tables with page fields too,
  `type="all"` covering the page fields' cells; a format on a page field itself is refused.
  A refresh whose source renamed a header or gained a column (`PivotRefresh.source` naming
  other fields) rebuilds the cache's fields as Excel does (capture `pivot_source_change`): matched
  by name whatever the case, a field no column names leaving the table with its axis, data field
  and formats, a new column a field on no axis, every index renumbered. A table's formats add
  their fonts, fills and borders to the workbook in the records' order, as Excel adds them.
  A pivot format's borders are drawn on the outline of the cells it covers, and its alignment's
  attributes replace the pivot's (the indent kept unless given), those left at their defaults
  dropped, as Excel lays them (captures `pivot_formats`, `pivot_formats_rest`). A format on the
  button of a field on no axis covers nothing; one naming an item of a field on no axis is removed
  by the refresh (capture `pivot_formats_rest`).
  A table without row fields is refreshed as Excel lays it out: with one data field its name
  beside the values, with two or more no row-label column, the values from the table's first
  column (capture `pivot_axis_formats`); a field on no axis keeps no items after a refresh.
  Formats on tables without row fields or without column fields are laid as Excel lays them: with
  no column fields the values' column is the grand column and the area right of the buttons
  starts at its header; the origin is the cells above the row fields' buttons, none when they
  are in the table's top row. A format on the grand row and the grand column together selects
  their shared value, and one on the grand row with references to column fields the grand row's
  values under the matching column lines, labels in neither (capture `pivot_grand_formats`). The
  values field alone on the rows shows a line per data field, its name plain, under a `Values`
  header, without grand lines. With a text for empty cells (`missingCaption`) or empty cells not
  shown (`showMissing="0"`) the empty value cells are written as 0; with a text for error values
  (`showError`) error cells hold that text, or nothing without one; a field's repeated item labels
  (`fillDownLabels`) are written on each of its lines in tabular form (capture
  `pivot_layout_options`), and in outline form with the values field on the rows; merged item labels (`mergeItem`; beside two data fields, page fields
  and pivot formats too: capture `pivot_merge_more`) are merged down
  their group or across their empty neighbors and centered, the buttons and the label areas'
  empty cells too, the table's earlier merged ranges undone; a row field's blank line after each
  of its items (`insertBlankRow`) is laid out by xlio after the group's last line, in each data
  field's block where the values field before it is on the rows, the refresh's lines given without
  them. The classic layout (`gridDropZones`) changes no cell; a compact
  indent other than 0 indents each level by that many characters and one more, and a refresh
  drops the default `indent="1"` as Excel does (capture `pivot_classic`).
  A table with its values field on the rows (after its row fields) shows each line once per data
  field as Excel lays it out (in compact form each item on a line of its own, a parent's
  subtotals after its group), its formats too, wherever the values field is among the rows: an
  item's values are its block of lines, not its totals (with `outline` on, each block's first
  line), subtotal flags select the deepest field's subtotal lines, a grand row is a line per data
  field of which only a reference to the values field picks, and the values field's own labels
  cover its blocks (`tests/files/pivot_formats_rows`, Excel's refreshes; capture
  `pivot_formats_rows`). Formats beside collapsed
  items in tabular form, and `collapsedLevelsAreSubtotals` on the last field but one with the
  values field outside it and not named, are refused there. A table without row or column fields shows its
  data fields' names over their totals; one with no data fields either keeps the location the
  dialog gave it and its placeholder drawn as borders, as Excel saves an empty table (page fields
  alone, or an empty table elsewhere, are refused).
  Pivot formats on the page area are laid as Excel lays them (a page field's button, its item
  cell, page references as conditions); a chosen page item that leaves the data moves to the next
  item with data, wrapping to the first, never to (All). A page field with several items chosen
  shows `(Multiple Items)`, or the one item shown that has data. Page fields laid across
  columns (`pageWrap`, `pageOverThenDown`) are placed as Excel places them (capture
  `pivot_page_columns`), formats of the table's own beside them refused.
  Data fields shown as another value (every Show Values As form) are refreshed, their cells with
  the data field's own number format, as Excel writes them; a field sorted by a data field's
  values keeps its items and its sort scope, its lines in the refresh's order; a field's one
  subtotal function at the top of its groups takes the automatic subtotal's place, and a function
  on a line of its own (two or more, below the groups, the innermost field's after every group) is
  written as Excel names it (`<i t="countA">`, "East Count", "2023 Max"; `PivotRefresh.item_texts`
  for a column field's dates and numbers too). Pivot formats follow the subtotals by function on
  the rows, each flag (`sumSubtotal`, ...) its function's lines; those beside subtotals by function
  on the columns, or with the values on the rows, are refused. Data fields summarized by
  product, a count of numbers, standard deviations or variances are refreshed; a sort by values
  whose data field is shown relative to a previous or next item is dropped as Excel drops it
  (`sortType` and the sort scope removed, `rankBy="0"`). The values field is laid out anywhere
  among the row or the column fields, compact or in tabular form, beside page fields and any
  number of fields on the other axis, as Excel lays it out: as a field whose items are the data
  fields (captures `pivot_values_first`, `pivot_values_rows`). The lines under each item of the
  fields before it come once per data field, in a block each; on the rows its own form is the
  table's `outlineData` and `compactData` (capture `pivot_values_form`): with the first on, as
  Excel's menus write it, each data field's
  name is on a line of its own (in compact form in the one column, indented), and without it
  beside its block's first line, the fields after it in a column of their own; in outline and
  tabular form it has its own column under a Values button. A subtotal of a field before it is shown once per data field ("East Sum of Amount"),
  of a field after it within each block ("East Total"); the grand total once per data field.
  A subtotal by function there is a line of its own per data field ("East Count of Amount", by the
  source field's name), inside the values field's blocks "East Count"; a collapsed item before the
  values field has a line per data field under its own (capture `pivot_more_layouts`).
  In tabular form a subtotal function is a line of its own below its group, named even when
  alone ("East Sum"), the innermost field's in its own column ("A Sum"); two or more data fields
  after one column field show a Values button beside the column field's (capture
  `pivot_tabular_functions`).
  A pivot part whose elements carry a namespace prefix (`<x:pivotCacheDefinition>`, as other
  programs write it) is refreshed and written as Excel writes the part, without one; it was
  refused before. A table that would grow over a value is left as Excel leaves it,
  `#SPILL!` in its top-left cell.
- `thick_top` and `thick_bottom` on `xlio.edit.RowChange` (`thickTop`, `thickBot`) and on
  `xlio.edit.SheetFormat` (`thickTop`, `thickBottom`), `False` removing them: the marks Excel
  writes on rows and sheets whose whole lines take a style with thick borders (Heading 1); which
  rows to mark is the caller's.
- `xlio.ALL_ITEMS` (1048832): a pivot line's member standing for every item of its field, as the
  file writes it (the outer members of the innermost field's subtotal-by-function lines).
- `xlio.edit.Workbook.refresh_pivots(refreshes)`: pivot tables refreshed by sheet and name, those
  sharing a cache together as Excel refreshes them (every table on a touched cache required, the
  cache and its records written once); `refresh_pivot` refuses a table whose cache another
  table shares.
- `xlio.edit.Sheet.add_pivot_table(source, refresh, *, row, column, rows=(), columns=(), pages=(),
  values, fields={}, form="compact", values_axis="columns", values_position=None,
  row_grand_totals=True, column_grand_totals=True, empty_text=None, error_text=None,
  merge_labels=False, style="PivotStyleLight16", name=None)`: a pivot table of any shape
  `refresh_pivot` refreshes made from a range of the workbook: page fields (above the table,
  which moves down where the rows above cannot hold them; one item chosen, or several), data
  fields by any of the eleven functions or given as `xlio.DataField`s (shown as another value,
  their names and number formats), the values field on the rows or columns at any place,
  compact, outline or tabular form, fields grouped (`refresh.groups`: a source field's own
  ranges, or the fields grouping adds), grand totals off, texts for empty cells and errors, merged
  labels, a style, and each field's settings given as the reader's `xlio.PivotField` (caption,
  subtotals, their place, items without data, number format, order, sort by values, repeated
  labels, blank lines), what a build derives (axis, data field, items, and where `None`, the
  form's and Excel's own settings) checked against what is given, calculated fields by their
  formulas (`calculated_fields`), empty cells shown without the text (`show_empty=False`), a page
  field's multiple selection (`PivotField.multiple_items`, read as `multipleItemSelectionAllowed`);
  each setting as Excel for Windows builds it by the object model and both platforms refresh it
  (capture `pivot_build_options`, 33 tables); in outline form without column fields the row
  headers and labels are laid as in tabular form, as Excel lays them; made as Excel's
  Insert > PivotTable dialog makes one (its own cache, `createdVersion` 8, `PivotStyleLight16`,
  data fields with their field's number format, named as Excel names fields added in turn
  (`Sum of Amount`, `Count of Amount2`), fitting columns on update
  unless a value lies below the table in its columns), its cache, items, lines and cells written
  from the computed result as a refresh writes them; `name=None` takes the first `PivotTableN` the
  workbook does not hold. A table over a value, a table, another pivot table or merged cells is
  refused; the columns' widths are the caller's.
  Its source is a range, or the name of a table or of a workbook-wide defined name that is one
  range (`add_pivot_table("Sales", ...)`), those made in the same edit too: the cache then names
  it, as Excel does, and follows it as it grows (capture `pivot_source`).
- `xlio.edit.Sheet.copy_table(source_sheet, table, *, name, row, column)`,
  `copy_comments(source_sheet, area, *, rows, columns, column_width, row_height)` (the sizes in points,
  to place the copied notes' boxes) and `copy_drawings(source_sheet, area, *,
  rows, columns)`: a stored table, the notes and threaded comments on a range's cells, and the
  pictures and shapes anchored in it, copied as Excel pastes them (new ids, the table's formulas
  naming the copy, its differential formats copied, images shared); the cells are the caller's.
- Sheet and workbook protection: `Sheet.protection` and `Workbook.protection` read
  `sheetProtection` and `workbookProtection` (`SheetProtection`, `WorkbookProtection`, with the
  password's `PasswordHash`, whose `verify` checks a password against Excel's iterated SHA-512 hash
  or the legacy 16-bit one); `xlio.password_hash` makes the hash Excel stores; and
  `xlio.edit.Sheet.set_protection` and `xlio.edit.Workbook.set_protection` write them as Excel does.

### Changed
- `xlio.edit.PictureBox` is `xlio.edit.DrawingBox`: the same class under a name that fits the
  other shapes it places. Code naming the class changes the name.
- `xlio.Font`'s flags (`bold`, `italic`, `strike`, `outline`, `shadow`, `condense`, `extend`) are
  `bool | None`, `None` by default: `True` where the file sets the flag (`<b/>`), `False` where it
  turns it off (`<b val="0"/>`), `None` where it does not say. Before, `False` stood for both.
  Code reading `if font.bold:` sees no change; code comparing a flag with `False`, or comparing
  two fonts, now tells a font that turns bold off from one that says nothing (in a cell's font the
  two draw alike; in a differential format `False` turns the flag off over the cell's own). A
  differential format's font is written as given: `<b val="0"/>` for `False`, and an underline of
  `none` as `<u val="none"/>` (it was dropped); `xlio.edit.Change(bold=False)` in a conditional
  format writes `<b val="0"/>`, turning bold off where it wrote nothing before.
- `Workbook.unparsed` no longer lists the workbook's `pivotCaches` and `workbookProtection`, nor
  `Sheet.unparsed` a sheet's `sheetProtection`: they are read as `Sheet.pivot_tables`,
  `Workbook.protection` and `Sheet.protection`.
- The README, the documentation and `SECURITY.md` name the sheetmill renderer by its current name,
  [sheetmosaic](https://pypi.org/project/sheetmosaic/), and cite its captures in its repository.

### Fixed
- Text written to a workbook that another program saved with prefixed XML. Where the shared strings'
  elements carry a prefix (`<x:sst>`, which Excel never writes), 0.8.0 added new texts without it,
  and Excel does not open such a file without repairing it (capture `strings_prefix`, both
  platforms). A file saved that way has plain `<si>` entries beside `<x:si>` ones in
  `xl/sharedStrings.xml`: write it again from the original.
- Text written to a workbook whose shared strings are one empty element (`<sst/>`), as another
  program leaves a workbook without texts, raised `PackageError` and saved nothing.
- Cell formats are added to a styles part whose elements carry a prefix, which raised an
  `IndexError`; the part is then written without the prefix, as Excel writes it.
- A pivot table with merged labels and its field headers hidden is refreshed and made, as Excel lays it
  out (capture `pivot_hidden_merges`, both platforms): with two values or more, the column labels are
  merged a row too low, over the captions below them. In outline form, the empty cells beside merged
  labels are centered, as in Excel.
- Merged labels of a pivot table in tabular form span the whole group where two label columns or
  more are inside it (three row fields, or two and the values on the rows; capture
  `pivot_hidden_merges`, both platforms).
- A pivot table's refresh, move or build counts a cell cleared in the same edit as empty, and one
  given only a format as holding what it held.
- An empty list of pivot caches (`<pivotCaches/>`) or of extensions (`<extLst/>`) takes the entries
  added to it, where a second list was written beside it.
- The formats of a pivot table in outline form, with its values field between column fields, with
  three or more column fields or beside page conditions are kept and drawn, as are more of their
  records' shapes (capture `pivot_field_moves`); a field off the table that one of them names keeps
  its items at a refresh, and an edit keeps the cache's items of every field off the table.
- A pivot table's values field alone on the rows is left aligned in compact form.
- `set_pivot_table` names a new data field beside one of a calculated field, which raised a
  `KeyError`, and keeps a data field the file leaves without a name as it is.
- A refresh empties the items of a field off the table, and keeps those of one with calculated
  items, one grouping adds and one a format names, the items gone from the source marked and the new
  ones last (capture `pivot_off_refresh`); numbers grouped in place keep none.
- Pivot parts whose elements carry a prefix beside a default namespace are read and refreshed; with
  another default namespace they are refused before anything is changed.
- A column field's item labels repeated ("Repeat All Item Labels") stand over each column of their
  item's block, in every form (capture `pivot_repeat_columns`, both platforms).
- A pivot table with two or more values alone on its columns whose options show the Values row is
  refreshed with that row, the values field's caption above the values' names, in every form
  (capture `pivot_values_row`, both platforms).
- `refresh_pivot` and `refresh_pivots` refresh pivot tables that slicers and timelines filter, as
  Excel does (captures `pivot_slicers`, `pivot_slicer_states`, both platforms): the slicer cache's
  choice is the filter, laid on every table it names; the slicers' items are sorted and those
  without data marked, the timelines' bounds and the tables' date filters moved. A refresh against a
  slicer's choice is refused.
- `refresh_pivot` and `refresh_pivots` refresh pivot tables with calculated items (capture
  `pivot_calc_items`, both platforms): the items and their formulas are kept, where they came out as
  plain items gone from the source; what Excel refuses to refresh beside them is refused. A
  formula Excel rewrites as it saves it (`East+West` to `Region[East]+Region[West]`) is written as
  `PivotRefresh.calculated_items` gives it, and refused where the refresh gives none.
- A refresh writes a pivot table's filters anew, as Excel does: the days a relative date filter
  spans counted from the refresh's day, a label filter's criterion as the value it reads as (`50%` as
  0.5, `5/1/2024` as its serial), an equals by a text as a list of it, one by a value or held as a
  list in the form it has, and a filter that
  can apply nothing dropped (a label filter on dates, a date filter on none, one by a data field
  the table lacks). `measureFilter` marks the fields filtered by value, grouped ones too (capture
  `pivot_group_changes`).
- A refresh whose source no longer fits a grouping removes it, as Excel does (capture
  `pivot_group_changes`, both platforms), refused before: a blank, a text, a logical, an error or a
  number not shown as a date among dates grouped by periods, anything but numbers among numbers
  grouped by ranges, the blanks gone from a column grouped with blanks, a date of a group gone from
  dates grouped by hand. A column grouped with blanks keeps its grouping while it has some; a text, a logical or an
  error joining numbers grouped so is refused, since Excel saves that table in a file it does not open again. The groups' fields leave the
  cache and the table, page fields too; the field they grouped stays only where it stood itself.
- A refresh that drops an item (one of dates alone, or a text among numbers) moves what points at
  its field's items by position (capture `pivot_items_gone`, both platforms): the page shown and the
  item a value is shown relative to follow their item, and once it is dropped the page field shows
  all and the value is shown normally; a sort at an item keeps its position, and goes once that is
  past the end.
- Dates and numbers on the columns and the pages take their field's number format, a date without
  one the short date, as on the rows (capture `pivot_label_formats`, both platforms).
- A pivot cache's `maxDate` counts a whole day as the day after beside a time of that day.
- A pivot table with a slicer beside a filter by label, value, date or Top 10 is refreshed (capture
  `pivot_slicer_filters`, `pivot_two_filters`, both platforms), refused before: `PivotRefresh.kept_records` says which
  records a label or date filter keeps, which mark the slicer's items without data; a filter by
  value or Top 10 marks none.
- `PivotRefresh.page_items`: the item each page field shows, as the computation took it; a page
  item its slicer chose that left the source gives way to all, as in Excel (capture
  `pivot_slicer_states`).
- A pivot table in outline form beside column fields, built or refreshed, heads its axes with the
  fields' names where neither the table nor a field on an axis is compact, as Excel does (capture
  `pivot_header_labels`, both platforms); it wrote `Row Labels` and `Column Labels`. With one
  field compact beside others not, it writes those, and outline and tabular fields mixed are laid
  out, where they were refused.
- A refresh whose source renamed a header or gained a column rebuilds the fields of a table with
  slicers, timelines, filters, calculated items or fields, groupings, a sort by values or values
  shown as others, refused before (capture `pivot_source_driven`, both platforms): what is built
  on a field that left goes with it, its slicer or timeline too, a calculated field's formula reads
  `#NAME?` for it, and everything else is renumbered.
- A pivot table with page fields and values alone keeps its page area on a refresh.
- A pivot table with three fields or more on its rows or columns, built or refreshed, writes an
  outer item's label once over its group, as Excel does (capture `pivot_three_fields`, both
  platforms): it wrote it again after each inner subtotal in tabular form, on the columns and with
  the values on the rows, and `rowItems` without their repeated members after one. Repeated labels
  stand on the inner subtotals' lines too, and one blank line follows where two groups end.
- `refresh_pivot` keeps and lays more shapes of format records (capture `pivot_format_shapes`, both
  platforms), refused before: the values button of a table with one data field, a row field named
  on the grand row, the grand column without column fields, two outer fields flagged for subtotals,
  a page field's button without its axis.
- A refreshed cache field's flags and bounds count its items gone from the source, and a number
  chosen in a page field is aligned left, as Excel writes them.
- `xlio.edit.Sheet.add_table(insert_row=True)` writes `insertRow`; the flag was lost before the save.
- A refresh writes a pivot table's text for empty cells into them as Excel does, as a cell typed
  with it (capture `pivot_null_string`): text as text, `-` and a number as numbers; it wrote 0
  for every text. A text Excel may read as a number, date or time otherwise is refused.
- `xlio.edit.Sheet.add_table` writes its columns' `data_dxf_id`, `header_row_dxf_id` and (with totals)
  `totals_row_dxf_id`, which it ignored.
- `refresh_pivot` and `refresh_pivots` change nothing when they refuse: a refusal that came while
  a table's cells were laid (a pivot format's differential format, for example) could leave the
  table half written and formats added for it; now every change of the call is undone first, so
  a refused refresh leaves the package as it was.
- A table, picture or note added to a sheet whose root binds no `r` prefix (openpyxl's sheets)
  is no longer written with an unbound `r:id`: the root declares the namespace, as Excel's do.
- A row an edit leaves with no cells and no attribute that counts (`reset_rows` of a row kept
  for its height) is dropped, as Excel drops it, not left as an empty `<row>`.
- `set_rows` on rows `reset_rows` resets in the same edit keeps its change (the reset first).
- `set_outline_properties` back to the defaults drops a `sheetPr` it leaves empty.
- `xlio.edit.Sheet.set_calculated_column` adds the column's differential format to `styles.xml`
  once: each further `save`, `save_to` or `Package.workbook()` while the change is pending added it
  again and moved the column's `dataDxfId` to the new copy.

## [0.8.0] - 2026-12-06

A dependent pinned to `xlio==0.7.*` moves to `xlio==0.8.*` to use what is added below: the
editing layer `xlio.edit`, and `patch`'s number formats and calculated columns. Its readings keep
their types; `patch` now writes text to the shared strings, keeps `<dimension>` current and prunes
the calculation chain, and `Sheet.unparsed` no longer lists data validations (Changed).

### Changed
- `TableColumn.name` decodes the name's `_xHHHH_` escapes, as Excel reads them: a header with a
  line break, which Excel stores as `_x000a_`, reads as the line break. It gave the stored text.
- `patch` writes text to the shared strings, as Excel writes it, not in the cell
  (`t="inlineStr"`): a text the part holds as a plain string, in the same case, is reused and any
  other appended, with `count` and `uniqueCount` set; a workbook without shared strings gains
  the part. Existing entries keep their bytes; an entry no cell refers to any more is kept until
  Excel's next save drops it. The text of `fills` is written as Excel writes the text an array
  formula fills: a formula's cached string (`t="str"`), not in the shared strings. A dynamic
  array's master writes `t` before `cm`, as Excel does.
- `patch` keeps a sheet's `<dimension>` current, as Excel's save writes it: widened to hold the
  cells and rows an edit adds, narrowed when an edit empties its last cells (the part is read
  once more for that), `A1` for a sheet left empty. A row the edits leave with no cell and no
  attribute of its own is dropped, as Excel drops it, and a row added carries the sheet's
  `x14ac:dyDescent`, as Excel writes it on every row.
- `patch` prunes the calculation chain as Excel's save does: the entry of each
  cell whose formula an edit replaces with a constant or empties goes, passing its `l` and `i`
  to the next entry, and the part goes, with its relationship and content type, when no entry is
  left; before, the chain was kept as written. A formula rewritten as another formula keeps its
  entry.
- `Hyperlink.ref` defaults to `""`, so that a link made to add one needs no range of its own.
- `Sheet.unparsed` no longer lists a sheet's `dataValidations`: they are read, as
  `Sheet.data_validations`. A consumer that read them from `unparsed` now reads
  `Sheet.data_validations`.

### Added
- `xlio.edit`, an editing layer over xlio's reading and writing, internal like the rest of xlio (it
  may change in any minor release; dependents pin `xlio==0.8.*`): `xlio.edit.open` gives a `Package`
  whose parts can be read, set, added, removed and related, whose sheets' cells are written through
  `Sheet` (values, formulas, cached results, recalculation marks, the values an array formula fills,
  a cell format per cell; text to the shared strings; the calculation chain pruned as `patch`
  prunes it), and whose cell formats are made or found
  through `Styles` with a `Change` (number format, by code or by a built-in format's id, as Excel
  writes the short date, 14, and with the record Excel writes for the currency and accounting ones;
  font name, size, bold, italic, underline, strike, color, superscript and subscript; pattern fills
  and their colors; border sides with colors, diagonals; alignment with indent, rotation, wrapping
  and shrinking; protection; the quote prefix of a text entered after an apostrophe). Colors are RGB
  text or an `xlio.Color` (theme with tint, palette, automatic). Each change is written as Excel for
  Mac and Excel for Windows write it, rotations and palette and automatic colors as Excel for
  Windows does. The edited state reads back as an `xlio.Workbook` and saves atomically or to any
  stream.
- `xlio.edit.Sheet.set_calculated_column(table, column, calculated)` makes a column of a table on
  the sheet (stored, or added in the same edit) a calculated column, written as `patch`'s
  `calculated_formulas` writes it (captures `table_calc`, `table_dxf`, `table_grow`): the column's
  `calculatedColumnFormula` and a `dataDxfId` added through the edit's `Styles`; `None` removes
  the formula. An unknown table or column raises `KeyError` at the call.
- `xlio.CellEdit(..., number_format=...)` gives an edited cell a number format through `patch`,
  merged into the cell's own format as Excel's Format Cells merges one (capture `style_apply`) and
  as Excel formats the cells a typed formula fills in a table column (capture `table_dxf`, both
  platforms): only the number format changes, an identical cell format is reused, else one is
  appended. A code or a built-in format's id, as `xlio.edit.Change(number_format=...)` takes it.
- `xlio.patch(..., calculated_formulas=...)` makes table columns calculated columns, as Excel
  records one when a formula typed into the column fills it (captures `table_calc` and
  `table_dxf`, alike on both platforms): table name → column name → `xlio.CalculatedColumn(formula,
  number_format="General")` writes the column's `calculatedColumnFormula` and a `dataDxfId` naming
  a new differential format with the typed cell's number format; `None` removes the formula and
  keeps the data format, as clearing the column does. The cells stay the caller's.
- `xlio.edit.Sheet.clear_data_validations(first_row, first_column, last_row, last_column)` takes a
  range out of every data validation rule, as Data Validation's Clear All does on both platforms:
  each rule's ranges lose its cells (the areas it does not touch first, then the pieces of those it
  cuts), a rule left with none goes, a rule in the Excel 2010 extension likewise.
- `xlio.edit.Styles.differential(change)` gives a conditional format rule's own format from a
  `Change`: the font, fill, border and number format it sets, a solid fill as Excel's Format Cells
  writes a rule's (no pattern named, its color the background). `add_conditional_format` writes
  each rule its own `dxf`, identical or not, as Excel saves them.
- `xlio.edit.Styles.style_format(base, name)` gives the format of a cell with a named cell style
  applied, as Excel's Cell Styles gallery applies one on both platforms: the parts the style
  includes come from the style, the rest stay the cell's own, the apply flags set where they
  differ. A link's cell takes `"Hyperlink"`. A built-in style the workbook lacks is added as Excel
  adds it, its records from Excel's own definitions (captured on both platforms: the body styles'
  fonts are in the theme's minor font, 11 points on Windows and 12 on the Mac; Title's in its
  major font).
- `Table.style_regions(style, *, hidden_rows=(), hidden_columns=())` gives each element of a table
  style that applies to the table with its regions, in the order that stacks them, and
  `Table.cell_formats(style, ...)` the format the style gives each cell, its lines placed per cell
  as Excel's Convert to Range writes them (a line two cells share on the lower or right one).
  `xlio.edit.Styles.table_format(base, dxf)` writes such a format into a cell's format beneath the
  cell's own, as Convert to Range does on both platforms: the cell's own fill, font parts, number
  format and border sides win.
- `Sheet.sparkline_groups`: a sheet's sparkline groups (the new `SparklineGroup`, fields in the
  file's spellings: `sparklines` as (formula, cell) pairs, `type`, `date_axis`,
  `date_axis_formula`, `display_empty_cells_as`, the point flags, the axis settings, `line_weight`
  and the eight colors), read from the Excel 2010 extension, which stays listed in
  `Sheet.extensions`. `xlio.edit.Sheet.add_sparkline_group(group)` writes a group as given, as
  Excel saves one on both platforms: in the sheet's sparkline extension, in its place after the
  conditional-format and validation extensions, before the sheet's groups, with a random revision
  id. A `SparklineGroup` made to add one has the defaults of a line group Excel's Create Sparklines
  dialog makes; a cell given a second sparkline is refused.
- `xlio.edit.Sheet` changes columns, rows and merges as Excel writes them:
  `set_columns(first, last, ColumnChange(width, custom_width, best_fit, hidden, format))`,
  `set_rows(first, last, RowChange(height, custom_height, hidden, format, descent))`, `merge`,
  `unmerge`, and `set_sheet_format(SheetFormat(default_column_width, base_column_width,
  default_row_height, custom_height, descent))`. A change inside a `<col>` splits it and columns
  left alike share one again.
  Merges, unmerges and cell changes apply in the order they are made, as Excel applies one edit
  after another: a merge copies the top-left cell's format as earlier changes left it, and a merge
  made in the same edit can be undone.
- `xlio.edit.Package.book`, a `Workbook` that adds, moves, hides, shows and selects sheets and sets
  and removes defined names, as Excel writes them on both platforms: `create_sheet(name=None, *,
  position=None)` (an empty worksheet whose `Sheet` takes cells in the same edit), `move_sheet`,
  `set_sheet_state`, `set_active_sheet`, `select_sheets`, `set_name(name, formula, *, sheet=None,
  comment=None)` and `remove_name`; `Sheet.set_tab_color` colors a sheet's tab. A call Excel refuses
  raises at once and changes nothing; positions count as `xlio.Sheet.index` does. `create_sheet`
  takes the new sheet's defaults as `sheet_format=` (a `SheetFormat`, the fields given only).
  `docProps/app.xml` titles a name scoped to a sheet with the sheet's name as Excel writes it
  (`'Other sheet'!Local`, a quote doubled, a cell reference or a leading digit quoted).
- `xlio.edit.Sheet.clear_hyperlinks`, `clear_notes` and `clear_conditional_formats` take a range's
  hyperlinks, notes and threaded comments, and conditional formats away, as Excel's Clear menu
  does: the parts, relationships and elements they leave empty go too, and a conditional
  format's ranges are cut as Excel cuts them.
- `xlio.edit.Sheet.set_hyperlink(first_row, first_column, last_row, last_column, link)`,
  `add_table(first_row, first_column, last_row, last_column, *, columns, name, style, header,
  totals, insert_row)` (`insert_row`: the only data row the row for new data, `insertRow`;
  returning the table's name; its style by default the workbook's default table style, as
  Excel gives one; `header=False` is refused, since Excel then inserts a header row, a cell edit for
  the caller) and `add_data_validation(areas, validation)` write a hyperlink, a table and a
  validation as Excel saves them on both platforms, each made in its schema place, with random
  revision ids; `xlio.edit.Areas` is several rectangles. The link and the validation are the
  reader's `Hyperlink` and the new `DataValidation`; a table's
  columns are `TableColumn`s and its style a `TableStyleInfo`. A column name is written escaped as
  Excel stores it (a control character as its `_xHHHH_` escape, an underscore that would read as
  one as `_x005F_`).
- `xlio.edit.Sheet.add_conditional_format(areas, rule, *, position="first")` writes the reader's
  `Rule` as Excel saves a conditional format on both platforms: the format a new differential format
  of the workbook (each rule its own), a data bar's Excel 2010 twin joined by a random id, a rule of
  the extension alone written there. With `position="first"` a rule takes priority 1, as Excel's New
  Rule dialog adds one; with `"last"` the next priority after the sheet's, as its object model does;
  either way it goes after the sheet's formats, or at the end of the one whose ranges are the same.
  The formats of rules added in one edit are numbered last rule first, as Excel numbers them. A
  format's number format given by its code takes the id and code Excel gives it in a differential
  format, on both platforms (captures `dxf_ids` and `dxf_ids_rest`): a built-in format Excel's own
  (`0%` is 13, `# ?/?` is 17, written `#\ ?/?`, a date's space escaped), a custom code the
  workbook holds its id, another custom code a new id from 164 without a `numFmts` record; the
  data format of `patch`'s calculated columns is written so.
- `xlio.edit.Sheet.set_note(row, column, text, *, author="", box)` and `add_comment(row, column,
  text, *, author, replies=(), when=None, box)` write a note and a threaded comment as Excel writes
  them (notes on both platforms, by the edit's platform; threads with their persons and
  placeholder note); `box` is an `xlio.edit.NoteBox` (the note box's anchor and its position and
  size in points), measured by the caller.
- `xlio.edit.Sheet.add_picture(image, *, box, name=None, description=None, lock_aspect=True)` puts a
  PNG, GIF, JPEG, TIFF, EMF or WMF picture over the cells as Excel inserts one on both platforms
  (its dialog and its object model): the drawing part, the image stored once as it is, Excel's ids
  and names, the aspect ratio locked as the dialog locks it; `box` is an `xlio.edit.PictureBox` (the
  anchor and the picture's position and size in EMUs), measured by the caller. BMP and WebP are
  refused (Excel stores them as PNG). `cstate="print"` marks the picture for print-quality
  compression (`a:blip cstate`), as Excel's Insert Picture dialog marks one shown at 220.5 ppi or
  more, across or down (Excel for Windows shows a picture at its file's resolution, Excel for Mac
  at a size in whole points, rounded down, so that its pixel size counts as well); the caller
  decides, and the bytes are kept as given, where Excel stores a marked picture resampled to about
  220 ppi (a JPEG or a smaller PNG) whenever that is smaller than the file given: a known
  deviation. `xlio.edit.image_size(image)` gives an image's size and resolution as Excel sizes a
  picture on both platforms: a JPEG's EXIF resolution before its JFIF density, an EMF's frame in
  its reference device's pixels, rounded up, with no resolution; `None` where the image gives
  none. `xlio.edit.image_type(image)` gives the type `add_picture` takes an image as, from its
  first bytes.
- `Sheet.data_validations`: a sheet's data validation rules (`DataValidation`), those of
  `dataValidations` and of the Excel 2010 extension.
- `xlio.edit.Package.set` of the workbook part is followed at once by the sheet list, `sheet` and
  `book`, and `docProps/app.xml` lists the sheets and names it holds at the save; `remove` of a
  table's part also takes it out of its sheet's `<tableParts>`; `add` of a part removed earlier in
  the same edit replaces it.
- `xlio.edit.open(..., platform=)`: which Excel's rules an edit follows where the platforms write
  differently (`"windows"` by default): a note's font, fill and box; the fonts of a built-in cell
  style the workbook lacks; and whether hiding the active first sheet scrolls the tabs
  (`firstSheet`, Windows only).
- `convert_text(text, options, *, entry, platform, cell_format)` gives what a cell holds once a text
  is entered into it, as Excel stores it (`TextValue`: value, formula, number format, quote prefix,
  wrapping): typed into the cell, pasted into it, or opened as a field of a text file, with the
  cell's number format beforehand taking part, on Excel for Windows or Mac. `read_csv` converts each
  field through it. `ValueOptions` holds the conversion options; `TextOptions` extends it.
- The documentation states what `patch` keeps, changes and refuses (`docs/writing.md`, and a
  section of the README): every part it does not edit stored as it was, compressed bytes
  included, which `tests/test_preserve.py` checks on workbooks Excel saved.

### Fixed
- A part xlio makes (the shared strings, `metadata.xml`, the rich-data parts, a relationships
  part) has CR LF after its XML declaration, as every part Excel saves has; it had LF.
- `patch` given no `translate` refuses, with a `PackageError` naming the cell, a shared formula's
  master replaced while a cell of its group keeps it; it stopped on an assertion.

## [0.7.0] - 2026-11-30

A dependent pinned to `xlio==0.6.*` moves to `xlio==0.7.*` to use what is added below; the
readings it already uses keep their types, and `patch` now writes the newer errors as rich values
(Changed).

### Added
- `read_fixed_width(source, FixedWidthOptions(fields=...))` reads a fixed-width text file as
  Excel's `Workbooks.OpenText` with `DataType:=xlFixedWidth` opens it, given each field's start
  (`Field(start, type)`, the `FieldInfo` pair) and type: `"general"` (a CSV field's conversions,
  and `Jan 2` a date), `"text"`, `"skip"`, or a date order (`"mdy"`, `"dmy"`, `"ymd"`, `"myd"`,
  `"dym"`, `"ydm"`). Spaces at a field's edges are dropped, tabs kept; the last field takes the
  rest of the line; fields are taken in the order of their starts, the later of two at one start
  winning, and a field at 0 is added when none starts there. `FixedWidthOptions.start_row` skips
  the lines before it, and `FixedWidthOptions.from_widths` makes the fields from widths. Given
  no fields, each line is one General cell, as Excel reads it given no breaks. Without an
  `encoding`, a file is read as Windows-1252, a UTF-8 byte order mark dropped, so positions in a
  UTF-8 file count its bytes; `encoding="utf-8"` counts characters. The other `TextOptions`
  apply as for `read_csv`. Excel for Mac and Excel for Windows read these files alike (capture
  `fixed_width`, on both platforms).
- `patch(..., recalculate={sheet: {(row, col), ...}})` marks the listed formula cells for Excel
  to recalculate: `ca="1"` on the cell's formula, and `aca="1"` too on an array formula's master.
  A listed cell without a formula is left as it is; cells not listed keep the marks they have.
  Excel opens a file so marked on both platforms, and a blocked dynamic array in it spills once
  the cells in its way are cleared, as in a file without the marks (capture `recalc_marks`).
- `CalcProperties.full_precision` (`Workbook.calc`): `False` where the workbook sets Excel's "Set
  precision as displayed" (`<calcPr fullPrecision="0">`), `True` when the attribute is absent.
  `patch` keeps it as written when it rewrites `<calcPr>`.
- A group shape's members are objects of their own (`DrawingObject.children`, in z-order,
  nested groups with theirs, a member of `mc:AlternateContent` in its place), each with its box
  as fractions of its group's box (`DrawingObject.frame`), and every object's own rotation and
  flips (`DrawingObject.rotation`, `flip_h`, `flip_v`). Excel draws a group in its anchor's box
  whatever the group's `a:xfrm` says, under each anchor kind, its members by the linear map from
  the child extent onto that box (a member past the extent drawn past the box), a 90° group's
  box turned about its center, and flips mirroring the members (capture `group_place`, the same
  on both platforms). A group whose child extent is zero or absent gives its members no frame:
  Excel for Mac draws them at their size in EMU, outside the anchor's box. Members are read
  without recursion, so nesting costs time in proportion to the part's size.
- `Picture.outline` reads the picture's `a:ln` as written (`DrawingLine`): its width in EMU,
  its fill (`solid`, `none`, `gradient`, `pattern`), a solid fill's color, and its dash
  (`a:prstDash`'s value, or `custom`). The color is a `DrawingColor` as written (`srgb`,
  `scheme`, `system`, `preset`, `hsl` or `scrgb`; its value, a system color's `lastClr`, and its
  modifiers in order); applying the modifiers and resolving a scheme color are the consumer's,
  as for `Color`. A style reference alone (`a:lnRef`) stays raw in `Picture.line`.
- `Picture.effects` names the picture's effects in file order: the blip's (`grayscl`,
  `alphaModFix`, ...), the artistic effects and corrections of `a14:imgProps`, and those of the
  shape's `a:effectLst` or `a:effectDag` (`outerShdw`, `glow`, `reflection`, `softEdge`, ...).
- `VmlShape.textbox` (`v:textbox`'s attributes, such as `inset`) and `VmlShape.client_data`
  (each `x:ClientData` child by name, `MoveWithCells`, `SizeWithCells`, `TextHAlign`,
  `TextVAlign`, `AutoFill`, `Locked`, `LockText` and the rest, to its text as written).

### Changed
- `patch` writes an error Excel keeps in a rich value as Excel writes it: `#VALUE!` with a rich
  value of structure `_error` behind the cell's `vm`, whose `errorType` and `subType` read back
  as the same pair (capture `error_kinds`): every newer error, `ErrorCode("#VALUE!", 1)` and
  `ErrorCode("#VALUE!", 17)`, `ErrorCode("#CALC!", 15)`, and `ErrorCode.BUSY`. It wrote them as a
  plain `#VALUE!`, which reads back as `ErrorCode.VALUE`. The seven classic errors,
  `#GETTING_DATA` and `ErrorCode("#BUSY!", 0)` are still written as their text. A file without
  rich values gains `xl/metadata.xml` and the `xl/richData/` parts, as Excel writes them, with
  their relationships and content types; in a file that has them, every record, structure and
  index stays as it is, one record a pair is appended after them, and an `_error` structure of
  `errorType` and `subType` is reused. Excel opens such files without a repair and shows each
  error, on both platforms (capture `rich_write`).

### Fixed
- A conditional format's base rule joins its extension rule when their `x14:id` differ only in
  case, as Excel joins them on both platforms (sheetpeek's capture `cf_package`, groups
  `id_exact` and `id_case`:
  https://github.com/sheetmill/sheetpeek/blob/d47ec89265ace7d38188608291d5d00562555ccc/tests/captures/cf_package.tsv
  and its Windows twin); such a rule read as its 2007 half alone.
- A sheet with two `<ext>` elements under the conditional-formatting extension's URI is refused,
  by `check` and when its conditional formats are read, as Excel refuses it on both platforms,
  the second empty or not (capture `cf_ext_twice`); `patch` refuses to write such a sheet. It
  was read as one list of extension rules.
- A rich value whose `errorType` is past 25, negative, or not an integer (`x`, nothing, `3.0`,
  `1e1`) reads as `ErrorCode("#VALUE!", 1)`, as Excel shows it on both platforms (capture
  `error_kinds`); it read as the `#VALUE!` the cell caches, `ErrorCode.VALUE`. An `errorType`
  written with a leading zero or a `+` (`03`, `+3`) reads as its integer, as Excel reads it.

## [0.6.0] - 2026-11-28

A dependent pinned to `xlio==0.5.*` moves to `xlio==0.6.*`: `ErrorCode` is no longer a `str`
(Changed, below).

### Changed
- `ErrorCode` is no longer a `str` or an enum: an error value is the pair Excel identifies it by
  while the workbook is open, its shown text (`ErrorCode.text`, and `str()`) and its
  `ERROR.TYPE` number (`ErrorCode.error_type`), since one text can stand for two errors (a rich
  value of `errorType` 14 shows `#CALC!` with `ERROR.TYPE` 15, a `FILTER` that matches nothing
  gives `#CALC!` with 14; captures `error_kinds` and `errors`). It no longer equals its text:
  `ErrorCode.NA == "#N/A"` is false; compare with `ErrorCode.NA`, or compare `str(value)`. It is
  immutable and hashable, equal only to an `ErrorCode` with the same pair; a package with its
  own error type converts with `Type(e.text, e.error_type)`. The constants are the usual pair of
  each text (`NA` is `("#N/A", 7)`, `BUSY` is `("#BUSY!", 16)`); any other pair is made with
  `ErrorCode(text, error_type)`, which takes one of the constants' texts and a non-negative
  `int` and raises `ValueError` otherwise. `ErrorCode(text)` gives the usual pair. The class can
  no longer be iterated or indexed: a constant is its class attribute (`ErrorCode.NA`, in place
  of `ErrorCode["NA"]`); to check a text, `ErrorCode(text)` gives its usual pair or raises
  `ValueError` for a text xlio does not know; there is no public list of the constants, and the
  API page lists them. `repr()` names the constant (`ErrorCode.NA`) or shows the pair
  (`ErrorCode('#CALC!', 15)`).
- Cells read the pair Excel holds (capture `error_kinds`, the same on the Mac and on Windows):
  `#BUSY!` written as text in a `<v>` is `ErrorCode("#BUSY!", 0)`, a rich value of `errorType`
  14 is `ErrorCode("#CALC!", 15)`, 16 is `ErrorCode("#VALUE!", 17)`, 18 with a `subType` other
  than 1 is `ErrorCode("#UNKNOWN!", 19)`, and 0, 1, 5, 20 and 22 to 25 are
  `ErrorCode("#VALUE!", 1)`; every other form `error_kinds` holds reads as the usual pair of the
  text it read before.
  A CSV field is the usual pair of its code (a `#BUSY!` field is `ErrorCode.BUSY`), as captured
  for the newer codes, `#GETTING_DATA`, `#N/A` and `#DIV/0!`; the other classic codes, not yet
  captured as fields with their `ERROR.TYPE`, read the same way.
  `CellMetadata.value_errors` holds the same pairs. An `errorType` above 25 or not a number is
  not captured and reads as the cached `#VALUE!`, as before.
- `patch` writes an error as its text when Excel reads that text back as the same pair (the
  seven classic codes, `#GETTING_DATA` and, new, `ErrorCode("#BUSY!", 0)`) and every other pair
  as `#VALUE!`, `ErrorCode.BUSY` included. A formula cell's cached error is left as it is only
  when the new value is the same pair.

### Removed
- `ErrorCode.EXTERNAL`: no captured form opens as it (written in a `<v>`, the file is refused;
  no rich `errorType` from 0 to 25 shows it; a `#EXTERNAL!` CSV field stays text), so it has no
  `ERROR.TYPE`; `ErrorCode("#EXTERNAL!")` raises `ValueError`.

### Fixed
- A workbook with an error rich value of `errorType` 21 is refused, as Excel refuses it (capture
  `error_kinds`, on the Mac and on Windows); its cell read as the `#VALUE!` it caches.
- A cell font's size written as the 17 significant digits of a double (`10.199999999999999`, the
  double nearest 10.2, as a serializer of doubles writes it) reads as the twentieth of a point
  Excel holds, 10.2; it read 10.15, cut from the decimal text. The size is cut down from the
  double the text reads as, as Excel for Windows gives a cell's `Font.Size` while the workbook
  is open (a Windows capture, `font_doubles`, not yet verified on the Mac); every twentieth
  still reads as itself.
- `CAPTURING.md` says that only the captures kept directly in `tests/captures/` are from Excel
  for Mac; it said every capture there was, though its folder `tests/captures/windows/` holds
  those from Excel for Windows.

## [0.5.0] - 2026-11-27

A dependent pinned to `xlio==0.4.*` moves to `xlio==0.5.*`. `read_csv` now reads a file as
Excel for Windows opens it unless given `platform="mac"`. Several readings of xlsx files change
where Excel shows a value other than the one it writes when it saves (Fixed, below); `xlio.open`
and `xlio.check` take no platform.

### Changed
- `read_csv` follows Excel for Windows by default. A caller that passes no `platform` now reads
  a file without a byte order mark as Windows-1252 where it read Mac Roman (a byte from 0x80 up
  reads as another character: 0x80 is `€`, not `Ä`), and gets a workbook whose font is Aptos
  Narrow 11 where it was 12. Every other reading is the same on both platforms. To keep the
  earlier reading, pass `platform="mac"`.
- `TextOptions.fallback_encoding` defaults to `None`, the platform's code page (Mac Roman on the
  Mac, Windows-1252 on Windows); a codec given still wins.

### Added
- `read_csv(..., platform=None)` reads a text file as Excel for Windows or Excel for Mac opens
  it: `"windows"`, `"mac"`, or an object whose `name` is one of them (such as
  `xlformat.Platform.MAC`); `None` is `"windows"`. On Windows a file without a byte order mark
  reads as Windows-1252, its five undefined bytes (0x81, 0x8D, 0x8F, 0x90, 0x9D) as the code
  points of the same value, and the workbook's font is Aptos Narrow 11 (12 on the Mac).
  Everything else reads the same on both, as the capture `csv_open` and its Windows twin show.
- `SECURITY.md`: what a security problem in xlio is (reading xlsx and CSV files, untrusted
  ones included, and the writer), how to report one privately, where a problem in another
  sheetmill package goes, and which versions receive fixes; the README links it.

### Fixed
- A cell holding an error rich value of `errorType` 14 reads as `ErrorCode.CALC` (`#CALC!`), as
  Excel shows it while the workbook is open (capture `errors_shown`); it read as 0, which is what
  Excel writes when it saves the file. Excel's `ERROR.TYPE` gives 15 for it, against 14 for
  `errorType` 13; the reading keeps only the text, so the two read the same.
- `read_csv` reads a field holding one of the newer error codes (`#SPILL!`, `#CALC!`,
  `#FIELD!`, `#BLOCKED!`, `#CONNECT!`, `#BUSY!`, `#UNKNOWN!`, `#PYTHON!`, `#TIMEOUT!`) as that
  error, and `#GETTING_DATA` as `#GETTING_DATA`, as Excel shows them while the workbook is open,
  on both platforms (capture `csv_errors` and its Windows twin). It read them as `#VALUE!` and
  `#N/A`, which is what Excel writes when it saves the file.
- A row with a custom height of 0 (`ht="0"`, or an empty `ht`) and a column range with a custom
  width of 0 (a width that does not parse included) read as hidden (`RowFormat.hidden`,
  `ColumnRange.hidden`), as Excel shows them while the workbook is open (capture `live_reads`);
  they read as not hidden unless written so.
- A cell font's size (`Font.size` of the styles' fonts) is cut down to twentieths of a point, as
  Excel holds it while the workbook is open: 12.34 reads 12.3, 409.56 reads 409.55 (a Windows
  capture, `font_sizes`, not yet verified on the Mac). It read as written; the text stays in
  `Font.raw_size`. Run and differential format sizes are unchanged.
- A cell holding an error rich value of `errorType` 18 with `subType` 1, as Excel saves
  `#PYTHON!`, reads as `ErrorCode.PYTHON`, as Excel shows it when it opens the file (capture
  `errors_saved`); it read as `#UNKNOWN!`, which `errorType` 18 with `subType` 0 still reads as.
- A field of a whole number of euros, the sign before or after it (`€5`, `5€`), is a number
  with Excel's euro format (`[$€-2]\ #,##0` and `#,##0\ [$€-1]`, each with its red negative
  section), as Excel reads it on both platforms; xlio left it text. Other euro forms are not
  captured and stay text.
- `Sheet.formulas()` on a file openpyxl wrote: its formula cells, whose empty value is written
  `<v />`, are read the quick way, as an Excel-written file's are, and no longer slower than
  `Sheet.cells()`. The items are the same.

## [0.4.0] - 2026-11-20

A dependent pinned to `xlio==0.3.*` moves to `xlio==0.4.*`; nothing it uses changes, so no code
change is needed.

### Added
- `Sheet.formulas()` streams a sheet's formula cells only, in file order, as `FormulaCell`
  records: the row, the column, the `Formula` as `Cell.formula` gives it (the dependent cells of
  a shared formula with their `si` and no text, as `Sheet.cells()` gives them), the `cm` index,
  and whether the cell holds a cached value. No other cell is read and no value or style is
  parsed, so it costs a fraction of `Sheet.cells()`; it refuses what `Sheet.cells()` refuses in
  the cells it reads (a part that is not well-formed, a formula cell off the sheet, an `si` that
  is not a number, a `cm` past the metadata table, more cells than `ReadLimits.max_cells`).
- `Sheet.drawing_id`, `Sheet.legacy_drawing_id`, `Sheet.picture_id` and `Sheet.table_ids`: the
  relationship ids the sheet's `<drawing>`, `<legacyDrawing>`, `<picture>` and `<tableParts>`
  name, so a relationship no element names is not taken for one.
- `Workbook.closed`: true once the workbook is closed (`close()`, or the end of a `with` block),
  as a file's `closed` is, for a caller that reads a workbook it was given later.

## [0.3.2] - 2026-11-19

### Fixed
- A border side written both ways now reads as Excel keeps it: `Border.left` is the `<start>`
  side and `Border.right` the `<end>` side when the border has one, and `<left>` and `<right>`
  otherwise. xlio read `<left>` and `<right>` first. A border that writes `<left>` before
  `<start>`, or `<right>` before `<end>`, is now refused, as Excel refuses the file.
- A column width from 1e30 to 7e305, of either sign, now reads as one point
  (`ColumnRange.width` 0.1), as Excel keeps it; xlio read it as 0, a hidden column. From 8e305
  it is still 0.
- A `baseColWidth` of 255 now reads as 10 (`SheetFormat.base_col_width`), the columns of 10
  characters Excel shows; xlio read 255.
- A font size past 409 and below 409.6 (409.5, for example) in the styles' fonts now opens with
  that size, as Excel opens it; xlio refused the file. 409.6 and past are refused.
- Text written in a `<t>` before rich-text runs is now a run of its own without properties,
  first (`RichString.runs`), as Excel keeps it; xlio left it out of the runs. A string with a
  `<t>` after a run, shared or inline, is now refused, as Excel refuses the file.
- `ColumnRange.width`'s docstring now says that the width it derives assumes a Normal font of
  Calibri 11 (a 6-point digit), and that `ColumnRange.raw_width` is the value stored.

## [0.3.1] - 2026-11-17

### Fixed
- `Sheet.rows` now includes a `<row>` that holds no cell and sets nothing (`<row r="3"/>`), with
  an empty `RowFormat` (every field its default): Excel counts such a row, and xlio left it out.
  Rows that set anything read as before.

## [0.3.0] - 2026-11-16

### Added
- `xlio.read_csv()` reads a delimited text file as Excel for Mac opens it (File > Open, en_US)
  into the same `Workbook` an xlsx file gives: one sheet named after the file, Excel's
  conversions with the number formats it assigns (numbers cut to 15 digits, thousands,
  currency, percentages, fractions, dates with two-digit years from 1950 to 2049, times,
  booleans, errors), formulas as formula cells without a cached value, its encoding detection
  (a UTF-8 or UTF-16 little-endian byte order mark, else Mac Roman) and its splitting of rows
  and fields. `CsvOptions` (and `CsvOptions.tsv()`), on its base `TextOptions`, set the
  encoding (and `fallback_encoding`, the encoding of a file without a byte order mark,
  `"mac_roman"` by default), the conversions (`"excel"`, `"keep"` as "Don't Convert" gives,
  `"none"`), formulas as text, the date a date without a year takes, the sheet's name, the
  delimiter and the quote. The workbook's parts are the ones
  xlio builds for it, and `patch()` refuses a CSV source.
- `SheetProperties.show_outline_symbols` (`outlinePr showOutlineSymbols`), and
  `SheetProperties.show_outline_symbols_text` and `SheetView.show_outline_symbols_text`: the
  attribute as written, `None` when the file leaves it out, so a reader can tell a stated value
  from the default.
- `ReadLimits.max_text_bytes` bounds a text file's size (16 GiB by default; 32 MiB in
  `ReadLimits.UNTRUSTED`, which keeps reading one under about 0.6 GiB of memory).

### Changed
- A styles part Excel refuses (a font size, a font color it does not take) is refused when the
  styles are read (`Workbook.styles`, and `check()`, as before), no longer when only a sheet's
  cells are read: `Sheet.cells()` raised `PackageError` for it in 0.2.0, since it read the
  styles whole; it now reads only their number of cell formats.
- A file that is not a zip archive is refused with a message that points at `read_csv()`
  (still a `PackageError`).
- Reading cells is faster (about 15% on many small workbooks): a cell's style index is read
  through a cache of the texts met, the rarer cells (runs, rich values, errors) take a separate
  path, and a sheet's head (views, properties) no longer reads the sheet's relationships.

## [0.2.0] - 2026-11-16

### Changed
- `patch(full_calc_on_load=False)` removes a `fullCalcOnLoad` request the file holds, as Excel
  removes it when it saves a file. In 0.1.0 it left the request in place.

### Fixed
- `Sheet.cells()` reads an Excel 4.0 macro sheet's cells as Excel reads them, as it reads a
  worksheet's, where 0.1.0 raised `ValueError`; `check()` reads macro sheets whole too. Dialog
  sheets still raise.
- A macro sheet whose root element is in SpreadsheetML's namespace, rather than Excel's
  `xm:macrosheet`, reads without its columns, rows and cells, as Excel opens it.
- A character outside the Basic Multilingual Plane written as an escaped surrogate pair
  (`_xD83D__xDE00_`) reads as one character (U+1F600), as Excel reads it, not as two lone
  surrogates that no encoding can write. A lone escaped surrogate is still read as one
  character, as Excel holds it.
- Outline levels read as Excel reads them: a row's or column's `outlineLevel` is kept modulo 8
  (9 reads as 1), and one that is not decimal digits (`-1`, `1.5`, `+2`) reads as no level; a
  sheet's `outlineLevelRow` or `outlineLevelCol` of 8 to 255 is refused (`PackageError`, and by
  `check()`), as Excel refuses it, and one that is not decimal digits reads as 0.
- `patch()` leaves a formula cell untouched, `vm` included, when its new value is the error
  its rich value already stands for (`#CALC!`, say), so Excel's own record of it stays; any
  other new value still drops the `vm`.

## [0.1.0] - 2026-11-15

### Added
- The xlsx reader and surgical writer, extracted from xlrecalc (where they are private) to be
  shared by the sheetmill packages.
- `xlio.open()` returns a `Workbook`: every sheet with its kind and state (`Sheet.kind`,
  `Sheet.state`), defined names, calculation settings, the date system, dynamic-array and
  rich-value metadata, and whether the file is a template or macro-enabled. `Sheet.cells()`
  streams a worksheet's cells, optionally within a range, each with its value, type, formula,
  style index and metadata indexes.
- Values are read as Excel reads them: a subnormal number reads as 0; a cell with an error rich
  value behind its `vm` reads as the error Excel shows (`#SPILL!`, `#CALC!`, `#FIELD!`,
  `#CONNECT!`, `#BLOCKED!`, `#UNKNOWN!`, `#BUSY!`, `#TIMEOUT!`, by its `errorType`), whatever
  the cell caches, and type 14 as the number 0, as Excel saves it; errors are `ErrorCode`
  values (a `str` enum holding every error Excel defines). A file with an error code written
  as text that Excel refuses there (any but the first seven, `#GETTING_DATA` and `#BUSY!`), or
  a rich-value error type it refuses, is refused. Numbers too long or too large for any
  attribute are bounded, never an error.
- `Workbook.parts` gives every part of the package raw (bytes, stream or element tree), with
  its content type, and `Relationship` records for any part's relationships. `xlio.ns` holds
  the namespace, relationship-type and extension-URI constants, with extension URIs in the
  exact case Excel matches.
- `xlio.patch()` writes changed cells (cached formula results, constants, formulas, array
  ranges) into a copy of a workbook, every other part copied byte for byte; it takes Python
  values (`CellEdit`, `ArrayFill`). A cell given a new value loses its `vm`, since Excel shows
  the rich value a `vm` points to rather than the value beside it.
- `xlio.check()` checks that Excel would open a package as it is, without a repair, for a
  file handed to another reader: every part's size, checksum and DTD, then every worksheet
  read whole (structure, cells, drawing anchors, conditional formats). It costs about as much
  as reading every cell; `xlio.open()` stays lazy. It refuses the font sizes and font colors
  Excel refuses (a theme index past the theme's 12 colors), as the styles do. A known limit:
  formulas are not parsed, so a file Excel repairs for a formula that does not parse passes.
- `ReadLimits.max_total_bytes` counts each part once, however often it is read.
- `ReadLimits.max_cells` bounds the grid area one read of a worksheet covers, and
  `ReadLimits.UNTRUSTED` is a preset for files from people the caller does not trust.
- The package checks refuse an OLE compound file (an `.xls` workbook or a password-protected
  xlsx) and a binary `.xlsb` workbook with a message saying so, and check every part's stated
  size against the limits before anything is read.
- A sheet's structure: `Sheet.properties` (tab color, outline directions, code name),
  `Sheet.views` (zoom, gridlines and their color, headings, zeros, panes, selections, the
  active cell as a `CellRef`, taken as Excel takes it, with the text as written kept; a
  selection for a pane the view does not have is refused, as Excel refuses it),
  `Sheet.format` (default sizes) and `Sheet.columns`, read from the part's head up to its
  cells; `Sheet.rows`, gathered by a whole pass of `Sheet.cells()` (otherwise one
  pass that skips the cells); `Sheet.merges` and `Sheet.hyperlinks` with their external
  targets. A head record written after the cells is refused by the pass, as Excel refuses
  it.
- Sizes are read as Excel reads them: a column width is kept in points modulo 65,536 (a
  negative width wraps; NaN and infinity are 0), a row height is its magnitude and wraps past
  409.5, and the defaults Excel refuses (`defaultColWidth` of 300, `defaultRowHeight` of NaN)
  are refused; the text as written stays beside each (`raw_width`, `raw_height`). A width
  that is not a number is 0 and an empty height is 0; a column range Excel refuses (a `min`
  that is not a number, or past `max`) is refused.
- Attribute values Excel never writes are read as Excel reads them: a color's `rgb` of fewer
  than eight digits, or not hex, and a tint outside -1 to 1; a `textRotation` past 255; a
  rich-text run's font size (clamped to 1 to 409.55) and a differential format's (refused
  at 0 or past 409.55, also by `check()`). A cell whose style, cell-metadata or
  value-metadata index is past its table is refused, as Excel refuses it.
- `Workbook.theme` (color scheme, with Excel's theme index order, and font scheme),
  `Workbook.styles.indexed_colors` (a custom palette), `Workbook.views` and
  `Workbook.properties`.
- `unparsed` on `Workbook` and `Sheet`: every element xlio does not model, whole, so nothing is
  dropped without a trace.
- `Workbook.styles` in full: custom number formats, fonts, pattern and gradient fills,
  borders, cell formats with their font, fill, border, alignment, protection and named style
  resolved (an index that leads nowhere is `None`), named styles and differential formats.
  A font size is its magnitude, and a size outside 1 to 409 is refused, as Excel refuses it.
- Tables and filters: `Sheet.tables` (each table part with its columns, totals, calculated
  formulas, style options, filter and sort), `Sheet.autofilter` (values, date groups, custom,
  top 10, dynamic, color and icon filters, button settings) and `Sheet.sort_state`. An absent
  table style option is off, as Excel draws it.
- Table styles: `Styles.table_styles` (the workbook's own, with their differential formats
  resolved) and `Styles.table_style(name)`, which falls back to `xlio.presets`: Excel's 144
  built-in table and pivot table styles from ECMA-376, shipped as data with Ecma
  International's notice (`NOTICE`).
- Conditional formats: `Sheet.conditional_formats`, every rule typed (cell value, expression,
  text, blank, error, date, top and bottom, average, unique and duplicate rules, color scales,
  data bars, icon sets) with its formulas and its differential format, and each rule Excel 2010
  extended joined with its extension rule by `x14:id` (`Rule.x14`: data bar borders, direction,
  negative colors and axis, new and custom icon sets). Rules that exist only in the extension are
  formats of their own. The extension is read only under the URI Excel reads, compared exactly.
  `Sheet.extensions` lists every `extLst` entry with its URI as written. A format whose
  `sqref` is not a list of cells and ranges is dropped, as Excel drops it; one of a type
  outside the schema or with a `dxfId` past the table, which Excel repairs, is refused by
  `check()`.
- Drawings: `Sheet.drawing` gives the sheet's anchored objects in z-order (file order, across
  anchor kinds and through `AlternateContent`, whose branch is chosen as Excel is captured
  choosing it and kept raw beside), each with its anchor in EMU, kind, name, alternative text
  and hidden flag; pictures with their image part and content type, SVG image, crop, rotation,
  flips and outline, and a linked picture's target, which is never followed. A two-cell anchor
  that ends before it starts, by whole cells on either axis, is read as Excel repairs it (its
  corners swapped on that axis, `Anchor.repaired`) and refused by `check()`; offsets reversed
  within one cell are kept, as Excel keeps them.
  `Sheet.background` gives the background picture's part.
- VML: `Sheet.legacy_drawing` gives the VML part's bytes and its shapes (note boxes, form
  controls) read by a bounded extractor, since VML is often not well-formed XML: the anchor,
  visibility, cell, style, fill, stroke and shadow. `ReadLimits.max_vml_bytes` bounds it.
- Notes and threaded comments: `Sheet.comments` (cell, author, rich text),
  `Sheet.threaded_comments` (thread, author, date, resolved) and `Workbook.persons`.
- Printing: `Sheet.row_breaks` and `Sheet.column_breaks`, `Sheet.page_setup` (paper, orientation,
  scale and fitting, page numbers, margins, print options, headers and footers), and
  `Sheet.print_area` and `Sheet.print_titles` from the defined names scoped to the sheet by its
  place in `<sheets>` as written (`Sheet.position`: hidden sheets and sheets without a part
  count, as `localSheetId` and `activeTab` count them), each range as written, with the reason
  a part was not usable (`#REF!`, a formula, another sheet's range).
- `Workbook.external_links`: the parts of the workbook's links to other workbooks.
- Rich values: `Workbook.rich_values` gives the rich value behind each value-metadata index (a
  cell's `vm`): a picture placed in a cell as an `ImageValue` (its image part, alternative
  text, origin and sizing as stored; the cell itself caches `#VALUE!`), anything else (data
  types, errors) as a raw `RichValue`.
- Rich text: `Workbook.rich_strings` (runs with their fonts, phonetic guides and their
  properties) and `Sheet.cells(rich=True)`, which gives shared and inline strings their runs
  (`Cell.rich`); `Cell.phonetic` for the `ph` flag.
- Each rule read from Excel's behavior rests on a capture from Excel for Mac, with its probe
  (`CAPTURING.md`), and the tests read workbooks Excel saved.

[Unreleased]: https://github.com/sheetmill/xlio/compare/v0.8.0...HEAD
[0.8.0]: https://github.com/sheetmill/xlio/compare/v0.7.0...v0.8.0
[0.7.0]: https://github.com/sheetmill/xlio/compare/v0.6.0...v0.7.0
[0.6.0]: https://github.com/sheetmill/xlio/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/sheetmill/xlio/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/sheetmill/xlio/compare/v0.3.2...v0.4.0
[0.3.2]: https://github.com/sheetmill/xlio/compare/v0.3.1...v0.3.2
[0.3.1]: https://github.com/sheetmill/xlio/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/sheetmill/xlio/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/sheetmill/xlio/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/sheetmill/xlio/releases/tag/v0.1.0
