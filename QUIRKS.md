# Quirks

Captures and their method are in `CAPTURING.md`.

## Known deviations

Where xlio knowingly writes or reads otherwise than Excel, with the capture that shows Excel's way.
Each says whether it concerns the reader, `patch` or `xlio.edit`. `patch` writes no layouts, sheets
or names, and of formats only a number format merged into an edited cell (`CellEdit.number_format`)
and a calculated column's data format.

### A cell format left unused is kept

In `xlio.edit`; capture `style_apply`, case `restyle`. When cells' formats are changed, a cell
format no cell uses any more stays in `styles.xml`. Excel drops such a record when it saves and
renumbers the later ones, rewriting the `s` of the cells that use them (capture `style_apply`, case
`restyle`); so the record goes at the file's next save in Excel. xlio keeps it because renumbering
would rewrite every sheet that uses a later format, where the edit otherwise touches only the
changed cells; no cell refers to it. The same holds when a row's format replaces a cell's (capture
`layout_apply`, case `row style`) and for the duplicate format a merge gives its cells, once the
merge is undone (case `merge unmerge`).

### Formats a merge needs are numbered when the edit is written

In `xlio.edit`. Excel appends the copy of the top-left cell's format a merge gives its cells when it
merges (capture `layout_apply`, case `merge`); `xlio.edit` appends it when the package is saved or
read back, so a cell format made after the merge in the same edit comes before the copy rather than
after it. The cells take the same formats either way; only the records' numbers differ.

### A conditional format's differential formats are appended, the workbook's kept as numbered

In `xlio.edit`; captures `add_parts`, both platforms, and `windows/add_ops.tsv`. Excel numbers the
whole `dxfs` list again when it saves, its rules' formats last rule first; `xlio.edit` appends the
formats of the rules it adds, last rule first, and leaves those the workbook holds (other rules',
tables') where they are. On a workbook without formats of its own the numbers are Excel's; otherwise
only the numbers differ, every rule keeping its format. Renumbering would rewrite every sheet and
table that refers to one.

### Sheet-level names' titles in `docProps/app.xml` keep the names' order

In `xlio.edit`; capture `name_titles`, both platforms. Excel lists the titles of names scoped to a
sheet sorted by the sheet's name in a Windows-style collation (punctuation before digits before
letters, case ignored, an accented letter beside its base: `_under`, `'1st'`, `a.b`, `'A1'`, `Data`,
...); `xlio.edit` lists them in the workbook's order of its names. The titles are metadata nothing
shows; their text is Excel's.

### A string no cell refers to any more is kept

In `patch`; capture `string_apply`, cases `overwrite last use` and `overwrite with new`. When
`patch` overwrites the last cell that refers to a shared string, the entry stays in
`sharedStrings.xml`; Excel drops it when it saves and renumbers the later ones. Renumbering would
rewrite every sheet; no cell refers to the entry.

### A line break gets no cell format

In `patch`; capture `string_apply`, case `line break`. Excel, given a text with a line break, also
gives the cell a new cell format (`s="1"` there; the case does not record the format's contents).
`patch` keeps such a cell's format, changing it only as `CellEdit.number_format` asks. The break is
written as given (LF), where Excel writes CR LF; both read back as LF.

### A formula rewritten as another formula keeps its place in the calculation chain

In `patch` and `xlio.edit`; capture `windows/calc_chain.tsv`, case `formula again`. Excel's save
moves the rewritten cell's entry to the front of the chain with `l="1"`, takes `l` from the entry
that had it and `s` from a cell that depends on the rewritten one: an order that comes from its own
calculation, which no file holds. xlio keeps every entry as written; the cells' values and formulas
are the same either way.

### Row hints are not recomputed

In `patch` and `xlio.edit`; capture `layout_apply`. A row whose cells change loses its `spans` hint,
as `patch` drops it, and a row added carries none; Excel writes it on every row, as the span of the
row's block of 16 (`windows/sheet_extent.tsv`). A row given a fitted height keeps its
`x14ac:dyDescent`, which Excel sets from the row's largest font. Both attributes are optional.

### Parts and relationships keep their names

In `xlio.edit`; captures `book_apply`, `book_ops`. When sheets are added or moved, Excel's save
renames worksheet parts by their position and renumbers the workbook's relationships and content
types; xlio keeps every part, id and order as written and adds what is new at the end, so parts it
does not change are copied as stored. Excel also makes an added or moved sheet the active one; xlio
changes the active sheet only when asked.

### `Print_Area` for the workbook is refused

In `xlio.edit`; capture `book_apply`, case `name Print_Area`. Excel wrote it as the print area of
sheet One, which was at once the first sheet, the active one and the one the reference named; until
a capture tells those apart, xlio asks for the sheet.

### The font-list cut is not modeled

In the reader; capture `font_cut`: see `CAPTURING.md`, "Platforms".

### A picture's bytes are stored as given

In `xlio.edit`; captures `picture_routes`, `picture_bands`, `picture_edges`. Excel's Insert Picture
dialog marks a picture shown at 220.5 ppi or more for print and stores it resampled to about 220 ppi
(a JPEG or a smaller PNG) where that is smaller than the file given, and BMP and WebP as PNG;
`add_picture` writes the mark only when asked (`cstate`) and stores the bytes it is given, refusing
BMP and WebP (it re-encodes nothing).

### No printer-derived page setup values

In `xlio.edit` (`Sheet.set_page_setup`). Excel writes what it takes from the machine's printer with
any page setup (capture `page_setup`): Excel for Windows its printer's paper size (`paperSize`) and
a printer settings part with its relationship, Excel for Mac resolutions of 0 (`horizontalDpi`,
`verticalDpi`). xlio writes only the properties given (and `orientation`, which Excel always
writes), adds no printer settings part, and keeps such values the sheet holds: they describe a
machine, not the workbook.

### An AutoFilter is written without its revision id, and a values filter's values in the order given

In `xlio.edit` (`Sheet.set_autofilter`). Excel gives a sheet's `autoFilter` an `xr:uid` and writes a
values filter's values in an order of its own (capture `filter_sort`: `High` before `Low`, given
`Low` and `High`); xlio writes no `xr:uid` and keeps the caller's order.

### Freezing a sheet that is frozen or split already replaces its pane

In `xlio.edit` (`Sheet.freeze`). Excel's Freeze Panes on such a sheet keeps the pane it finds
(capture `freeze_ui`: on Windows it unfreezes, on the Mac a split stays as split); `freeze(rows,
columns)` freezes the rows and columns its arguments name, from a sheet scrolled to A1.

### A pivot table's other charts never gain a label marked deleted

In `xlio.edit` (`Sheet.copy_drawings`, `Sheet.move_drawings`). Copying a chart of a pivot table gives
the table's other charts the copy's pivot formats (`pivotFmts`). Excel writes a data label marked
deleted (`dLbl` with `delete`) in those new formats in some charts and not in others, by no rule
found; xlio never writes it. Of the other charts in capture `pivot_chart_moved`, xlio's form matches
9 of 20 on Windows and 18 of 20 on the Mac.

### A pivot cache field of numbers and dates takes its dates' bounds

In `xlio.edit` (`Sheet.refresh_pivot`). Excel writes `minDate` and `maxDate` for such a field that
are no date of its data, the same on both platforms (capture `pivot_refresh`, case `order`:
`1899-12-31T03:45:03` and `1899-12-31T01:30:04` for dates of 2024 and 2025 among numbers), by no
rule found; xlio writes them as for a field of dates alone (the earliest date, and the latest, a day
later when it is a whole day).

### An hour, the decimal separator and a date are a text

In the reader (`read_csv`, `read_fixed_width`) and `convert_text`; captures `region_keys_ends_en`,
`region_keys_ends_de` and `region_keys_ends_es`, and those pasted and opened (`region_paste_ends_*`,
`region_csv_ends_*`), both platforms. Of an hour with its half of the day, the region's decimal
separator and a date (`2 PM. 1/2/2026` in en-US, `2 PM, 1/2/2026` in Spain, `2 PM, 1.2.2026` in
Germany) Excel makes a number that is no date the text means: 95764.27, a day of 2162, in the format
`mm:ss.0`. xlio keeps the text. With another mark that may stand there the same words are the date
and its time, in Excel and here: `2 PM, 1/2/2026` in en-US, `2 PM. 1.2.2026` in Germany.
