# Capturing Excel's behavior

What xlio reads, refuses and writes is checked against what Excel does with the same file:
Excel 16 for Mac, or Excel for Windows where a capture from it is named (see Platforms). Such
behavior is captured from Excel, never written from memory or taken from another program's
output. Captured data lives in `tests/captures/`, the scripts that produce it in
`capture/`, and each test that uses a capture names it.

## Method

1. A script in `capture/` builds small workbooks, each differing from a control in one way (a
   `<v>` rewritten as `nan`, a row moved past the grid).
2. Excel opens each workbook with alerts off and saves a copy (`capture/save_copy.applescript`).
   A file Excel would offer to repair fails to open with error -50 while alerts are off; that
   is recorded as `refused`.
3. The script reads Excel's verdict and the values Excel saved from the copy's XML, and writes a
   TSV with a header naming the suite, the Excel build, the edition and update channel, the
   locale, the date and the method. Some recordings' headers say less, until they are next run:
   those in `tests/captures/drawings/` (what made them is under Test workbooks), and for the
   Mac `chart_additions`, `chart_fill_auto` and `chart_series_color` (no locale), and
   `chart_features`, `chart_template`, `chart_template_series` and `pivot_blocked` (neither
   locale nor date).

### What a saved copy can and cannot show

A copy shows what Excel writes when it saves, which is not always what it holds while the
workbook is open: Excel saves a newer error as `#VALUE!` with a rich value, `#GETTING_DATA` as
`#N/A`, and an error rich value of `errorType` 14 as the number 0, though the open cells show
the errors (`errors_shown`, `csv_errors`). Where a reading could differ, cells are read while
the workbook is open, through AppleScript or the object model (`errors_shown`, `csv_errors`,
`error_kinds`, `live_reads`), and the copy is kept for the record.

These readings still rest on the saved copy alone:

- What Excel draws for attribute values it keeps as written: `textRotation` 181 to 254,
  `zoomScale` outside 10 to 400, theme colors 12 to 98, colors with a tint, an RGB value or an
  index past the palette, `pageSetup` values, print names, a `patternFill` without a type, and
  `defaultColWidth` (`attributes`, `views`, `theme_bound`).
- Sheet views: the active cell set to the selection's first cell when it is not a reference in
  the selection, `activeTab` out of range read as the first sheet, sheet states Excel does not
  write read as visible (`views`).
- A macro sheet whose root is in SpreadsheetML's namespace, read without its columns and cells
  (`macrosheet`).
- Drawing anchors and conditional formats after a repair (`repair`).
- Borders written with `start` and `end`, read as `left` and `right` (`edges`).
- Rich-text run and differential (conditional format) font sizes in twentieths of a point: the
  saved copies keep the largest as 409.55 (`attributes`). Excel's AppleScript dictionary gives a
  font size as a whole number, so `live_reads` confirms only the whole points.

A cell font's size is read cut down to twentieths of a point (12.34 as 12.3, 409.56 as 409.55,
the double nearest 10.2 as 10.2) from Windows captures: `font_sizes` and `font_doubles`
(`capture/font_job.py`), which read each cell's `Font.Size` through the object model while the
workbook was open. It is not yet verified on the Mac, where AppleScript gives only the whole
points; the Mac's saved copies (`edges`) agree with it.

## Steps that need a person

Some behavior shows only to a person: Excel's repair dialog, its notice about macros, and its notice
of default conversions for a `.csv` file, which an AppleScript open does not show (it applies the
default, "Convert"). Such a step opens the file through Launch Services (`open -a "Microsoft
Excel"`) and then exits; it sends Excel nothing more until you have answered the dialog and run its
next step (answering the conversion notice while a script was querying Excel crashed Excel twice, on
16.115). Copy a repair report's text into the next step's `--report`; the script keeps only its
records, without paths.

## Rules for the scripts

- Non-interactive: `display alerts` is turned off and restored on every exit path, including
  errors; otherwise Excel would silently fail to open or repair files afterwards.
- A script refuses to run while Excel has any workbook open, opens only workbooks it creates,
  and closes them without saving unless saving is the point.
- Excel is sandboxed: workbooks are built inside its container
  (`~/Library/Containers/com.microsoft.Excel/Data/Documents/xlio/`), so it opens them without
  asking for access, and are deleted afterwards.
- The edition is stated by the person capturing (`XLIO_EXCEL_EDITION`, or
  `capture/build/excel_edition.txt`), since the build number alone does not say which features
  Excel has (`capture/edition.py`).
- Floats are written into workbooks as their shortest exact text (`repr`).
- One capture at a time, and none while a test or a run feeds crafted input to the reader (the
  memory watchdog would compete with Excel).
- Every script under `capture/` takes an explicit action (`capture/cli.py`, parsed with
  `argparse`): run without one it prints its usage and fails, so none drives Excel by default;
  `--help` lists the actions.

## Captures

| capture | script | what it records |
|---|---|---|
| `package` | `capture/package_probe.py` | archives, DTDs and sizes no column, row or font can have: whether Excel opens the file, and the widths, heights and font size it reads |
| `value_forms` | `capture/value_probe.py` | number forms Excel never writes in a `<v>` (`nan`, `INF`, `1e400`, `+5`, ` 5`, a subnormal), and rows and columns off the grid: whether Excel opens the file, and the value it reads |
| `errors` | `capture/errors_probe.py` | each error code written plainly in a `<v>` (as a constant and as a formula's cached value), `#VALUE!` with a rich value of each `errorType` 0 to 20, and formulas returning the newer errors: whether Excel opens the file, and the error it reads (`ERROR.TYPE`, `VALUETOTEXT`) and writes |
| `errors_stale` | `capture/errors_probe.py stale` | a formula cell whose `vm` leads to an error rich value (`#CALC!`) while its `<v>` caches 5, TRUE, text or another error, planted in a file Excel saved: the error Excel shows and saves |
| `errors_shown` | `capture/errors_shown.py` | the `errors` suite's control, `errorType` 8, 13 and 14: what A1:E1 show while the workbook is open (string values, value classes), what Excel saves in A1, and what the saved copy shows when opened again |
| `csv_errors` | `capture/csv_errors.py mac`, and its Windows job (`write`, `read`) | every newer error code, `#GETTING_DATA`, `#EXTERNAL!`, two lowercase forms and two older codes as CSV fields, quoted and bare: what each cell shows while the workbook is open (text, value, `ERROR.TYPE`, `ISERROR`) and what Excel's saved copy holds |
| `errors_saved` | `capture/errors_saved.py` | `csv_errors`' quoted file saved by Excel as an .xlsx copy, then that copy opened: what each cell shows while open (text, value, `ERROR.TYPE`, `ISERROR`), beside the rich value the copy holds (`#PYTHON!` as `errorType` 18, `subType` 1) |
| `error_kinds` | `capture/error_kinds.py mac`, and its Windows job (`write`, `read`) | an error rich value of every `errorType` 0 to 25 (`subType` 0, 1 and those Excel writes; the structures Excel writes for `#UNKNOWN!` and `#PYTHON!`), every code written as text in a `<v>`, and `csv_errors`' fields: the text A1 and `=A1` show while the workbook is open, `ERROR.TYPE` of each, `ISERROR`, `VALUETOTEXT`, and on Windows A1's `Value2` |
| `fixed_width` | `capture/fixed_width.py mac`, and its Windows job (`write`, `read`) | `.txt` files opened as fixed-width text by AppleScript's `open text file` (`data type fixed width`, the form of `Workbooks.OpenText` with `xlFixedWidth`), each with its column breaks and types (`field info`): the forms a CSV field converts under a General and a Text column, spaces at field edges, short, empty and long lines, a skipped column, date orders, a first break past 0, breaks out of order, and characters of more than one byte around a break; every cell read while open (text shown, the class of the value, formula, number format), in a macOS virtual machine |
| `font_cut` | `capture/font_cut.py mac`, and its Windows job (`write`, `read`) | two workbooks of 1,100 fonts (font 0 Calibri 11, the rest Arial 28, alike or each its own color), a row per probed font (0, 1, 990, 997 to 1,001, 1,050, 1,099) with no height given: each row's height as Excel fits it on opening, and the font name it reports, read while open, in a macOS virtual machine |
| `rich_write` | `capture/rich_write.py mac`, and its Windows job (`write`, `read`) | workbooks `xlio.patch` wrote errors into as rich values (a file without rich values given every pair it writes so, beside `=ERROR.TYPE` of each; `handmade.xlsx`, a picture in a cell; a file with an `_error` record; a dynamic array): whether Excel opens each without a repair, and each listed cell's text while open, in a macOS virtual machine |
| `recalc_marks` | `capture/recalc_marks.py mac`, and its Windows job (`write`, `read`) | a dynamic array `xlio.patch` wrote blocked by a cell, with a dependent, marked by `recalculate=` or not, cached as a rich `#SPILL!` or a plain `#VALUE!`, with the generated base's `calcId` or Excel's: each cell's text on opening, after the blocking cell is cleared, and after calculating, in a macOS virtual machine |
| `cf_ext_twice` | `capture/cf_ext_twice.py mac`, and its Windows job (`write`, `read`) | a sheet with two `<ext>` under the conditional-formatting extension's URI (the second with a rule, or empty), and a control with one: whether Excel opens each, in a macOS virtual machine |
| `group_place` | `capture/group_place.py mac`, and its Windows job (`write`, `read`) | a group of two pictures beside a reference picture, under each anchor kind (the plain form, the group's `a:xfrm` its anchor's box; child coordinates of another origin and scale, the group's `a:xfrm` half its anchor, a child past the child extent, a zero `chExt`, a nested group, `flipH`, `flipV`, `rot` 90°, a hidden child): where each is drawn at zoom 100, measured on the screen, in a macOS virtual machine |
| `style_apply` | `capture/style_apply.py mac` | formats applied through AppleScript to cells of a base workbook Excel saved (`tests/files/excel/style_base.xlsx`): number formats new, twice, built-in and already held; bold; font color and size; fills new and already held; a bottom border; centered; unlocked; all at once; two cells; a cell already formatted: every record of the saved `styles.xml` and the cells' `s`, in a macOS virtual machine. On Windows (`capture/style_apply.py write`, `read`; `windows/style_apply.tsv`) the same cases through the job format's `format`: every case changes the same records from the saved base as on the Mac |
| `book_apply` | `capture/book_apply.py mac` | statements run through AppleScript on `tests/files/excel/book_base.xlsx` (sheets One, Two, Three; names for the workbook and for sheets; a print area): worksheets added at the end, the beginning, named, twice and after the first sheet; sheets moved, hidden, very hidden, shown again; the active sheet hidden; tab colors; another sheet activated; names added, changed and deleted, and 26 names Excel's rules may refuse: the saved workbook part's views, sheets and names, each sheet's `sheetPr` and `sheetViews`, new worksheet parts, the relationships, content types, app properties and part names, in a macOS virtual machine. The name meant for a formula, `Sum3`, was refused because it reads as a cell (column SUM, row 3), on both platforms (`book_ops`), so what Excel writes for a name referring to a formula is not captured. On Windows (`capture/book_apply.py write`, `read`; `windows/book_apply.tsv`) the job format makes only the activations (`view`): the same records as on the Mac but the window's place and size. The cases that add, move, hide, color and select sheets and define names run on both platforms in `book_ops` |
| `book_ops` | `capture/book_ops.py mac` | the Mac twin of the Windows job `book_ops`, statements run through AppleScript on `tests/files/excel/book_base.xlsx` and on two bases the script builds (a first sheet with taller default rows; sheets `Sheet1` and `Sheet3`): worksheets added at a place and with none, after the active sheet, with a default name; sheets moved, the active one and another; hidden, very hidden, shown, the last visible one; tab colors set, removed and themed; names added, changed, deleted and refused: recorded as for `book_apply`, in a macOS virtual machine |
| `string_apply` | `capture/string_apply.py mac` | values set through AppleScript on `tests/files/excel/string_base.xlsx` (a text twice, a rich text, a text with a leading space, a number, another text): new text once and twice, a text the part holds in its case and in another, the rich text's plain twin, the last use and one of two uses of a string overwritten by a number, a string overwritten by a new text, leading space, a line break, characters XML escapes: the saved shared strings (`count`, `uniqueCount`, each `<si>`), the cells and the part's links, in a macOS virtual machine. Not on Windows: the job format's `write` was not used here |
| `style_more` | `capture/style_more.py mac` | the rest of the Format Cells changes, on B2 of `tests/files/excel/style_base.xlsx` (not saved again): a font name, double and single underline, strikethrough, superscript and subscript, a theme color with and without a tint, patterns with and without colors, diagonal borders, a colored border, top alignment, shrink to fit, an indent, a hidden formula: the saved `styles.xml`'s records and the cells' `s`, in a macOS virtual machine. Excel refused the rotations (45, -45 and vertical text) through AppleScript. On Windows (`capture/style_more.py write`, `read`; `windows/style_more.tsv`) the same cases, the same records as on the Mac, and besides them: rotations of 0, ±1, ±45, ±89, ±90 degrees and vertical text, the accounting underlines, a negative tint, theme colors on a fill and a border, and palette and automatic colors on a font, a fill, a pattern and a border |
| `entry_keys`, `entry_paste` | `capture/text_entry.py mac keys`, `mac paste` | some 155 texts (numbers, currency, percentages, fractions, dates, times, logicals, errors, formulas, texts with an apostrophe, a line break or quotes) entered into a new workbook in Excel for Mac, each in a column formatted General, Text, `0.00`, the built-in short date (set as `m/d/yy`, the code it shows on the Mac) or `0%`: typed by keystrokes in edit mode, or pasted outside it, through System Events in a macOS virtual machine; per input, the saved copy's cell (type, value, formula, number format, quote prefix, wrapping, cells filled). On Windows (`capture/text_entry.py write`, `read`; `windows/entry_keys.tsv`, `entry_keys_currency.tsv`, `entry_script.tsv`, `entry_paste.tsv`) the same inputs typed, assigned as `Range.Formula2` and pasted, with the job's own readings of each cell; the platforms agree but for the inputs `tests/test_text_entry.py` lists |
| `spill_text` | `capture/spill_text.py mac` | XlsxWriter's workbook of array formulas filling text (dynamic arrays of a literal array, `SEQUENCE` joined with text, a mix with a number, a boolean and an error, text the shared strings hold; a legacy array over three cells) opened by Excel, computed and saved as a copy: the cells as written and the shared strings, in a macOS virtual machine. On Windows (`capture/spill_text.py write`, `read`; `windows/spill_text.tsv`) the same workbook opened and saved: the same records. Every filled text is `t="str"`, the shared strings untouched |
| `layout_apply` | `capture/layout_apply.py mac` | changes applied through AppleScript to `tests/files/excel/style_base.xlsx`: a bold column or row, with cells or without; column widths; hidden columns and rows, and widths or heights of 0; a row height; a larger font left for Excel to fit its row; a merge, and a merge undone: the saved sheet's `sheetFormatPr`, `cols`, row tags, cells of A1:E6 and `mergeCells`, and `styles.xml`'s records, in a macOS virtual machine. On Windows (`capture/layout_apply.py write`, `read`; `windows/layout_apply.tsv`) the widths and heights, 0 included, through the job format's `set_size`: written as on the Mac but for the width's padding (20 characters stored as 20.7109375, against 20.83203125 on the Mac) and Calibri 11's `x14ac:dyDescent` (0.25, against 0.2). A second job (`ops-write`, `ops-read`; `windows/layout_ops.tsv`) formats whole columns and rows, hides them, and merges and unmerges cells: each case changes the same records as on the Mac, but for Calibri 11's descent and the width a new `<col>` takes (each platform's saved `defaultColWidth`) |
| `col_spans` | `capture/col_spans.py mac` | on `tests/files/excel/spans_base.xlsx` (columns B:F in one `<col>`, saved once by Excel for Windows): one column inside the span changed (width, hidden, bold), changed and set back, the next column given the span's width, a column fitted, the font of a cell in a row the sheet lacks enlarged, with a value and without, and such a row hidden: read as `layout_apply` reads its saves, in a macOS virtual machine. On Windows (`capture/col_spans.py write`, `read`; `windows/col_spans.tsv`) the same cases through the job format: the same records but each platform's width padding (the Mac measures the base's widths again at its save, so its set-back and neighbor columns do not join) and the descent a row of 24-point text takes (0.5 on Windows, 0.35 on the Mac) |
| `sheet_format` | `capture/sheet_format.py mac` | a sheet's standard width (Format > Default Width) set through AppleScript to 12.5, 10.7 and 0 on `tests/files/excel/extent_calibri11.xlsx` and to 12.5 on `tests/files/excel/spans_base.xlsx`: read as `layout_apply` reads its saves, in a macOS virtual machine; Excel changes only `defaultColWidth` |
| `live_reads` | `capture/live_reads.py` | cases of `edges`, `attributes`, `outline` and `value_forms` read while the workbook is open, through AppleScript: font sizes (cell, run, conditional format; `GET.CELL(19)` attempted as a second read of the cell's, which failed), outline levels past 7, rows and columns with attribute values Excel never writes, a subnormal `<v>` |
| `font_sizes` (Windows only) | `capture/font_job.py` (`write`, `read`), a job run on Excel for Windows | `edges`' workbook with its font's size rewritten (sizes near 10 and 12 between twentieths of a point, and 409 to 410): A1's `Font.Size` read through the object model while the workbook is open, and the size Excel's saved copy writes |
| `font_doubles` (Windows only) | `capture/font_job.py` (`write`, `read` with `font_doubles`), a job run on Excel for Windows | the same workbook with its font's size written as the 17 significant digits of doubles just below a twentieth of a point, their short text, and texts of other doubles just below 10.2: A1's `Font.Size` read while the workbook is open, and the size the saved copy writes |
| `style_remove` (Windows only) | `capture/style_remove.py` (`write`, `read`), a job run on Excel for Windows | formats taken away from B2 of `tests/files/excel/style_base.xlsx` after being set on B2:B3 (underline, superscript, bold, italic, strikethrough, wrap, shrink, protection, a fill, a rotation, an indent, an alignment), each alignment and protection default set on a cell without a format, and an automatic color behind a solid fill: every record of the saved `styles.xml` and the cells' `s` |
| `sheet_extent` (Windows only) | `capture/sheet_extent.py` (`bases`, `keep`, `write`, `read`), jobs run on Excel for Windows | three bases with numbers in B2:D4 and a default font of Calibri 11, Aptos Narrow 11 or Aptos Narrow 12, saved once by Excel (`tests/files/excel/extent_*.xlsx`); on them, cells added past the range, above and left of it, inside it and in a row, the last column, the last row and every cell cleared, a cell given only a format and a row only a height: the worksheet's root, `dimension`, `sheetFormatPr` and each row's tag and cells |
| `style_builtin` (Windows only) | `capture/style_builtin.py` (`write`, `read`), a job run on Excel for Windows | B2 of `tests/files/excel/style_base.xlsx` given each built-in date and time format (ids 14 to 22 and 45 to 47) and each currency, number and accounting format that depends on the locale (5 to 8, 37 to 44) by the code Excel for en-US shows for it (5 to 8 and 41 to 44 written with a `numFmt` record of that code, in id order), and ECMA-376's code for 47 (`mmss.0`, which Excel takes as a custom code): every record of the saved `styles.xml` and the cells' `s` |
| `calc_chain` (Windows only) | `capture/calc_chain.py` (`bases`, `keep`, `write`, `read`), jobs run on Excel for Windows | a base with formulas on two sheets saved once by Excel with its calculation chain (`tests/files/excel/chain_base.xlsx`); on it, a formula overwritten by a number, cleared, rewritten as another formula, the first formula of the second sheet, every formula of that sheet and every formula removed: each entry of `calcChain.xml` in order, or its absence, and whether the relationships and content types name it |
| `quote_prefix` (Windows only) | `capture/quote_prefix.py` (`write`, `read`), a job run on Excel for Windows | texts assigned with a leading apostrophe (a formula's, a number's, plain text) to B2 of `tests/files/excel/style_base.xlsx`, to A3 (a fill) and to two cells, and a text without one assigned over such a cell: every record of the saved `styles.xml` and the cells' `s` |
| `views` | `capture/views_probe.py` | `activeCell` values Excel does not write, selections for absent panes, zoom, `activeTab` and sheet `state` out of range, head records after `sheetData`: whether Excel opens the file, and the view it saves |
| `attributes` | `capture/attributes_probe.py` | flags that are not booleans, sizes that are not numbers, indexes past their tables, colors, rotations and font sizes out of range, page setup values, absent margins, print names: whether Excel opens the file, and what it saves |
| `theme_bound` | `capture/theme_probe.py` | the theme color index past which Excel refuses a file, bisected |
| `text` | `capture/text_probe.py` | `.csv` files opened through File > Open's defaults (AppleScript): every cell of the copy with its type, value and number format, the sheet name and the standard font, for conversions (quoted and bare), encodings and structure |
| `text_launch_*` | `capture/text_probe.py launch-open`, `launch CHOICE` | three of those files opened as a person opens them (Launch Services), Excel's notice of default conversions answered by the person (`convert`, `dont`, or `none` when it did not appear) |
| `strings`, `strings_cached` | `capture/strings_probe.py` | escaped surrogates (a pair, lone halves, the pair reversed or in lowercase hex) in a shared string, an inline string and a formula's cached text, and `t="str"` cells with an empty value and no formula: the text Excel writes back and what `LEN`, `UNICODE`, `ISTEXT` and `ISBLANK` give for it |
| `macrosheet` | `capture/macrosheet_probe.py` | Excel 4.0 macro sheets (in an `.xlsm` and an `.xlsx`, international, with another root element) opened by a person, Excel's macro notice answered: what the `.xlsm` copy keeps |
| `outline` | `capture/outline_probe.py` | outline levels past 7, negative or not integers, on a row, a column and the sheet's `sheetFormatPr`: whether Excel opens the file, and the levels it saves |
| `edges` | `capture/edges_probe.py` | column widths from 1e30 to 1e308 and negative, `baseColWidth` from 9 to 255, the Normal font's size from 409 to 410, `start` and `end` beside `left` and `right` in both orders, a `<t>` before, after or around rich-text runs: whether Excel opens the file, the widths and size it reports, and what it saves |
| `csv_open` | `capture/csv_job.py mac` | the `.csv` files of the job `capture/csv_job.py` writes (bytes 0x80 to 0xFF without a byte order mark, each byte order mark, currency signs, file names with brackets, two-digit years, broken formulas, limits), opened in Excel for Mac in a macOS virtual machine and saved as a copy: the Mac twin of the Windows job, paired with it row by row; the bracket names are not read (Excel renames the workbook, which AppleScript cannot address; `text_extra` holds that reading) |
| `text_extra` | `capture/text_extra_probe.py` | `.csv` files with two-digit years, and file names that make sheet names Excel would not take (long, reserved characters, `History`): the cells and the sheet's name |
| `text_forms` | `capture/text_extra_probe.py forms` | `.csv` fields that look like formulas Excel may not parse, every newer error code, and fractions with longer denominators: the cells Excel makes |
| `text_limits` | `capture/text_extra_probe.py limits-open`, `limits-save` | `.csv` files past Excel's limits (a field of 32,767 characters and more, 1,048,577 rows, 16,385 columns), opened by a person: what the copy keeps, and the dialog Excel shows |
| `repair` | `capture/repair_probe.py` | reversed drawing anchors and invalid conditional formats opened by a person, Excel's repair answered Yes: what the repaired workbook keeps, and the repair report's records |
| `add_ops` | `capture/add_ops.py write`, `read` | Windows only: hyperlinks, tables, conditional formats and data validation added by the object model (the job format's `add_hyperlink`, `add_table`, `add_conditional_format`, `add_data_validation`) to a base XlsxWriter builds: the parts Excel writes for each |
| `cell_styles` | `capture/cell_styles.py mac`, `write`, `read` | named cell styles applied by Home > Cell Styles and a link that applies the Hyperlink style, on both platforms, to `tests/files/excel/style_base.xlsx`: the style records Excel adds and the cells' formats |
| `cell_style_defs` | `capture/cell_style_defs.py mac`, `write`, `read` | each built-in cell style applied by `cell_styles`' routes, one per case, on three bases, both platforms: the records Excel adds for it |
| `cell_style_more` | `capture/cell_style_more.py mac`, `write`, `read` | built-in cell styles applied by the object model, and on a workbook Excel for Mac made in the Aptos theme (`tests/files/excel/aptos_base.xlsx`), both platforms |
| `cf_ui` | `capture/cf_ui.py mac`, `write`, `read` | a conditional format added by the New Rule dialog beside the sheet's, as a person adds one (Windows by the job format's `press_keys`, the Mac by System Events): where Excel puts the rule and its priority |
| `clear_threads` | `capture/clear_ops.py mac-threads` | threaded comments cleared from a range on the Mac, from a base Excel saved: the parts Excel keeps and removes (the other clear cases are `clear_ops`') |
| `dv_clear` | `capture/dv_clear.py mac`, `write`, `read` | Data Validation's Clear All over ranges that cut a sheet's rules, both platforms: the rules Excel keeps, with their ranges |
| `picture_add` | `capture/picture_add.py mac` | PNG, GIF, BMP, JPEG and TIFF pictures inserted by Excel for Mac's Insert Picture dialog and by AppleScript's `make new picture`: the drawing part, its relationships, content types and media; Windows' twin `windows/picture_add.tsv` by `capture/picture_win.py` |
| `picture_types` | `capture/picture_types.py mac` | SVG, EMF, WMF and WebP pictures by `picture_add`'s routes on the Mac: what Excel stores for each (an SVG's PNG fallback, a WebP stored as PNG) |
| `picture_dpi` | `capture/picture_dpi.py mac`, `write`, `read` | pictures of given resolutions (JFIF, EXIF, PNG `pHYs`) and an EMF by its frame, inserted by the dialog on both platforms: each picture's size and print mark |
| `picture_routes` | `capture/picture_routes.py mac`, `write`, `read` | 200 x 100 px pictures at 96, 219, 220 and 300 dpi by both routes on both platforms: size, print mark (`cstate`) and the bytes Excel stores |
| `picture_marks` | `capture/picture_marks.py mac`, `write`, `read` | pictures inside the resolutions where the dialog starts marking and re-encoding, both platforms |
| `picture_bands` | `capture/picture_bands.py mac`, `write`, `read` | pictures inside those bands at several pixel sizes, one axis or the other over the band, high- and low-quality JPEGs and a one-color PNG, both platforms: the shown resolution decides the mark; a marked picture is stored resampled only where smaller |
| `picture_edges` | `capture/picture_edges.py mac`, `write`, `read` | PNGs shown at 220.32 to 221.04 ppi: Excel marks one shown at 220.5 ppi or more, both platforms |
| `sparkline_add` | `capture/sparkline_add.py mac`, `write`, `read` | line, column and win/loss sparklines inserted by the Create Sparklines dialog, both platforms: the sheet's sparkline groups as Excel writes them |
| `table_ui` | `capture/table_ui.py mac` | Excel for Mac's Create Table dialog with "My table has headers" unchecked, four cases: the header row Excel inserts and the table's style |
| `table_convert` | `capture/table_convert.py mac`, `write`, `read` | tables converted to a range by Table Design's Convert to Range, both platforms (and the Mac's `convert to range`): the cells' formats Excel writes |
| `table_calc` | `capture/table_calc.py mac`, `write`, `read` | formulas typed into a table column, the column cleared, both platforms: the table part's `calculatedColumnFormula` and `dataDxfId` |
| `table_dxf` | `capture/table_dxf.py mac`, `write`, `read` | the typed cell and the column's cells in different number formats, both platforms: the column's data format is the typed cell's; filled cells without a format take it |
| `table_grow` | `capture/table_grow.py mac`, `write`, `read` | a row typed below a table whose calculated column `xlio.patch` wrote, both platforms: Excel opens the file and fills the row |
| `dxf_ids` | `capture/dxf_ids.py mac`, `write`, `read` | number formats in differential formats, by a calculated column (both platforms) and a conditional format (Windows): the id and code Excel gives each |
| `dxf_ids_rest` | `capture/dxf_ids_rest.py mac`, `write`, `read` | the other built-in number formats in a calculated column's differential format, both platforms |
| `name_titles` | `capture/name_titles.py mac`, `write`, `read` | sheets whose names a formula would quote or leave plain, each with a name scoped to it, opened and saved by Excel on both platforms: each title Excel writes for the names in `docProps/app.xml` |
| `pivot_load` | `capture/pivot_load.py base-write`, `base-read`, `mac`, `write`, `read` | a pivot table Excel built (`pivot_base`, Windows), its cache stale or marked `refreshOnLoad`, parts of its definition removed, opened on both platforms: whether Excel refreshes it on opening, and what it saves; one file per case run alone (`pivot_load_<case>`), and on Windows `pivot_load_quiet` |
| `pivot_shown` | `capture/pivot_load.py mac-shown`, `shown-write`, `shown-read` | cases of `pivot_load` opened as a double-click opens them (Mac) or with alerts on (Windows): whether Excel shows anything; one file per case (`pivot_shown_<case>`) |
| `freeze`, `freeze_ui` | `capture/freeze.py mac`, `write`, `read`; `ui-mac`, `ui-write`, `ui-read` | panes frozen and unfrozen from a sheet scrolled to A1, by the object model's split and freeze (`freeze`: the Mac writes `frozenSplit`) and by View > Freeze Panes (`freeze_ui`: `frozen`), both platforms: the sheet's views |
| `reply_add` | `capture/reply_add.py write`, `read` | replies added to threaded comments through the object model (one, two, to a stored thread, beside a later thread, to a thread xlio wrote), Windows: the threads, the placeholder notes and the persons |
| `pivot_read` | `capture/pivot_read.py write`, `read`, `mac` | four pivot tables Excel built from one range (rows and columns; two row and two data fields; a page field; a count) and `GETPIVOTDATA` formulas on them, Windows, and Windows' copy recalculated on the Mac: the parts, the cells and each formula's value |
| `protect` | `capture/protect.py mac`, `write`, `read` | sheets protected through Review > Protect Sheet by keys (Windows) and the object model (both platforms), with and without a password and with actions allowed, a workbook's structure protected, and sheets holding the legacy or an iterated SHA-512 hash unprotected: the protection elements and the hashes Excel takes |
| `outline_group` | `capture/outline_group.py mac`, `write`, `read` | rows, nested rows and columns grouped by Data > Group and collapsed by Hide Detail (keys on Windows, keys and the Data menu on the Mac), also with summary rows above, both platforms: the lines' outline levels, the collapsed marks and the sheet's levels |
| `page_setup` | `capture/page_setup.py mac`, `write`, `read` | one group of page setup properties per case set through the object model, both platforms (the Mac's AppleScript sets no orientation, paper size or automatic page count): the page setup elements and whether a printer settings part is added |
| `filter_sort` | `capture/filter_sort.py mac`, `write`, `read` | a list filtered through the object model (drop-downs, comparisons, values, top two, above average, two columns) and sorted, alone and while filtered, both platforms (the Mac's AppleScript takes no values or top filter): `autoFilter`, `sortState`, the `_FilterDatabase` name and the rows hidden |
| `line_reset` | `capture/line_reset.py mac`, `write`, `read` | whole columns and rows with widths, heights, formats and an outline level of their own, cut and pasted elsewhere, both platforms: what Excel leaves of the lines cut and writes for those pasted to |
| `line_thick` | `capture/line_thick.py write`, `read`, `mac` | the cell style Heading 1 (a thick bottom border) given to a whole row, a whole column, and a row then given Normal, on both platforms: the `col` elements, rows 1 to 10 and `sheetFormatPr`, where Excel marks rows and the sheet `thickTop` and `thickBot` |
| `copies` | `capture/copies.py mac`, `write`, `read` | a range holding a whole table (a calculated column, a totals row), part of a table, a note, a threaded comment, a picture and a text box, copied on its sheet, to another, twice and in part, by keys and by the object model, both platforms: every sheet's formulas and table, comments, threaded comments, VML and drawing parts, the persons, the differential formats and the package's parts |
| `filter_off` | `capture/filter_off.py mac`, `write`, `read` | a list's filter removed by keys (Ctrl+Shift+L, Command+Shift+F) and by the object model (the Mac's AppleScript leaves the filter on), the drop-downs alone removed by keys, and blanks alone filtered, both platforms: recorded as `filter_sort` |
| `pivot_refresh` | `capture/pivot_refresh.py write`, `read`, `mac` | pivot tables Excel for Windows built (rows and columns; two data fields; mixed item types; sums and counts over text, blanks and errors; a shrinking and a growing table; dates with number formats; two row fields; two column fields; two refreshes in turn), kept before the refresh in `tests/files/pivot_refresh/`, their source changed and the table refreshed, on Windows by the object model and on the Mac by AppleScript on the same kept workbooks: the cache definition, records, table part and the sheet's cells with their formats |
| `pivot_spill` | `capture/pivot_spill.py write`, `read`, `mac` | pivot tables a refresh would grow over a value (a column further, a row further, both), as `pivot_refresh` builds, keeps and refreshes them: what it records, each cell's `vm`, and the metadata and rich value parts |
| `filter_color` | `capture/filter_color.py write`, `read` | a list filtered by cell color, by the same fill on two columns, by font color, and by a fill and a font color, through the object model, Windows only (Excel for Mac's AppleScript filters by no color): as `filter_sort` records, and the `dxfs` |
| `note_copy` | `capture/note_copy.py mac`, `write`, `read` | five notes with boxes at offsets from 0 to 63 pixels and of several sizes, copied by the object model to the same sheet and to another, both platforms: every sheet's VML part (where Excel places a copied note's box) |
| `pivot_create` | `capture/pivot_create.py write`, `read` | pivot tables made by the object model (without a name; two from one range; dates on the rows) and an empty one by keys through the Insert > PivotTable dialog, Windows only (Excel for Mac's AppleScript makes no pivot table): the workbook's sheets, `pivotCaches` and relationships, the content types, and every pivot part |
| `pivot_build` | `capture/pivot_build.py write`, `read`, `mac` | pivot tables built by the object model beside one value (below the table in a column it covers, above it, to the right in its header row, far off), a count of a field with a number format, Windows only; and tables Excel built (capture `pivot_refresh`, cases `basic` and `nest`) flagged `outline="1" outlineData="1"` and refreshed after their source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells |
| `pivot_totals` | `capture/pivot_totals.py write`, `read`, `mac` | tables Excel built (capture `pivot_refresh`, cases `basic`, `nest`, `nestcol`) with an outer field's subtotals off or at the bottom, or the grand totals for rows, columns or both off, refreshed after their source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells |
| `pivot_source` | `capture/pivot_source.py write`, `read`, `mac` | the table Excel built (capture `pivot_refresh`, case `basic`) with its source range made a table or a defined name and its cache's source that name, refreshed after the source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells |
| `pivot_combos` | `capture/pivot_combos.py write`, `read`, `mac` | pivot tables Excel for Windows built (two row fields with a column field; two data fields with a column field; two row fields with two data fields; all three), kept before the refresh in `tests/files/pivot_combos/`, their source changed and the table refreshed, on Windows by the object model and on the Mac by AppleScript on the same kept workbooks: the pivot parts and sheet `Pivot`'s cells |
| `pivot_tabular` | `capture/pivot_tabular.py write`, `read`, `mac` | tables Excel built (captures `pivot_refresh`, cases `basic`, `nest`, `nestcol`, `agg`, and `pivot_combos`, cases `nest_col`, `nest_values`) shown in tabular form, refreshed after their source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells |
| `pivot_formats` | `capture/pivot_formats.py write`, `read`, `mac` | differential fills of a pivot table's own formats (no fill, alone, after a red one and on one label; a solid fill giving both colors) written into a pivot table Excel built (`tests/files/pivot_formats/base.xlsx`), refreshed after its source changed, on both platforms: sheet `Pivot`'s cells with their formats resolved |
| `pivot_formats_pages` | `capture/pivot_formats_pages.py write`, `read`, `mac` | format records of the shapes `pivot_formats` covers written into tables Excel built with page fields (capture `pivot_pages`, cases `page_col`, `pages`), refreshed after their source changed, on both platforms: sheet `Pivot`'s cells with their formats resolved |
| `pivot_formats_styles` | `capture/pivot_formats_styles.py write`, `read`, `mac` | differential formats of a pivot table's own formats setting borders (four sides, one, bare sides, one after another) or a horizontal alignment, alone or with a font, number format and border, written into a pivot table Excel built (compact or tabular), refreshed after its source changed, on both platforms: sheet `Pivot`'s cells with their formats and borders resolved |
| `pivot_layouts_build` | `capture/pivot_layouts.py build-write`, `build-read` | pivot tables Excel builds (Region on the rows and Channel on the columns; Region, or Region and Product, on the rows with two data fields), kept as `tests/files/pivot_layouts/<build>.built.xlsx`, then refreshed (Windows only: the Mac builds no pivot table by script) |
| `pivot_layouts` | `capture/pivot_layouts.py write`, `read`, `mac` | the kept builds as built, Region taken off the rows, in tabular form, with the values on the rows, and with format records on the values field, refreshed after their source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells, resolved |
| `pivot_shapes` | `capture/pivot_shapes.py write`, `read`, `mac` | tables Excel built, changed as its settings write them and refreshed after their source changed, on both platforms: a page field with several items chosen (items leaving, the flag without hidden items, hidden items without it), tables without row or column fields (data fields only, page fields only, nothing), format records on the grand column of a tabular table with its values on the rows, the values on the rows under two row fields in compact form: the pivot parts and sheet `Pivot`'s cells, resolved |
| `pivot_options` | `capture/pivot_options.py write`, `read`, `mac` | tables Excel built (`tests/files/pivot_options/`), changed as its settings write them and refreshed, on both platforms: data fields shown as another value (every Show Values As form, base fields and items, previous and next), fields subtotaled by one function or several (outer and inner fields, on rows and on columns, beside the automatic subtotal), subtotals below their groups, fields sorted by a data field's values (at a column item too, with ties): the pivot parts and sheet `Pivot`'s cells, resolved |
| `pivot_values_first` | `capture/pivot_values_first.py write`, `read`, `mac` | tables Excel built (capture `pivot_combos`) with the values field moved before their column field, compact and in tabular form, refreshed after their source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells, resolved |
| `pivot_tabular_functions` | `capture/pivot_tabular_functions.py write`, `read`, `mac` | tables of capture `pivot_options` in tabular form, their fields subtotaled by one function or several (outer and innermost fields), refreshed, on both platforms: the pivot parts and sheet `Pivot`'s cells, resolved |
| `pivot_page_formats` | `capture/pivot_page_formats.py write`, `read`, `mac` | format records on a table's page field (button, item cell, page references as conditions, both kinds, a grand row carrying the page field, subtotal flags), and a chosen page item that leaves the data, on a table Excel built (capture `pivot_pages`, case `page_col`), refreshed after its source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells, resolved |
| `pivot_tabular_formats` | `capture/pivot_tabular_formats.py write`, `read`, `mac` | tables in tabular form whose rows hold dates (a custom format, built-in 14, none on the field) or numbers with a number format, alone, under text and above it (made by `add_pivot_table`, as Excel builds them), refreshed after their source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells |
| `pivot_fields` | `capture/pivot_fields.py write`, `read`, `mac` | tables Excel built (capture `pivot_refresh`, cases `basic` and `nest`) with a row or column field sorted by its items, or the data field summarized by average, max or min, refreshed after their source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells |
| `pivot_pages` | `capture/pivot_pages.py write`, `read`, `mac` | pivot tables Excel for Windows built with page fields, every item shown (one with a row field; with a column field; two; with two data fields), kept before the refresh in `tests/files/pivot_pages/`, their source changed and the table refreshed, on Windows by the object model and on the Mac by AppleScript on the same kept workbooks: the pivot parts and sheet `Pivot`'s cells |
| `pivot_filters` | `capture/pivot_filters.py write`, `read`, `mac` | tables Excel built (captures `pivot_refresh`, cases `basic` and `nest`, and `pivot_pages`, case `page`) with an item of a row, column or inner row field hidden, or the page field showing one item, refreshed after their source changed, on both platforms: the pivot parts and sheet `Pivot`'s cells |
| `pivot_widths` | `capture/pivot_widths.py write`, `read`, `mac` | which cells Excel measures fitting a pivot table's columns: a build under a long text in one of its columns (Windows), refreshes with a long text above the table and with the table two columns narrower (both platforms): sheet `Pivot`'s `<cols>` and the table's location |
| `pivot_fit` | `capture/pivot_fit.py write`, `read`, `mac` | the columns Excel fits to a pivot table with longer labels, other styles (Medium 9, Dark 2, Light 1), headers off and in tabular form, refreshed on both platforms, and one built on Windows: sheet `Pivot`'s `<cols>`, the table's location and style |
| `pivot_shared` | `capture/pivot_shared.py write`, `read`, `mac` | two pivot tables on one cache (the table Excel built in capture `pivot_refresh`, case `basic`, and a second one pointed at its cache), one of them refreshed after the source changed, on both platforms: every pivot part and sheet `Pivot`'s cells |
| `pivot_functions` | `capture/pivot_functions.py write`, `read`, `mac` | pivot tables Excel for Windows built with data fields summarized by average, max and min, kept before the refresh in `tests/files/pivot_functions/`, their source changed and the table refreshed, on Windows by the object model and on the Mac by AppleScript on the same kept workbooks: the pivot parts and sheet `Pivot`'s cells |
| `pivot_group` | `capture/pivot_group.py mac`, `write`, `read` | a pivot table's dates grouped by periods, by a day step and with fixed bounds, its numbers by a step and with fixed bounds, and three items grouped by hand, by AppleScript on the Mac (kept in `tests/files/pivot_group/`), then refreshed after the source changed on both platforms: the pivot parts and sheet `Pivot`'s cells |
| `pivot_captions` | `capture/pivot_captions.py mac` | the compact table of `tests/files/excel/pivot_read.xlsx`: its column header caption, row header caption and grand total name set through AppleScript, and the Column Labels cell typed over, then typed back as `Column Labels`: the saved definition's `rowHeaderCaption`, `colHeaderCaption` and `grandTotalCaption` and the header cells, each saved copy kept in `tests/files/pivot_captions/`, in a macOS virtual machine. Typing over the header writes the caption as setting it does, and typed back as `Column Labels` it is kept |
| `spill_merge` | `capture/spill_merge.py mac`, `write`, `read` (Windows) | a workbook (XlsxWriter's, computed by Excel when opened; kept as Excel for Windows saved it, `tests/files/spill_merge/base.xlsx`) with dynamic arrays spilling over L2:L4 and P2:Q3, array formulas entered as such in G2:G4 and J2, and formulas reading the spill; each case merges one range (`merge`; the Mac: AppleScript's `merge`) and saves: the cells, the merges, the metadata part and the rich values. A merge meeting a spill keeps the formula at its anchor (or the merge's empty top-left cell) as a one-cell dynamic array caching `#SPILL!` (`_error`, `errorType` 8, `subType` 6, the spill's offsets), `aca` and `ca` set, and empties the spilled cells; a merge over an array formula entered as such is refused ("You can't change part of an array"; the Mac: -50) but at a one-cell array's own cell. Both platforms alike |
| `timeline_styles`, `timeline_styles_fonts` | `capture/timeline_styles.py write`, `read`, `write-fonts`, `read-fonts` (Windows) | a copy of `tests/files/excel/style_base.xlsx` given a custom style through `add_table_style`, saved (the first case kept stripped as `tests/files/excel/style_timeline_set.xlsx`): the seven timeline element kinds, each with a fill, a font and top and bottom borders of its own colors; then one timeline element, and one slicer element, with a font alone. The style's `tableStyle` entry has only its `count`; the elements are in `x15:timelineStyles`, their `dxfId`s indexing `x15:dxfs` in an extension of their own (`{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}`), numbered in the reverse of the order given; a slicer style's go to `x14:dxfs`. Formats given a fill and borders after the font were saved without the font; a font alone is saved. A style shown as both a timeline and a slicer style is refused |
| `pivot_regions` | `capture/pivot_regions.py write`, `read` (Windows) and `mac` | a custom pivot style whose 28 elements each have a fill of their own, applied to tables Excel laid out in compact, outline and tabular form (`tests/files/pivot_field_moves/one.xlsx`, `tests/files/pivot_header_labels/out_page.before.xlsx`, `tests/files/pivot_field_moves/tabular.xlsx`), and tables of three row fields, two column fields, the values field on the rows and two data fields (`tests/files/pivot_conditions/deep.xlsx`, `tests/files/pivot_conditions/columns.xlsx`, `tests/files/pivot_build_options/values_rows.before.xlsx`, `tests/files/pivot_build_options/values_first.before.xlsx`), their own cell formats, pivot formats and conditional formats dropped, with the row and column stripes off, on, and the column stripes alone: each cell's displayed fill read while open and named by its element (Windows: `read_format` with `display`; the Mac: `display format`, in a macOS virtual machine). On Windows every cell of each table shows one element's fill. On the Mac, AppleScript's `display format` reports no fill in any cell of these tables (pattern none, white, in all 960), so the Mac's regions are not read this way |
| `pivot_regions_more` | `capture/pivot_regions.py write-more`, `read-more` (Windows) | the same style on ten tables Excel lays out again before the reading (`pivot_settings`, then `refresh_pivot`): a blank line after each item of the outer row field (compact and tabular), the style's row and column headers and last column not shown (compact and tabular), three page fields two to a column or two to a row (`pageWrap`, `pageOverThenDown`), field headers off (`showHeaders`; compact and tabular), and three and four row fields in outline and tabular form with subtotal lines at each depth: each cell's displayed fill read as for `pivot_regions`, and the copy Excel saved kept stripped as `tests/files/pivot_regions/<case>.xlsx` |
| `pivot_layers_compact`, `pivot_layers_outline`, `pivot_layers_tabular`, `pivot_layers_columns`, `pivot_layers_deep_tabular` | `capture/pivot_layers.py write`, `read` (Windows) | the `pivot_regions` style with each element's format also setting a border in its color (medium outer edges, thin inner lines), on compact, outline and tabular tables with both stripes shown, a table of two column fields, and four row fields in tabular form laid out by Excel (`pivot_settings`, `refresh_pivot`): one case per number of elements left out from the top of the order tested (`ORDER`, 0 to 28), each cell's displayed fill and four edges read (`read_format`, `display`). In every cell of the five tables the element shown is the highest of the order still listed among those the cell shows across the cases: the order holds wherever two elements meet in a cell |
| `pivot_layers_alone_compact`, `pivot_layers_alone_outline`, `pivot_layers_alone_tabular`, `pivot_layers_alone_columns`, `pivot_layers_alone_deep_tabular` | `capture/pivot_layers.py write-alone`, `read-alone` (Windows) | the same five tables, each case's style listing one element alone, each cell's displayed fill and four edges read: each element's extent. `firstColumn` alone covers the label columns from the location's top row, where the peeled cases never show it: there the header row and the first header cell lie above it, the one pair the order tested had the other way; every other element covers the cells the peeled cases show it in |
| `pivot_layers_more_blank_compact`, `pivot_layers_more_blank_tabular`, `pivot_layers_more_bands_rows`, `pivot_layers_more_bands_columns`, `pivot_layers_more_flags_off_deep`, `pivot_layers_more_flags_off_columns` | `capture/pivot_layers.py write-more`, `read-more` (Windows) | the same methods on six more tables (`MORE`): a blank line after each outer item in compact form (peeled and alone) and tabular form (alone); the two row stripes, and the two column stripes, listed together with band sizes 2 and 1, 1 and 2, 2 and 3, 3 and 1, and each alone at size 2; and the style's row and column headers and last column not shown (each element alone), on four row fields in tabular form and on two column fields. Blank lines take the stripes and the first column as other lines do; stripes band by the first stripe's size, then the second's, over every row line and every value column, a stripe not listed still taking its band; with the headers off the subtotal elements keep their cells |
| `vml_elements` | `capture/vml_elements.py mac` | one form control of each kind Excel's AppleScript makes (`make new` button, checkbox, option button, dropdown, listbox, spinner, scrollbar, groupbox, label) added to `tests/files/excel/book_base.xlsx` and saved (kept as `tests/files/vml_elements/made.xlsx`): each VML shape's element, id and object type, in a macOS virtual machine. The drop-down is written as `v:rect`, the others as `v:shape`. The Windows job format has no operation that adds a form control |
| `pivot_autogroup` | `capture/pivot_autogroup.py write`, `read` | Windows, with a person: a date field ticked in the PivotTable Fields pane (Excel groups it on its own; "Disable automatic grouping" not ticked), the grouped copy kept as `tests/files/pivot_group/auto.grouped.xlsx`, then refreshed after the source changed: the pivot parts and sheet `Pivot`'s cells |
| `pivot_slicers` | `capture/pivot_slicers.py write`, `read`, `mac` | pivot tables Excel for Windows built, slicers and timelines added and chosen in as a click does (two tables on one cache, page fields, a label filter beside), kept, then refreshed after their source changed: the pivot, slicer and timeline parts and the pivot sheets' cells. The rules read from it: below |
| `pivot_slicer_states` | `capture/pivot_slicer_states.py write`, `read`, `mac` | the kept builds of `pivot_slicers` with other states written in (a slicer and its table disagreeing, nothing chosen, every chosen item gone, a slicer or timeline over two tables or none, sort and cross-filter options), and slicers over texts, months, days and values leaving the source, refreshed: recorded as for `pivot_slicers` |
| `pivot_slicer_edits` | `capture/pivot_slicer_edits.py write`, `read` (Windows only: Excel for Mac's AppleScript reaches no slicer) | slicers and timelines added to pivot tables through the object model (on a row field, on one on no axis, beside another's choice, over hidden items and a page item, on another sheet, with a second table on the cache, on fields with odd names), and by key presses removed, connected to a second table and disconnected, not refreshed: the pivot, slicer, timeline and drawing parts, the lists and names beside them, the pivot sheets' cells |
| `pivot_slicer_filters` | `capture/pivot_slicer_filters.py write`, `read`, `mac` | pivot tables with slicers beside label, value, Top 10 and date filters, on another field, on the slicer's own and on one on no axis, with every item chosen or some, refreshed from a changed source |
| `pivot_two_filters` | `capture/pivot_two_filters.py write`, `read`, `mac` | pivot tables with a label or date filter and one by value on the same field, beside slicers on it and on another, refreshed from a changed source; and a date filter by whole days, kept or cleared |
| `pivot_calc_items` | `capture/pivot_calc_items.py cases`, `write`, `read`, `mac` | pivot tables with calculated items (xlrecalc's workbooks, https://github.com/sheetmill/xlrecalc/blob/main/capture/pivot_citem_probe.py, and this package's with items written in, one by Excel's dialog), refreshed: recorded as for `pivot_slicers`, or Excel's refusal |
| `pivot_calc_edits` | `capture/pivot_calc_edits.py write`, `read` (Windows only: Excel for Mac's AppleScript reaches neither dialog) | calculated fields and items added, changed and deleted in Excel's dialogs by key presses, first, beside another and on a cache two pivot tables share, and an item beside a slicer, not refreshed: the pivot and slicer parts and the pivot sheets' cells |
| `pivot_header_labels` | `capture/pivot_header_labels.py write`, `read`, `mac` | pivot tables Excel for Windows built in outline, compact and tabular form, single fields' forms changed, kept, then refreshed after their source changed: the pivot parts and cells. Excel heads the axes with the fields' names where neither the table (`compact`) nor any field on an axis is compact, else with `Row Labels` and `Column Labels`, on both |
| `pivot_three_fields` | `capture/pivot_three_fields.py write`, `read`, `mac` | pivot tables Excel for Windows built with three fields on the rows or the columns (compact, outline and tabular form, subtotals at the bottom, two data fields, the values on the rows, labels merged and repeated, blank lines), kept, then refreshed after their source changed: the pivot parts and cells |
| `pivot_formats_rows` | `capture/pivot_formats_rows.py write`, `read`, `mac` | pivot tables with the values field on the rows, first, between and last, in each form of the fields and of the values field, each with four format records drawn from a seeded generator, refreshed: the pivot parts and cells with their formats and borders |
| `pivot_more_layouts` | `capture/pivot_more_layouts.py write`, `read`, `mac` | pivot tables with the values field on the rows and labels repeated, blank lines, a collapsed item or subtotals by function, refreshed: the pivot parts and cells |
| `pivot_function_formats` | `capture/pivot_function_formats.py write`, `read`, `mac` | pivot tables with subtotals by function and format records of every subtotal flag, refreshed: the pivot parts and cells with their formats and borders |
| `pivot_values_form` | `capture/pivot_values_form.py write`, `read`, `mac` | pivot tables with the values field on the rows, `outline`, `outlineData`, `compact` and `compactData` apart, in each form of the fields, refreshed: the pivot parts and cells |
| `pivot_formats_drawn` | `capture/pivot_formats_drawn.py write`, `read`, `mac` | pivot tables without their values field on the rows, compact and tabular, with every kind of subtotal, each with four format records drawn from a seeded generator, refreshed: the pivot parts and cells with their formats and borders |
| `pivot_page_columns` | `capture/pivot_page_columns.py write`, `read`, `mac` | pivot tables whose two or three page fields are laid across columns, down or over, refreshed: the pivot parts and cells |
| `pivot_source_driven` | `capture/pivot_source_driven.py write`, `read`, `mac` | pivot tables with a slicer, a timeline, filters, calculated items or fields, groupings, a sort by values or values shown as others, a header of their source renamed (the driving field's, the data field's, another's) or a column inserted, refreshed: the pivot, slicer and timeline parts and the cells |
| `pivot_group_changes` | `capture/pivot_group_changes.py write`, `read`, `mac` | grouped pivot tables (by periods, ranges and by hand; on the rows, columns and pages, beside formats, hidden, collapsed and sorted items) refreshed after a blank, a text, a logical, an error or a number arrived in the grouped column, or a grouped date left it; filters by value on grouped fields, with and without `measureFilter`: the pivot parts and the cells. Case `blank_numbers_text` (a text joining numbers grouped over blanks) is not steady in Excel for Windows: the text went to the last group in one run and to the first, as on the Mac, in another; Excel opens neither file again, and `refresh_pivot` refuses the refresh |
| `pivot_items_gone` | `capture/pivot_items_gone.py write`, `read`, `mac` | pivot tables whose page, shown value or sort points at an item of dates alone or a text, refreshed after the item, or one before it, left the source: the pivot parts and the cells |
| `pivot_label_formats` | `capture/pivot_label_formats.py write`, `read`, `mac` | dates and numbers on the columns and the pages, their field with and without a number format, with subtotals, two data fields and tabular form, refreshed: the pivot parts and the cells |
| `pivot_changes`, `pivot_changes_refreshed` | `capture/pivot_changes.py write`, `read`, `mac`, `mac_refresh`, `write_refresh`, `read_refresh` | existing pivot tables changed without a refresh, an amount of their source set since: the table's, fields' and values' settings (Excel for Windows), items and the source (Excel for Mac), beside formats, a label filter, slicers and a shared cache; then each copy refreshed on the other platform: the pivot and slicer parts and the cells |
| `pivot_no_style` | `capture/pivot_no_style.py write`, `read`, `mac` | pivot tables without a style in 120 layouts, in the classic layout, as Excel 2003 left them (no versions, black borders), with table AutoFormats, with formats of their own, refreshed; a style set to none through the object model (Windows): the pivot parts, and each cell of sheet `Pivot` with its borders' sides |
| `pivot_old_formats` | `capture/pivot_old_formats.py write`, `read`, `mac` | pivot tables without a style, refreshed, with the format records Excel 2003 wrote (references flagged for every subtotal, two-color solid fills, borders around picked values), in the classic layout in compact form and without fields or values, of older versions, with a collapsed item, table AutoFormats, fields under captions: the pivot parts and the cells with their formats and borders |
| `pivot_old_headers` | `capture/pivot_old_headers.py write`, `read`, `mac` | pivot tables over times of day and dates of 1900, with a Normal style centered vertically, with two alignments of their own, and with format records of the values' and totals' headers in the classic layout and not, refreshed: the pivot parts and the cells with their formats and borders |
| `pivot_moved` | `capture/pivot_moved.py write`, `read`, `mac` | pivot tables cut with their page fields and pasted beside themselves, over their own place and on another sheet (with page fields, two data fields, formats of their own, no style, merged labels, a slicer), and renamed (Mac; beside a slicer and another table): the pivot and slicer parts, the sheets' relationships, and the cells with their formats, widths and merges |
| `pivot_field_moves` | `capture/pivot_field_moves.py write`, `read` | 79 cases on 18 pivot tables Excel for Windows built and formatted (fills, number formats, borders, fonts; items, settings, filters and a slicer; cells filled beside and above): fields moved between the rows, the columns and the report filters, taken off and put back, value fields added and removed, some with a refresh between: after each step the pivot and slicer parts with the formats said out, and the cells |
| `pivot_values_row` | `capture/pivot_values_row.py write`, `read`, `mac` | pivot tables that show the Values row (23: one and two values, alone on the columns, beside column fields and on the rows, in each form and the classic layout, with formats of their own) refreshed: two or more values alone on the columns get a row above their names, nothing else changes |
| `pivot_repeat_columns` | `capture/pivot_repeat_columns.py write`, `read`, `mac` | pivot tables whose column fields repeat their item labels (12: the outer field, the inner one, both, with two data fields, in compact and tabular form, merged, without subtotals, by the table's default), refreshed: the pivot parts, the cells and the merged ranges |
| `pivot_off_refresh` | `capture/pivot_off_refresh.py write`, `read` | 12 pivot tables Excel for Windows built, one field dressed (items renamed and hidden, sorted, formatted, with a slicer or a calculated item, grouped, on a second table too): the field taken off, the table refreshed over a changed source, the field put back: after each, the pivot and slicer parts and the cells |
| `pivot_regroup` | `capture/pivot_regroup.py write`, `read` | 12 cases on pivot tables Excel for Windows built, most beside a second table on their cache: dates grouped by months or by months, quarters and years, numbers by steps and again by 20, items by hand, through a person's keys, and ungrouped: after each step both tables' parts and cells, and the cache |
| `pivot_join` | `capture/pivot_join.py write`, `read` | a second pivot table made over the source of one that exists through Insert > PivotTable by a person's keys, its fields placed through the object model (9 cases: the first table's fields or others, dressed, its dates, numbers and items grouped, with a calculated item, a field off it since a refresh): both tables' parts and cells, and the one cache |
| `pivot_blocked` | `capture/pivot_blocked.py write`, `read`, `mac` | pivot tables that filled cells keep from being drawn, Excel's alerts on: refreshed by the menus, an item expanded (Windows), a field ticked in the field pane, a page field that pushes the table down over a filled cell (Mac), and over none: what Excel shows (it asks nothing on either platform; the table collapses), the parts and the cells |
| `pivot_collapsed_columns` | `capture/pivot_collapsed_columns.py write`, `read`, `mac` | pivot tables with collapsed items among their column fields (86: one item or all, of the outer field or the next, with one data field or two, the values field last, first or between, in compact and tabular form, without subtotals, by function, merged, repeated, and with formats on labels and values), refreshed: the pivot parts, the cells and the merged ranges |
| `pivot_mixed_forms` | `capture/pivot_mixed_forms.py write`, `read`, `mac` | pivot tables whose row fields are in different forms (34, two and three fields), and the classic layout with two values or more alone, on the columns and on the rows (10), refreshed: the pivot parts, the cells and the merged ranges |
| `pivot_forms_more` | `capture/pivot_forms_more.py write`, `read`, `mac` | row fields in different forms beside the values on the rows, subtotals by function, blank lines, repeated and merged labels and formats, and formats naming the fields hidden under a collapsed column item (80), refreshed: the pivot parts, the cells and the merged ranges |
| `pivot_off_base` | `capture/pivot_off_base.py write`, `read` | 6 pivot tables Excel for Windows built, their value shown relative to a field (a difference, a percentage, a running total): the field taken off, the table refreshed over a changed source, the field put back: after each, the pivot parts and the cells |
| `pivot_table_options` | `capture/pivot_table_options.py write`, `read`, `mac` | options of the PivotTable Options dialog (29: field headers hidden in each layout, print titles, page breaks, formatting not preserved, source data not saved, and those that show nothing), refreshed: the pivot parts, the cells, the merged ranges, the page breaks and the defined names |
| `pivot_hidden_merges` | `capture/pivot_hidden_merges.py write`, `read`, `mac` | merged labels with the field headers hidden (17: one value and two, one column field, two and none, a report filter, the values on the rows, three row fields, in tabular, outline and compact form), two of them with the headers shown, and the compact form's indent at the ends of its range (4; 127 in the file is none), refreshed: the pivot parts, the cells and the merged ranges. With two values or more the row of the column fields' buttons goes, and the column labels are merged where they are with the row there, a row too low |
| `pivot_open_ranges` | `capture/pivot_open_ranges.py write`, `read`, `mac` | pivot tables over sources that end below their data (10: whole columns, a range, a name; a cell beside, a formatted cell and a formatted row below; rows emptied), refreshed: the cache's records, those down to the last used cell of the range's own columns and a blank one |
| `pivot_grouped_slicers` | `capture/pivot_grouped_slicers.py write`, `read`, `mac` | slicers and timelines on grouped fields (25 cases, 55 steps on Windows): added on months, quarters, years, steps of numbers and groups by hand, on an axis, off it and on the page area, items chosen, a second slicer or a timeline beside them, refreshed over a changed source (the Mac too), and a field that has one grouped and ungrouped: the pivot, slicer and timeline parts and the cells after each step |
| `strings_prefix` | `capture/strings_prefix.py write`, `read`, `mac` | workbooks whose shared strings carry a prefix (`<x:sst>`), every entry or some without it, and whose shared strings are one empty element (6), opened with Excel's alerts off and saved: those with an entry without the prefix are refused, as a file Excel repairs is |
| `pivot_slicer_settings` | `capture/pivot_slicer_settings.py write`, `read`, `mac` | slicers with the settings of the Slicer Settings dialog (13) and a slicer and a timeline with other captions, boxes, columns and styles (2), refreshed over a changed source: the pivot, slicer and timeline parts and the cells |
| `pivot_empty_cells` | `capture/pivot_empty_cells.py write`, `read`, `mac` | pivot tables whose empty cells show nothing, 0 or a text (24), with lines that hold no values (an item's own line, a blank line) and subtotals by function of an item without records, refreshed: the pivot parts and the cells; only the lines that hold values take the 0 or the text |
| `pivot_remove` | `capture/pivot_remove.py write`, `read`, `mac` | a pivot table's whole range cleared: alone on its cache, beside another table, with slicers and timelines, page fields, notes, links, rules: the parts left, those that list them, and the cells |
| `chart_template` | `capture/chart_template.py write`, `read`, `extract`, `mac` | a chart of each kind (clustered column and bar, line, pie, scatter with markers) inserted over a header row and three rows by the Insert tab's key tips on Windows and the menu bar's Insert > Chart on the Mac: the chart parts Excel writes, and of its style and colors parts their SHA-256, size and the values xlio's rules read; the data of `xlio.chart_template` (Excel for Windows' chart parts, not its style and colors parts; the Mac's differ only in the axes' and series' random ids) |
| `chart_data_rule` | `capture/chart_data_rule.py write`, `read`, `mac` | Insert > Chart over ranges of thirteen shapes (more rows than columns, more columns than rows, square, a blank corner, number headers with and without one, dates, numbers alone, one row, one column, numbers first, a table's, a hidden row), as a column and as a scatter chart, by the ribbon's key tips on Windows and the Insert menu on the Mac: the charts' series, names, categories and caches, which `Chart.remove_data` follows |
| `chart_change` | `capture/chart_change.py write`, `read`, `mac`, `formatted` | charts of a workbook Excel for Mac formatted and saved, without style parts, changed one element at a time, through the object model on the Mac (68 cases) and by Add Chart Element's key tips and the object model's axes on Windows (22): the changed chart's part whole, which `Chart`'s setters write in a chart a file holds |
| `chart_copy` | `capture/chart_copy.py write`, `read`, `mac` | charts copied with their sheet, and with a block of cells copied or cut, on its sheet and to another: the drawing, chart and relationship parts whole, with the names, ids, places and references `Sheet.copy_drawings` and `Sheet.move_drawings` write |
| `drawing_cut` | `capture/drawing_cut.py write`, `read`, `mac` | pictures, shapes, a group and a chart under a block cut within its sheet, over blocks of twelve shapes: the drawing part whole. Each goes with a block that reaches to within one cell of each of its edges, and one fixed to the sheet stays |
| `chart_features` | `capture/chart_features.py write`, `read`, `mac` | a clustered column chart inserted as for `chart_template` and one feature of it changed: a legend added at each position, Top Right included, or removed; the chart title removed, typed, a typed cell reference, or added back; an axis removed, gridlines removed or added, an axis title; the horizontal axis a text axis, a date axis or in reverse order; the vertical axis's bounds, units and number format; colors varied by point; the chart moved to a chart sheet. Also other items of the galleries (stacked and 100% stacked columns and bars, a line chart with markers, the scatter charts with smooth or straight lines), a column and line combination, on a secondary axis or not, and gridlines on Insert > Chart's bar, line and scatter charts. On Windows alone, data labels: at each position, a callout or none, and at two positions on Insert > Chart's bar, line, scatter and pie charts. The chart part whole. On Windows by the ribbon's key tips and the Format panes, but the axis settings other than the text axis by the job format's `chart_axis` (Excel's object model), which equal the Mac's; the combination both from the Combo gallery and by Change Chart Type > Combo on a column chart. On the Mac, whose menu bar has no Add Chart Element, by AppleScript's object model of the chart (`has legend`, `position of legend object`, `set has axis`, `chart type`), the combination by a series' chart type and axis group |
| `chart_template_series` | `capture/chart_template.py series_write`, `series_read`, `series_mac` | a clustered column, a line and a scatter chart inserted as for `chart_template` over seven series (eight rows, so that the columns are the series), and a column chart over sixty: how Excel formats each series by its position (the colors part's colors in turn, then its variations) |
| `chart_kinds` | `capture/chart_template.py kinds_write`, `kinds_read`, `kinds_extract`, `kinds_mac` | an area chart, a doughnut and a radar chart over a header row and three rows, and a stock chart over a date column and three of numbers (high, low, close), each its gallery's first item, inserted as for `chart_template` (Windows: the Insert tab's key tips, a gallery's rows by Down; the Mac: the menu bar's Insert > Chart, its doughnut the Pie item's chart given the type `doughnut` through AppleScript): the chart parts Excel writes, and of its style and colors parts what `chart_template` records. The Mac writes the same parts but for their random ids and the doughnut's hole: 50, as both platforms write for a pie given the type (`chart_kind_changes`), where the doughnut Windows inserts has 75; the data of `xlio.chart_template` for these kinds (Excel for Windows' chart parts) |
| `chart_kind_changes` | `capture/chart_kind_changes.py write`, `read`, `mac` | `chart_kinds`' four kinds, each inserted as there and changed once: a legend at the bottom, a typed title, the value axis's major gridlines toggled (not on the doughnut); each over seven series (not the stock chart); the area gallery's stacked item (the Mac: the area chart given the type `area stacked`), and a pie made a doughnut by Change Chart Type (the Mac: the type `doughnut`): the chart part whole. On Windows the keys' text did not land in the stock chart's new title (Excel added the title; the typing was lost to the keys' timing), so that case shows the title without its text; Excel refused no change, which `Chart`'s setters write. On Windows by the Chart Design tab's key tips; on the Mac by AppleScript's object model. Area and radar series take their colors by position as a column chart's do; a doughnut's rings each color their points |
| `chart_kind_labels` | `capture/chart_kind_changes.py labels_write`, `labels_read`, `labels_mac` | `chart_kinds`' four kinds, each inserted as there and given data labels by Add Chart Element > Data Labels > Show, or shown and taken away by None; on the Mac each series' `has data labels` set through AppleScript: the chart part whole. Show writes no position: Excel's own place. The Mac's object model writes the labels without leader lines, not the ribbon's form, so Windows is the twin compared, as for `chart_features`' labels. On Windows our keys did not reach the doughnut's Show in the recording, nor None on the area, radar and stock charts (the keys' timing, not Excel refusing): a doughnut's labels shown are refused, their removal is recorded (its None) |
| `chart_format` | `capture/chart_format.py write`, `read`, `mac` | a series of `chart_change`'s formatted workbook set back to its automatic fill, with and without an outline, or given other cells, with markers, data labels, a point of its own or a trendline first: the chart's part whole. Automatic takes the fill alone; other cells take the series' `spPr` and points, not its marker, labels or trendline. On Windows by keys (Format Selection's pane, Select Data), alike; the Shape Fill menu's own Automatic writes the window color (`menu_auto`), and Reset to Match Style takes the `spPr` of a chart without a style part (`reset`) |
| `drawing_move` | `capture/drawing_move.py write`, `read`, `mac` | blocks over `drawing_cut`'s nine drawings (pictures, shapes, a text box, a group, a chart, each anchor) copied on their sheet and to another, and cut to another: the drawing parts whole. Each goes with a block that reaches to within one cell of each of its edges, unless it is fixed to the sheet; cut, one that moves without sizing becomes a one-cell anchor |
| `chart_copy_edges` | `capture/chart_copy_edges.py write`, `read`, `mac` | a block of cells under a chart copied or cut, on its sheet and to another: the chart's corner at the block's, past it and inside it, blocks over part of the chart, each anchor, with style and colors parts, and onto a sheet holding the chart's name: the parts, drawings and charts whole. A chart goes with a block that reaches to within one cell of each of its edges, unless it is fixed to the sheet |
| `chart_add` | `capture/chart_add.py write`, `read`, `mac`, `pictures` | Excel's own chart part added by `Sheet.add_chart` to a sheet of `drawings.xlsx` beside its pictures, chart and text box, and to a sheet of `book_base.xlsx` without a drawing, and on a chart sheet added by `Package.add_chart_sheet` (`chart_sheet`), opened with alerts off and saved: whether Excel opens them without a repair, its drawings and chart parts; and each chart template with and without its style and colors parts, pictured on Windows: Excel opens both, draws them alike and writes no style or colors part it was not given; on the Mac (`pictures`, Excel's window maximized), each template added without them is drawn as the chart Excel for Mac inserts with its own (colors, title, axes, gridlines, legend), position and size aside |
| `axis_missing` | `capture/axis_missing.py write`, `read`, `mac` | a chart of openpyxl's or XlsxWriter's, whose axes hold no `delete`, the file naming other programs and versions, opened and saved, and its axes added back (Add Chart Element > Axes; `set has axis`): the chart whole, and on the Mac which axes Excel tells. A missing `delete` is off in a workbook that says Excel 2007 saved it, as XlsxWriter's do, and on in any other: Excel hides the axes of openpyxl's charts. An axis shown again gains `delete` 0, and by the ribbon on Windows its major tick marks go from none to outside |
| `chart_left_out` | `capture/chart_left_out.py write`, `read`, `mac` | chart parts of seven types written without any setting a chart can be drawn without (32), each in a workbook that says Excel 2007 saved it and in one that does not, opened and saved, and on the Mac asked for each setting: the chart whole. Both platforms agree. A flag left out (`varyColors`, `smooth`, `autoTitleDeleted`, `overlay`, `plotVisOnly`, `invertIfNegative`, `sourceLinked`, `dispRSqr`, `dispEq`, `noEndCap`) is off in the first and on in the second, `dispBlanksAs` `gap` and `zero`; the legend of one series in varied colors is never over the plot area (`chart_legend_overlay`). Whatever the program, a gap width left out is 150, an overlap 0 (in a stacked chart too), a legend at the right, and a line group shows its series' markers even with `marker` 0. Excel refuses a `scatterStyle` of `none` |
| `chart_bare_values` | `capture/chart_bare_values.py write`, `read`, `mac` | `chart_left_out`'s charts and workbooks, each with one or two of the settings written as an element without a value (23 charts): opened, asked and saved alike. Both platforms agree: a setting without its value is taken as one left out, a flag off in the workbook that says Excel 2007 saved it and on in the other |
| `chart_legend_overlay` | `capture/chart_legend_overlay.py write`, `read`, `mac` | `chart_left_out`'s workbooks with a legend whose `overlay` is left out, 0 or 1 and `varyColors` 0 or 1, on a column chart of one series and of two, a line, a pie and a scatter chart with a trendline (20 charts): opened, asked and saved alike. Both platforms agree: the legend of one series in varied colors, without a trendline and in no pie, is never over the plot area, even where the file says so |
| `chart_series_color` | `capture/chart_series_color.py write`, `read`, `mac` | the first series of a line chart without markers and with them, and of a scatter chart of markers alone, of lines and of both, given a color or its automatic one by each of Excel's commands, on charts Excel inserts and on charts without a style part, their colors written out or left automatic: the chart's part whole. The automatic color covers the line and the markers' fill and border. Shape Outline (the Mac's line format) colors the line and the markers' border, Shape Fill (its fill format) the markers' fill; on markers alone Shape Outline also draws a line on Windows, and the Format pane's marker Border does not. Automatic takes the line's or the border's `a:ln` out whole and the fill alone, or in a chart with a style part leaves the style's color written out; the two menus' own Automatic writes the window's colors. Two Windows cases missed the marker's Fill (`MISSED`) |
| `chart_fill_auto` | `capture/chart_fill_auto.py write`, `read`, `mac` | the first or the second series of a column chart Excel inserts, and the series of one made an area chart, filled and set back to automatic, with an outline and without (11): the chart's part whole. Beside a style part the automatic fill is written out, the color the series has by its position, its outline kept |
| `pivot_copies` | `capture/pivot_copies.py write`, `read`, `mac` | `pivot_chart_moved`'s bases, their pivot chart copied with a block or moved by xlio, and one copied twice whose table was then renamed and moved: opened with alerts off, the table refreshed, and saved, on both platforms: each opens without a repair, and each chart still shows its table |
| `chart_defaults` | `capture/chart_defaults.py write`, `read`, `mac` | what Excel takes the settings a chart leaves out for, in the files openpyxl and XlsxWriter write and by each pair of a `fileVersion` and an application with its version (38 workbooks) |
| `other_writers` | `capture/other_writers.py write`, `read`, `mac` | a workbook of openpyxl's and one of XlsxWriter's, with pictures and charts on one- and two-cell anchors, edited by xlio: a block of drawings copied on its sheet, to another and moved, a chart added and one removed, and each chart setter; opened with alerts off and saved: Excel opens all 54 without a repair on both platforms, and keeps what each edit changed |
| `chart_additions` | `capture/chart_additions.py write`, `read`, `mac` | a series given a trendline of each type and with each option (order, period, name, forecasts, intercept, equation, R-squared), two or none; error bars of each type, direction and amount, with and without caps; and gradient fills: on charts Excel inserts and on charts without a style part: the chart part whole. Both platforms write the same trendlines and error bars, styled where the chart has a style part, bare where it has none; the gradients are Shape Fill's and the Format pane's on Windows, the object model's two colors on the Mac |
| `pivot_chart_unlink` | `capture/pivot_chart_unlink.py write`, `read`, `mac` | two pivot charts of one table, on its sheet and on another, the table's whole range cleared or its rows deleted, the workbook opened on a sheet without charts or on either chart's sheet: each chart part whole. The charts of `basic` and `nest` hold no caches: each becomes a plain chart holding its references or numbered literals, by the sheet the workbook opened on and the platform; base `cached`, whose charts hold caches of the item rows alone with references through the grand total row: cleared or its rows deleted, opened on any of its sheets, both platforms write the literal form: on Windows the caches' series name, category labels and values (`General`); on the Mac those, or `Series1` with categories numbered 1 to n for the chart on the table's sheet when the workbook opens on `Data` or `Pivot`; the same forms for that base as Excel for Windows saved it (`saved`), with one series (`one`) and with its values spelled as Excel's and no point skipped (`spelled`): the caches decide, not the opened sheet, on Windows; `nested`, `nest` as Excel saved it, its two category levels joined by a space; `formats`, the table's values in a number format, which the literals and the value axis do not keep (`General`). Every pivot format the file holds is kept |
| `pivot_chart_moved` | `capture/pivot_chart_moved.py write`, `read`, `mac` | `pivot_chart_unlink`'s bases as Excel saved them, their table renamed, or cut and pasted on its sheet, on another and on one whose name is quoted, with a refresh after and without; a block holding a chart, the table or both copied or cut; and the table's or the other chart's sheet copied: the parts, drawings and charts whole. Alike on both platforms: each chart of the table names it as it then is in `pivotSource` (the sheet's name never quoted, the saved file's name in brackets), its references move with the cells, and its caches stay. A chart copied or cut stays a chart of the table it showed, but one copied with the table's sheet shows the copied table; it gets the next `fmtId`, the table's formats for the chart take new numbers, shared with the copy, and the `pivotFmts` of every chart of the table gain them |
| `pivot_format_shapes` | `capture/pivot_format_shapes.py write`, `read`, `mac` | tables Excel built given one format record of a rarer shape (the values button of one data field, a row field named on the grand row, the grand column without column fields, two fields flagged for subtotals, a page field's button without its axis), refreshed: the pivot parts and cells |
| `pivot_axis_formats` | `capture/pivot_axis_formats.py mac`, `write`, `read` | pivot tables without row fields or without column fields carrying pivot formats, and without row fields beside two data fields, refreshed, both platforms: the cells each format covers |
| `pivot_bare`, `pivot_bare_written` | `capture/pivot_bare.py mac`, `write`, `read`; `write_written`, `read_written` | pivot tables with little on them (page fields alone, columns alone, nothing), made and refreshed by Excel, both platforms; and the same written by xlio, opened and saved by Excel for Windows (`pivot_bare_written`) |
| `pivot_build_options` | `capture/pivot_build_options.py mac`, `write`, `read` | pivot tables built with each setting a build takes, then refreshed, both platforms |
| `pivot_classic` | `capture/pivot_classic.py mac`, `write`, `read` | pivot tables in the classic layout (`gridDropZones`) or with a compact indent other than 0, refreshed, both platforms |
| `pivot_col_formats` | `capture/pivot_col_formats.py mac`, `write`, `read` | pivot tables with two column fields whose cells carry pivot formats, refreshed, both platforms |
| `pivot_collapsed_formats` | `capture/pivot_collapsed_formats.py mac`, `write`, `read` | pivot tables with a collapsed item whose cells carry pivot formats, refreshed, both platforms |
| `pivot_conditions`, `pivot_conditions_made` | `capture/pivot_conditions.py write_rules`, `read_rules`, `write`, `read`, `mac` | conditional formats given a pivot table's fields by the New Rule dialog's three choices (`pivot_conditions_made`, Windows), then kept as the table is refreshed, moved, regrouped and its fields and values change (Windows; the refreshes on the Mac too) |
| `pivot_conditions_edges`, `pivot_conditions_edges_after`, `pivot_conditions_edges_order` | `capture/pivot_conditions_edges.py write`, `read`, `write_after`, `read_after`, `write_order`, `read_order`, `mac` | conditional formats partly on a moved pivot table, or on one without room to be drawn, and the order the rules a table lands on keep (Windows; the tables without room on the Mac too) |
| `pivot_conditions_more` | `capture/pivot_conditions_more.py write`, `read` | conditional formats on and over a pivot table in rarer changes (items missing, renamed, a filter chosen, a table moved over rules), Windows |
| `pivot_conditions_selected_<part>` | `capture/pivot_conditions_selected.py write`, `read` (`PART` 1 to 4) | rules made by the New Rule dialog over selected cells of pivot tables of each layout, and rules cleared from selected cells, then refreshed, Windows: which values each rule is for |
| `pivot_conditions_written` | `capture/pivot_conditions_written.py build`, `write`, `read`, `mac` | pivot tables given rules over selected cells, or cleared, by xlio, opened, saved and refreshed by Excel (both platforms), and the dialog's rules over the same cells twice or over two ranges (Windows) |
| `pivot_control_text` | `capture/pivot_control_text.py write`, `read` | a pivot table built over texts holding control characters or written like `_xHHHH_`, Windows: how Excel writes them in the cache and the table |
| `pivot_formats_columns` | `capture/pivot_formats_columns.py mac`, `write`, `read` | pivot tables with two data fields among the column fields whose cells carry pivot formats, `collapsedLevelsAreSubtotals` among them, refreshed, both platforms |
| `pivot_formats_rest` | `capture/pivot_formats_rest.py mac`, `write`, `read` | pivot tables whose formats name a field on no axis, or align their cells otherwise than horizontally, refreshed, both platforms |
| `pivot_grand_formats` | `capture/pivot_grand_formats.py mac`, `write`, `read` | pivot tables with formats on their grand lines, and tables whose values field is alone on the rows, refreshed, both platforms |
| `pivot_layout_options` | `capture/pivot_layout_options.py mac`, `write`, `read` | pivot tables with layout options that change their cells (a text for empty cells or errors, labels repeated or merged, blank lines after items), refreshed, both platforms |
| `pivot_merge_more` | `capture/pivot_merge_more.py mac`, `write`, `read` | pivot tables with merged item labels beside two data fields among the column fields, beside page fields and beside pivot formats, refreshed, both platforms |
| `pivot_missing_formats` | `capture/pivot_missing_formats.py mac`, `write`, `read` | pivot tables with pivot formats naming items the cache drops when they leave the source, refreshed, both platforms |
| `pivot_more_formats` | `capture/pivot_more_formats.py mac`, `write`, `read` | pivot tables whose formats carry inner borders, name the values field's button, or name items of a sorted field that move, refreshed, both platforms |
| `pivot_null_string` | `capture/pivot_null_string.py mac`, `write`, `read` | what Excel shows and writes in a pivot table's empty cells for each text set to show there, both platforms |
| `pivot_outline` | `capture/pivot_outline.py mac`, `write`, `read` | pivot tables in outline form, and tables with row or column fields but no data fields, refreshed, both platforms |
| `pivot_source_change` | `capture/pivot_source_change.py mac`, `write`, `read` | pivot tables whose source renamed a header or gained a column, refreshed, both platforms |
| `pivot_values_rows` | `capture/pivot_values_rows.py mac`, `write`, `read` | pivot tables whose values field stands among the row or column fields beyond the shapes of `pivot_options` (first on the rows, between row fields in tabular form, beside page fields, between column fields), refreshed, both platforms |

**Which slicer items have no data** (`nd`; both platforms). An item has data where a record holding it
passes every other filter of a pivot table its slicer is connected to, of any one of them where
there are several:

- The other slicers of that table (`pivot_slicers`, cases `two_slicers`, `off_axis`, `copied`), a
  page field's choice (`page_other`, `page_chosen`), a label filter (`label_other`) and items hidden by
  hand (`pivot_slicer_states`, case `hidden_other`) count; the slicer's own choice does not. Two
  tables: case `both_apart`.
- A timeline's dates count too (`pivot_slicers`, cases `timeline`, `timeline_selected`,
  `timeline_beside`; `pivot_slicer_states`, cases `timeline_both`, `timeline_disagrees`), unless a
  slicer is on the timeline's own field: then they mark no slicer's items, though they still filter
  the table (`pivot_slicers`, case `timeline_own_slicer`, beside case `timeline`, the same without
  that slicer).
- Beside a calculated item on another field every item has data (`pivot_calc_items`, case
  `slicer_beside`), and a slicer on no table marks none (`pivot_slicer_states`, case `both_apart`).

`capture/fixtures.py` is not a capture: it has Excel save workbooks XlsxWriter builds (tables
and filters, conditional formats, drawings, notes) into `tests/files/excel/`, and with `adopt`
takes a workbook made by hand in Excel (threaded comments, icons, pictures in cells), each
stripped of paths and people.

`package` and `value_forms` gave the same results under Office 2021 (Excel 16.114.3) and
Microsoft 365 (Excel 16.115, Current Channel).

`xlio.read_csv` follows the `text`, `text_launch_*`, `text_extra`, `text_forms` and
`text_limits` captures, and `tests/test_text.py` replays them; error codes in a field follow
`csv_errors` (`tests/test_csv_errors.py`), and the `ERROR.TYPE` each reads with follows
`error_kinds` (`tests/test_error_kinds.py`).

## Captures kept elsewhere

Some rules rest on captures that other sheetmill projects keep, cited with a link. From xlrecalc
(https://github.com/sheetmill/xlrecalc/), where this code was first written:

- the outer whitespace Excel drops
  ([`whitespace.tsv`](https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/whitespace.tsv));
- dynamic-array and rich-value metadata
  ([`arrays.tsv`](https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/arrays.tsv));
- pivot tables with filters by label, value, date and Top 10, refreshed on both platforms: which
  filters a refresh drops, and how it rewrites the others
  ([`pivot_filter.tsv`](https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/windows/pivot_filter.tsv));
- text results read by Excel
  ([`test_excel_live.py`](https://github.com/sheetmill/xlrecalc/blob/main/tests/test_excel_live.py));
- when Excel recalculates on opening: it keeps the cached values of a file it saved itself and
  computes every formula of one openpyxl wrote
  ([`open_calc.tsv`](https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/open_calc.tsv)).

From sheetmosaic (https://github.com/sheetmill/sheetmosaic/):

- a conditional format's base rule joined with its extension rule when their `x14:id` differ
  only in case, on both platforms (groups `id_exact` and `id_case`:
  [`cf_package.tsv`](https://github.com/sheetmill/sheetmosaic/blob/d47ec89265ace7d38188608291d5d00562555ccc/tests/captures/cf_package.tsv)
  and its Windows twin,
  [`windows/cf_package.tsv`](https://github.com/sheetmill/sheetmosaic/blob/d47ec89265ace7d38188608291d5d00562555ccc/tests/captures/windows/cf_package.tsv)).

## Platforms

The captures kept directly in `tests/captures/` are from Excel for Mac; its folder
`tests/captures/windows/` holds the captures from Excel for Windows, each beside the job that
made it (`<suite>.job.json`, in sheetmill's capture-job format, version 1:
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
the version every other script cites, which lists every operation they use; `timeline_styles`,
which uses `add_table_style`, cites the version that lists it,
https://github.com/sheetmill/sheetmill/blob/dda138fddfd5e341e7f3853ac60876f0c3386413/docs/capture-jobs.md,
and so do `chart_features` and `chart_change`, which use `chart_axis`,
https://github.com/sheetmill/sheetmill/blob/54814f77946210b81d79a36259a3caa10d8d5632/docs/capture-jobs.md),
its header copied from the job's result:

- `csv_open` (`capture/csv_job.py write`, `read`), with its Mac twin `csv_open.tsv`
  (`capture/csv_job.py mac`), paired row by row in `tests/test_csv_open.py`;
- `csv_errors` (`capture/csv_errors.py write`, `read`), with its Mac twin `csv_errors.tsv`
  (`capture/csv_errors.py mac`), both read in `tests/test_csv_errors.py`;
- `error_kinds` (`capture/error_kinds.py write`, `read`), with its Mac twin `error_kinds.tsv`
  (`capture/error_kinds.py mac`), both read in `tests/test_error_kinds.py`;
- `fixed_width` (`capture/fixed_width.py write`, `read`), with its Mac twin `fixed_width.tsv`
  (`capture/fixed_width.py mac`), both read in `tests/test_fixed_width.py`; `no breaks` runs only on
  the Mac and `utf-8 65001` only on Windows;
- `cf_ext_twice` (`capture/cf_ext_twice.py write`, `read`), with its Mac twin `cf_ext_twice.tsv`
  (`capture/cf_ext_twice.py mac`), both read in `tests/test_cf_ext_twice.py`;
- `group_place` (`capture/group_place.py write`, `read`), with its Mac twin `group_place.tsv`
  (`capture/group_place.py mac`), both read in `tests/test_group_place.py`;
- `recalc_marks` (`capture/recalc_marks.py write`, `read`), with its Mac twin `recalc_marks.tsv`
  (`capture/recalc_marks.py mac`), both read in `tests/test_recalc_marks.py`;
- `rich_write` (`capture/rich_write.py write`, `read`), with its Mac twin `rich_write.tsv`
  (`capture/rich_write.py mac`), both read in `tests/test_rich_write_excel.py`;
- `font_cut` (`capture/font_cut.py write`, `read`), with its Mac twin `font_cut.tsv`
  (`capture/font_cut.py mac`), both read in `tests/test_font_cut.py`;
- `style_apply` (`capture/style_apply.py write`, `read`), with its Mac twin `style_apply.tsv`
  (`capture/style_apply.py mac`), both read in `tests/test_restyle.py`;
- `entry_keys`, `entry_keys_currency`, `entry_script` and `entry_paste` (`capture/text_entry.py
  write`, `read`), with the Mac twins `entry_keys.tsv` and `entry_paste.tsv` (`capture/text_entry.py
  mac`), all read in `tests/test_text_entry.py`;
- `style_more` (`capture/style_more.py write`, `read`), with its
  Mac twin `style_more.tsv` (`capture/style_more.py mac`), both read in `tests/test_style_more.py`;
- `spill_text` (`capture/spill_text.py write`, `read`), with its Mac twin `spill_text.tsv`
  (`capture/spill_text.py mac`), both read in `tests/test_spill_text.py`;
- `book_apply` (`capture/book_apply.py write`, `read`), the activations only, with its Mac twin
  `book_apply.tsv` (`capture/book_apply.py mac`), both read in `tests/test_sheets.py`;
- `sheet_format` (`capture/sheet_format.py write`, `read`): a sheet's standard width set through
  the job format's `standard_width`, with its Mac twin `sheet_format.tsv`
  (`capture/sheet_format.py mac`), both read in `tests/test_sheet_format.py`;
- `clear_ops` (`capture/clear_ops.py write`, `read`): hyperlinks, notes, threaded comments and
  conditional formats of a range cleared through the job format's `clear`, with `add_note` and
  `add_threaded_comment`; and `clear_cuts` (`capture/clear_cuts.py`): how a partial clear cuts a
  conditional format's ranges; with their Mac twins `clear_ops.tsv` and `clear_cuts.tsv`
  (`capture/clear_ops.py mac`, `capture/clear_cuts.py mac`; links are Windows only, since the
  Mac's AppleScript `clear hyperlinks` takes no range) and `clear_threads.tsv` (`capture/clear_ops.py
  mac-threads`, on `tests/files/excel/clear_thread_base.xlsx`, the Windows save of `thread base`), all
  read in `tests/test_clear.py`;
- `name_comment` (`capture/name_comment.py`): defined names given comments through the job
  format's `defined_name`, without a Mac twin (Excel's AppleScript has no name comment), read in
  `tests/test_book_ops.py`;
- `add_parts` (`capture/add_parts.py write`, `read`): notes and threaded comments added through
  the job format's `add_note` and `add_threaded_comment`, and hyperlinks, tables, conditional
  formats and validation as Excel saves them, with its Mac twin `add_parts.tsv`
  (`capture/add_parts.py mac`; notes through AppleScript, no threads);
- `note_anchor` (`capture/note_anchor.py write`, `read`): notes added at cells across the sheet,
  where their boxes go, with its Mac twin `note_anchor.tsv` (`capture/note_anchor.py mac`), which
  also adds hyperlinks through AppleScript;
- `book_ops` (`capture/book_ops.py write`, `read`): sheets added, moved, hidden, colored and
  selected together, and names, through the job format's sheet and name operations, with its Mac
  twin `book_ops.tsv` (`capture/book_ops.py mac`; selecting several sheets is Windows only), both
  read in `tests/test_book_ops.py`;
- `col_spans` (`capture/col_spans.py write`, `read`), with its Mac twin `col_spans.tsv`
  (`capture/col_spans.py mac`), both read in `tests/test_col_spans.py`;
- `layout_apply` (`capture/layout_apply.py write`, `read`), widths and heights, and `layout_ops`
  (`ops-write`, `ops-read`), formats of whole columns and rows, hiding and merges, with their Mac
  twin `layout_apply.tsv` (`capture/layout_apply.py mac`), all read in `tests/test_layout.py`;
- `font_sizes` and `font_doubles` (`capture/font_job.py`), without a Mac twin
  (`tests/test_font_sizes.py`);
- `style_remove` (`capture/style_remove.py`), without a Mac twin (`tests/test_style_remove.py`);
- `sheet_extent` (`capture/sheet_extent.py`), without a Mac twin (`tests/test_sheet_extent.py`);
- `style_builtin` (`capture/style_builtin.py`), without a Mac twin (`tests/test_style_builtin.py`);
- `calc_chain` (`capture/calc_chain.py`), without a Mac twin (`tests/test_calc_chain.py`);
- `quote_prefix` (`capture/quote_prefix.py`), without a Mac twin (`tests/test_quote_prefix.py`);
- `pivot_base` (`capture/pivot_load.py base-write`, `base-read`): the pivot Excel built for `pivot_load`, kept as
  `tests/files/excel/pivot_base.xlsx`; `pivot_load`, `pivot_load_<case>` and `pivot_load_quiet` (`write`, `read`), with
  their Mac twins of the same names (`mac`), and `pivot_shown_<case>` (`shown-write`, `shown-read`; Mac: `mac-shown`),
  all read in `tests/test_pivot_load.py`;
- `reply_add` (`capture/reply_add.py write`, `read`), without a Mac twin yet (Excel's AppleScript has no
  threaded comments), read in `tests/test_replies.py`;
- `pivot_read` (`capture/pivot_read.py write`, `read`), with its Mac twin `pivot_read.tsv` (`mac`, on
  Windows' copy), read in `tests/test_pivot.py`;
- `freeze` and `freeze_ui` (`capture/freeze.py write`, `read`; `ui-write`, `ui-read`), with their Mac twins
  of the same names (`mac`, `ui-mac`), read in `tests/test_freeze.py`;
- `protect` (`capture/protect.py write`, `read`), with its Mac twin `protect.tsv` (`mac`; no keys, and
  only the three allowed actions AppleScript names), read in `tests/test_protection.py`;
- `outline_group` (`capture/outline_group.py write`, `read`), with its Mac twin `outline_group.tsv` (`mac`), read in
  `tests/test_outline_write.py`;
- `page_setup` (`capture/page_setup.py write`, `read`), with its Mac twin `page_setup.tsv` (`mac`), read in
  `tests/test_page_write.py`;
- `filter_sort` (`capture/filter_sort.py write`, `read`), with its Mac twin `filter_sort.tsv` (`mac`), read in
  `tests/test_filter_write.py`;
- `line_reset` (`capture/line_reset.py write`, `read`), with its Mac twin `line_reset.tsv` (`mac`), read in
  `tests/test_line_reset.py`;
- `line_thick` (`capture/line_thick.py write`, `read`), with its Mac twin `line_thick.tsv` (`mac`), read in
  `tests/test_line_reset.py`;
- `copies` (`capture/copies.py write`, `read`), with its Mac twin `copies.tsv` (`mac`), read in
  `tests/test_copies.py`;
- `filter_off` (`capture/filter_off.py write`, `read`), with its Mac twin `filter_off.tsv` (`mac`), read in
  `tests/test_filter_write.py`;
- `pivot_refresh` (`capture/pivot_refresh.py write`, `read`), with its Mac twin `pivot_refresh.tsv` (`mac`),
  read in `tests/test_pivot_refresh.py`;
- `pivot_spill` (`capture/pivot_spill.py write`, `read`), with its Mac twin `pivot_spill.tsv` (`mac`), read in
  `tests/test_pivot_refresh.py`;
- `filter_color` (`capture/filter_color.py write`, `read`), without a Mac twin (Excel for Mac's AppleScript
  filters by no color), read in `tests/test_filter_write.py`;
- `note_copy` (`capture/note_copy.py write`, `read`), with its Mac twin `note_copy.tsv` (`mac`), read in
  `tests/test_copies.py`;
- `pivot_create` (`capture/pivot_create.py write`, `read`), without a Mac twin (Excel for Mac's AppleScript
  makes no pivot table), read in `tests/test_pivot_create.py`;
- `pivot_build` (`capture/pivot_build.py write`, `read`), its outline cases with a Mac twin `pivot_build.tsv`
  (`mac`), read in `tests/test_pivot_create.py` and `tests/test_pivot_refresh.py`;
- `pivot_totals` (`capture/pivot_totals.py write`, `read`), with its Mac twin `pivot_totals.tsv` (`mac`), read in
  `tests/test_pivot_refresh.py`;
- `pivot_source` (`capture/pivot_source.py write`, `read`), with its Mac twin `pivot_source.tsv` (`mac`), read in
  `tests/test_pivot_refresh.py`;
- `pivot_slicers`, `pivot_slicer_states`, `pivot_calc_items`, `pivot_header_labels`,
  `pivot_three_fields` and `pivot_format_shapes` (each `capture/<suite>.py write`, `read`), with their Mac twins of the same names (`mac`), read in
  `tests/test_pivot_slicers.py`, `tests/test_pivot_calc_items.py`, `tests/test_pivot_refresh.py` and
  `tests/test_pivot_build_options.py`;
- `pivot_combos` (`capture/pivot_combos.py write`, `read`), with its Mac twin `pivot_combos.tsv` (`mac`, on the kept
  Windows copies), read in `tests/test_pivot_refresh.py` and `tests/test_pivot_create.py`;
- `pivot_tabular` (`capture/pivot_tabular.py write`, `read`), with its Mac twin `pivot_tabular.tsv` (`mac`), read in
  `tests/test_pivot_refresh.py`;
- `pivot_formats` (`capture/pivot_formats.py write`, `read`), with its Mac twin `pivot_formats.tsv` (`mac`),
  read in `tests/test_pivot_formats.py`;
- `pivot_formats_pages` (`capture/pivot_formats_pages.py write`, `read`), with its Mac twin
  `pivot_formats_pages.tsv` (`mac`), read in `tests/test_pivot_formats.py`;
- `pivot_formats_styles` (`capture/pivot_formats_styles.py write`, `read`), with its Mac twin
  `pivot_formats_styles.tsv` (`mac`), read in `tests/test_pivot_formats.py`;
- `pivot_layouts_build` (`capture/pivot_layouts.py build-write`, `build-read`), the builds `pivot_layouts` refreshes;
- `pivot_layouts` (`capture/pivot_layouts.py write`, `read`), with its Mac twin `pivot_layouts.tsv` (`mac`), read in
  `tests/test_pivot_refresh.py`;
- `pivot_shapes` (`capture/pivot_shapes.py write`, `read`), with its Mac twin `pivot_shapes.tsv`
  (`mac`), read in `tests/test_pivot_refresh.py`;
- `pivot_options` (`capture/pivot_options.py write`, `read`), with its Mac twin `pivot_options.tsv`
  (`mac`), read in `tests/test_pivot_refresh.py`;
- `pivot_values_first` (`capture/pivot_values_first.py write`, `read`), with its Mac twin
  `pivot_values_first.tsv` (`mac`), read in `tests/test_pivot_refresh.py`;
- `pivot_tabular_functions` (`capture/pivot_tabular_functions.py write`, `read`), with its Mac
  twin `pivot_tabular_functions.tsv` (`mac`), read in `tests/test_pivot_refresh.py`;
- `pivot_page_formats` (`capture/pivot_page_formats.py write`, `read`), with its Mac twin
  `pivot_page_formats.tsv` (`mac`), read in `tests/test_pivot_formats.py`;
- `pivot_tabular_formats` (`capture/pivot_tabular_formats.py write`, `read`), with its Mac twin
  `pivot_tabular_formats.tsv` (`mac`), read in `tests/test_pivot_refresh.py`;
- `pivot_fields` (`capture/pivot_fields.py write`, `read`), with its Mac twin `pivot_fields.tsv` (`mac`), read in
  `tests/test_pivot_refresh.py`;
- `pivot_pages` (`capture/pivot_pages.py write`, `read`), with its Mac twin `pivot_pages.tsv` (`mac`, on the kept
  Windows copies), read in `tests/test_pivot_refresh.py`;
- `pivot_filters` (`capture/pivot_filters.py write`, `read`), with its Mac twin `pivot_filters.tsv` (`mac`), read in
  `tests/test_pivot_refresh.py`;
- `pivot_widths` (`capture/pivot_widths.py write`, `read`), with its Mac twin `pivot_widths.tsv` (`mac`, the
  refreshes); read by no test: the widths are the caller's;
- `pivot_fit` (`capture/pivot_fit.py write`, `read`), with its Mac twin `pivot_fit.tsv` (`mac`, the refreshes); read
  by no test: the widths are the caller's;
- `pivot_shared` (`capture/pivot_shared.py write`, `read`), with its Mac twin `pivot_shared.tsv` (`mac`), read in
  `tests/test_pivot_refresh.py`;
- `pivot_functions` (`capture/pivot_functions.py write`, `read`), with its Mac twin `pivot_functions.tsv` (`mac`, on
  the kept Windows copies), read in `tests/test_pivot_create.py` and `tests/test_pivot_refresh.py`;
- `pivot_group` (`capture/pivot_group.py write`, `read`, on the copies its Mac run grouped and kept), with its Mac twin
  `pivot_group.tsv` (`mac`), read in `tests/test_pivot.py` and `tests/test_pivot_refresh.py`;
- `pivot_autogroup` (`capture/pivot_autogroup.py write`, `read`; a person step), without a Mac twin (Excel for Mac's
  AppleScript adds no field from the field list), read in `tests/test_pivot.py` and `tests/test_pivot_refresh.py`.

Where Windows is not captured, the reader follows the Mac.

xlio reports every font as written, at any position in a workbook's font list. It does not model
what `font_cut` shows: with every font distinct, Excel for Mac draws and measures a cell whose
font is past entry 1,000 in the default font, and Excel for Windows one past entry 999, while
the object model still reports the font as written (`tests/test_font_cut.py`).

## Known deviations

They are listed in [QUIRKS.md](QUIRKS.md), with the captures that show Excel's way.

## Test workbooks

`tests/files/excel/` holds the workbooks `capture/fixtures.py` had Excel save.
`tests/files/excel/vba_fixture.xlsm` was made once by a person in Excel for Windows, in a Windows
virtual machine: a new workbook, 1 in A1, a standard module `Module1` holding an empty
`Sub Fixture()` with a comment, saved as a macro-enabled workbook. It was copied to the Mac and
adopted without being opened (`capture/fixtures.py adopt`): stripped, and scanned with its VBA
project decompressed (`capture/vba.py`), which shows only Excel's standard references under
system paths (`stdole2.tlb`, Office's shared folder). `tests/test_preserve.py` patches it with the
other Excel-saved workbooks, the VBA project kept byte for byte.
`tests/files/marker_typed.xlsx`, `iterate_cached.xlsx` and `excel_formulas.xlsx` were saved by
Excel for Mac for xlrecalc's tests (https://github.com/sheetmill/xlrecalc/blob/main/CAPTURING.md)
and copied from there, stripped of paths and editors.
`tests/files/pivot_set_filters.xlsx` was saved by Excel for Windows (Microsoft 365, build
16.0.20527.20196, on 2026-12-09) after its object model made a pivot table for each kind of filter
and added the filter (`PivotFilters.Add2`; whole days asked for with given dates alone); it is
stripped of names and paths.

`tests/files/drawings/` holds the workbooks of `chart_change`, `chart_copy`, `chart_data_rule`,
`chart_defaults` and `drawing_cut`, whose recordings are in `tests/captures/drawings/`
(`capture/drawing_books.py` is their shared half; each script's docstring says what its workbook
holds). `chart_openpyxl_base.xlsx` and `chart_xlsxwriter_base.xlsx` were written by openpyxl 3.1.5 and
XlsxWriter 3.3.5, `chart_change_excel_mac.xlsx` was saved by Excel for Mac (`chart_change formatted`)
and stripped of names and paths, and the rest were written without Excel, from the parts their
scripts describe. The recordings were made for xlcraft, which uses xlio, and their Windows jobs name
it as their package. The headers of the five Mac recordings name no build: Excel 16.115 for Mac made
them (Microsoft 365, update channel Current, en_US), `chart_data_rule` on 2026-12-17 and the other
four on 2026-12-18. The headers of the Windows ones name the job and the build. `SHA256SUMS` pins
every file, and a test holds each job to the one its script writes. The headers of `chart_format`'s
recordings give `chart_change_excel_mac.xlsx` the folder it was in then, `tests/files/xlcraft/`.
