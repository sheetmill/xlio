# Binary workbooks

`xlio.open` reads a binary workbook (`.xlsb`) as the xlsx file of the same workbook: each binary part
is converted as it is read. What it reads follows Excel's own files: the same workbooks saved by
Excel for Mac in both formats, which xlio reads alike (capture `binary_twins`). Where those files and
the format's description, [\[MS-XLSB\]](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/),
disagree, xlio follows the files.

## What Excel leaves out

Three things an `.xlsx` holds are not in the `.xlsb` that Excel for Mac saves of the same workbook, so
xlio does not find them there: a row's flag for showing phonetic guides, the id of a note (`Comment.uid`),
and a form control's properties (`Sheet.controls`), whose shape is still in `Sheet.legacy_drawing`.

## Read by the specification, not captured

No file Excel saved holds these, so they are read as [MS-XLSB] describes them; Excel may do
otherwise. Each is marked so in the source, where it is read.

- the protection of revisions: `lockRevision` and the password of its own (`revisionsPassword`, `revisionsHashValue`)
- a row that shows phonetic guides: Excel for Mac leaves the flag out of the `.xlsb`
- page breaks a pivot table makes: `pt`
- who may change a protected range without its password: the security descriptor, which is listed as not read
- fonts condensed, extended or of a character set: `condense`, `extend`, `charset`
- a sheet's scrolling, filter and formatting flags: `syncHorizontal`, `filterMode`, `enableFormatConditionsCalculation`
- minimized windows: `minimized`
- a sheet calculated on opening: `sheetCalcPr`
- every formula calculated on opening: `fullCalcOnLoad`
- the range an embedded workbook shows: `oleSize`
- a table's row for new data, its cell styles and borders: `insertRow`, `dataCellStyle`, `tableBorderDxfId` and others
- a column of a query or of XML, its cell styles: `uniqueName`, `queryTableFieldId`, `dataCellStyle` and others
- a total's own formula, a column's array formula: `totalsRowFormula`, `array`
- slicer style elements without data or under the pointer: `hoveredSelectedItemWithData` and others
- a relative indent in a differential format: `relativeIndent`
- a differential format written twice: for two versions of Excel; the later is kept
- the text of a rule only the extension has: `text`
- texts kept in their cell: `inlineStr`
- the functions of an add-in: their names, by the link they are behind
- a reference to a sheet deleted since: `#REF!` for the sheet
- tables of a query or of XML: `tableType`
- a password to change the file: `fileSharing`
- how an extension's rule writes a number: a color scale's or an icon set's, `xm:f`
- a data bar only the extension has, without its values: `showValue`
- an extension's format in a record of its own kind: `BrtDXF14`, where Excel writes the older record

What Excel does with a damaged binary workbook, and what it refuses in one, is not captured either:
xlio refuses a part it cannot read to its end, and a record shorter than its fields.
