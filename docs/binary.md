# Binary workbooks

`xlio.open` reads a binary workbook (`.xlsb`) as the xlsx file of the same workbook: each binary part
is converted as it is read. What it reads follows Excel's own files: the same workbooks saved by
Excel for Mac in both formats, which xlio reads alike (capture `binary_twins`). Where those files and
the format's description, [\[MS-XLSB\]](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/),
disagree, xlio follows the files.

## Read by the specification, not captured

No file Excel saved holds these, so they are read as [MS-XLSB] describes them; Excel may do
otherwise. Each is marked so in the source, where it is read.

- sheet properties beyond the captured ones: the sheet properties `syncHorizontal`, `filterMode` and `enableFormatConditionsCalculation`
- hidden and minimized windows: a window's `visibility` and `minimized`
- the protection of revisions: `lockRevision` and the password of its own (`revisionsPassword`, `revisionsHashValue`)
- a row that shows phonetic guides: Excel for Mac leaves the flag out of the `.xlsb`
- page breaks a pivot table makes: `pt`
- who may change a protected range without its password: the security descriptor, which is listed as not read
- fonts condensed, extended or of a character set: `condense`, `extend`, `charset`
- a pivot table's button in a cell format: `pivotButton`
- a relative indent in a differential format: `relativeIndent`
- table style elements beyond the captured ones: elements such as `firstColumn` and `pageFieldLabels`, by their numbers
- a differential format written twice: for two versions of Excel; the later is kept
- icon sets beyond the captured ones: `3Signs`, `4RedToBlack` and others, by their numbers
- input modes beyond the captured ones: a validation's `imeMode`, by its number
- the text of a rule only the extension has: `text`
- phonetic guides in a string: their runs, type and alignment
- texts kept in their cell: `inlineStr`
- a defined name's comment: `comment`
- the functions of an add-in: their names, by the link they are behind
- workbook settings beyond the date system: `showObjects`, `filterPrivacy`, `backupFile`, `updateLinks`
- calculation settings beyond manual calculation: `fullCalcOnLoad`, `refMode`, `iterate` and its limits, `fullPrecision`, `forceFullCalc`
- a reference to a sheet deleted since: `#REF!` for the sheet
- dynamic filters beyond the captured ones: by their numbers
- tables of a query or of XML: `tableType`
- watched cells: `cellWatch`
- how a sheet shows phonetic guides: `phoneticPr`
- a password to change the file: `fileSharing`
- a data bar only the extension has, without its values: `showValue`
- an extension's format in a record of its own kind: `BrtDXF14`, where Excel writes the older record

What Excel does with a damaged binary workbook, and what it refuses in one, is not captured either:
xlio refuses a part it cannot read to its end, and a record shorter than its fields.
