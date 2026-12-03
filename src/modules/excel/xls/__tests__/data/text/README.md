# Text workbooks saved as `.xls`

Fixtures for the HTML and SpreadsheetML 2003 readers (`src/modules/excel/xls/text`). Two files were written by
Microsoft Excel and are unedited; every other file is hand-written test input that no application produced — a
reader test, not a sample of what a producer writes.

| File                      | Provenance                                                                                                                                                                                                      | What it is                                                                                                                                                                                           |
| ------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `spreadsheetml-excel.xml` | **Genuine, unedited.** Microsoft Excel for Mac 16 (the file records `<Version>16.00</Version>`), `save … file format XML spreadsheet file format` through AppleScript, display alerts off                       | The workbook `../../read/features-source.ts` builds                                                                                                                                                  |
| `excel-web-page.mht`      | **Genuine, unedited.** The same Excel and workbook, `file format HTML file format`, which Excel for Mac writes as a "Single File Web Page" (its pages say `<meta name=Generator content="Microsoft Excel 15">`) | MHTML, one quoted-printable page per visible sheet                                                                                                                                                   |
| `excel-export.xls`        | Hand-written, modelled on Excel's "Web Page" output and reduced to the parts under test                                                                                                                         | `xmlns:x`, `<style>` classes with `mso-number-format`, `x:num`, `x:str` (with Excel's `'` quote prefix — Excel 16.115 opens `x:str="'007"` as `007`), `x:bool`, `x:fmla`, `x:err`, an `<xml>` island |
| `spreadsheetml-2003.xml`  | Hand-written to the layout Excel's "XML Spreadsheet 2003" export uses                                                                                                                                           | Styles with `Parent`, names at both scopes, R1C1 formulas, rich text, comments, merges, freeze panes, data validation, a hidden sheet, document properties                                           |
| `bare-table.xls`          | Hand-written                                                                                                                                                                                                    | A bare `<table border>` with `th` cells and no document around it                                                                                                                                    |
| `thead-first.xls`         | Hand-written                                                                                                                                                                                                    | A fragment starting at `<thead>`, with unclosed `<tr>`s                                                                                                                                              |
| `tr-only.xls`             | Hand-written                                                                                                                                                                                                    | A fragment of `<tr>`s with unclosed cells                                                                                                                                                            |
| `spans.html`              | Hand-written                                                                                                                                                                                                    | `caption`, `colspan`/`rowspan`, a paragraph between two tables                                                                                                                                       |
| `nested.html`             | Hand-written                                                                                                                                                                                                    | A table nested in a cell                                                                                                                                                                             |
| `windows-1252.xls`        | Hand-written, stored in windows-1252                                                                                                                                                                            | `<meta charset="windows-1252">`, bytes in that encoding                                                                                                                                              |
| `undeclared-latin1.xls`   | Hand-written, stored in windows-1252                                                                                                                                                                            | windows-1252 bytes with no declaration (invalid UTF-8)                                                                                                                                               |
| `bom-utf8.xls`            | Hand-written, stored in UTF-8 with a BOM                                                                                                                                                                        | UTF-8 with a byte order mark                                                                                                                                                                         |
| `gbk.xls`                 | Hand-written, stored in GBK                                                                                                                                                                                     | `<meta http-equiv content="…; charset=gbk">`, GBK bytes                                                                                                                                              |
| `utf16le.xls`             | Hand-written, stored in UTF-16LE with a BOM                                                                                                                                                                     | UTF-16LE with a byte order mark                                                                                                                                                                      |

`spreadsheetml-2003.xml` was written before a genuine export could be produced (LibreOffice 25's
`--convert-to 'xml:MS Excel 2003 XML'` fails in its XSLT export, and Excel needs its files inside its sandbox,
`~/Library/Containers/com.microsoft.Excel/Data/`). It stays for what the genuine one lacks — document
properties with an author and a title (Excel removed them, the source having none); `spreadsheetml-excel.xml` is
what Excel actually writes. The web page holds only the visible sheets, and each cell's displayed text rather than its
value.

## Excel as the oracle

Each `*.excel.xlsx` is the hand-written file beside it opened in Microsoft Excel 16 for Mac (`open workbook`, display
alerts off) and saved with `file format Excel XML file format` — unedited. `../../text/excel-oracle.node.test.ts`
compares the readers with them.

| Input                              | Excel's result                            | What it holds                                                                                            |
| ---------------------------------- | ----------------------------------------- | -------------------------------------------------------------------------------------------------------- |
| `unmarked-values.xls`              | `unmarked-values.excel.xlsx`              | 56 unmarked cell texts in column B — numbers, currencies, percentages, dates, times, formulas, booleans  |
| `spreadsheetml-page-setup.xml`     | `spreadsheetml-page-setup.excel.xlsx`     | Four sheets: no options, `Layout` only, every `PageSetup`/`Print` setting, `Print` without printer info  |
| `spreadsheetml-autofilter.xml`     | `spreadsheetml-autofilter.excel.xlsx`     | Hidden rows above, in and directly below an `AutoFilter` with no criteria                                |
| `spreadsheetml-autofilter-gap.xml` | `spreadsheetml-autofilter-gap.excel.xlsx` | The same with empty rows between the filter and the hidden rows below                                    |
| `spreadsheetml-arial-12.xml`       | `spreadsheetml-arial-12.excel.xlsx`       | `ss:Width` 120/80/60/30/10 pt with Arial 12 as the `Default` font; hidden rows with and without a height |

What Excel showed, and what the readers do:

- **Excel reads an HTML cell as typed input in the machine's locale**, and ignores the file's own conventions: the
  same `unmarked-values.xls` read `11/05/26` as 11 May on this (day-first) machine, and a page with `lang="de"` or
  `<x:DecimalSeparator>,` still read `1.234,56` as text and `3.200` as 3.2. A library has no machine locale, so the
  reader takes the convention from the file and otherwise refuses to guess — see `../../../text/html/value-typing.ts`.
- **`<title>` does not name the sheet**: Excel named the sheet of `unmarked-values.xls` (which has a title) after the
  file. `<x:ExcelWorksheet><x:Name>` does name it.
- **A hidden row inside an `AutoFilter` with no criteria opens visible**, and the filter grows over the rows of values
  directly below it (`A2:A4` became `A2:A5`); rows above the filter, and below a gap, stay hidden. That is why
  `c-ss2003.xml`'s hidden row 5 opened visible; a hidden row outside a filter opens hidden in every variant tried
  (no height, `ss:Height`, `ss:AutoFitHeight="0"`, both).
- **Excel for Mac counts column widths at 72 dpi**: 120 pt is 20 characters of Arial 10 or Calibri 11 (a 6-px digit),
  17.14 of Arial 12 (7 px). This library, like Excel for Windows, counts at 96 dpi — 160 px, 22.86 characters of a
  7-px digit, 17.78 of Arial 12's 9-px one. Both are the same 120 pt in their own unit; the reader now uses the
  `Default` font's digit width rather than a fixed 7 px.
- **Printer settings need `ValidPrinterInfo`**: without it Excel opened `Scale` and `PaperSizeIndex` as unset. With
  no `PageMargins`, Excel gave the sheet Excel 2003's margins (0.75/1/0.5), not the XLSX defaults.

`unmarked-values.xls`, cell by cell (Excel's format in brackets where it set one; ✓ = the reader agrees):

| Text                                     | Excel                                       | Reader                                          |     |
| ---------------------------------------- | ------------------------------------------- | ----------------------------------------------- | --- |
| `007`, `00.5`                            | 7, 0.5                                      | text — the zeros cannot be restored             | ✗   |
| `0.5`, `+5`, `.5`, `5.`                  | numbers                                     | numbers                                         | ✓   |
| `1,234,567`, `1,234`                     | numbers [`#,##0`]                           | same                                            | ✓   |
| `12,345.6`, `$1,234.50`                  | [`#,##0.00`], [`"$"#,##0.00_);…`]           | same                                            | ✓   |
| `1,2345`                                 | 12345 [`#,##0`]                             | text — not a valid grouping                     | ✗   |
| `1,23`, `1.234,56`, `12,5`, `1 234`      | text                                        | text (no decimal-comma evidence)                | ✓   |
| `(12.00)`, `-0`, `0`                     | -12, 0, 0                                   | same                                            | ✓   |
| `12-`, `−12` (U+2212)                    | text                                        | -12                                             | ✗   |
| `-$5`, `$-5`, `$(5)`                     | -5 [`"$"#,##0_);…`]                         | same                                            | ✓   |
| `€12`, `12€`                             | 12 [`[$€-2]\ #,##0;…`], [`#,##0\ [$€-1];…`] | same                                            | ✓   |
| `£3`, `¥5`, `USD 12`, `12 USD`           | text                                        | numbers with a currency format                  | ✗   |
| `12.5%`, `1,234.5%`, `(5%)`, `5 %`       | [`0.00%`], [`0.00%`], [`0%`], [`0%`]        | same                                            | ✓   |
| `1e3`, `1.5E+3`                          | [`0.00E+00`]                                | same                                            | ✓   |
| `1234567890123456`                       | 1234567890123450                            | text — Excel drops the 16th digit               | ✗   |
| `123456789012345`                        | number                                      | number                                          | ✓   |
| `2026-11-05 14:30`                       | date [22, the short date and time]          | same                                            | ✓   |
| `2026-11-05T14:30:00`                    | text                                        | date — ISO is unambiguous                       | ✗   |
| `2026/11/05`, `5-Nov-2026`               | date [14, the short date], [`d-mmm-yy`]     | same                                            | ✓   |
| `11/05/26`, `13/02/2026`                 | 11 May, 13 Feb (machine is day-first)       | text — the column holds both orders             | ✗   |
| `02/13/2026`, `05.11.2026`, `2026-02-30` | text                                        | text                                            | ✓   |
| `14:30`, `2:30 PM`, `12:30:45`           | times [`h:mm`], [`h:mm AM/PM`], [`h:mm:ss`] | same — a `Date` on 1899-12-31, as from `.xlsx`  | ✓   |
| `1-2`, `3/4`                             | dates in the current year [`d-mmm`]         | text — no year in the file                      | ✗   |
| `=1+2`, `=B1*2`                          | formulas                                    | formulas (no cached result; Excel recalculates) | ✓   |
| `=FOO(`                                  | text                                        | text                                            | ✓   |
| `TRUE`, `true`                           | `true`                                      | `true`                                          | ✓   |
