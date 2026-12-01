# `.xls` reader tests

## Where a validation's relative references are measured from

A `DV` record ([MS-XLS] 2.4.123) stores its formulas once for all its ranges, with relative references as offsets
(`PtgRefN`, `PtgAreaN`) from an anchor cell the record does not name. **Excel's anchor is the top-left of the bounding
box of all the ranges** — the smallest first row and the smallest first column, which need not be a cell of any range.

Established against Excel 16 for Mac, not taken from the specification:

- `sqref="C5:C9 A1:A3"`, formula `B5>0`: Excel writes the ranges in that order and the formula as `PtgRefN` +4 rows,
  +1 column, and reports `Validation.Formula1` as `=B5>0` in A1 and `=D9>0` in C5. Anchor A1.
- `sqref="C2:C3 A5:A9"`, same formula: `PtgRefN` +3, +1; `=D5>0` in C2, `=B8>0` in A5. Anchor A2 — in neither range,
  and not C2, the first range's top-left.

Excel reads its own `.xls` back the same way, and its XLSX of the workbook keeps `sqref="C5:C9 A1:A3"` with
`<formula1>B5&gt;0</formula1>`: XLSX measures from the same anchor. LibreOffice uses the first range's top-left
instead, so a LibreOffice-written `.xls` with several ranges reads differently in Excel. The writer must anchor at the
bounding box's top-left (`boundingTopLeft`) for Excel to show the formula that was written.

`excel-extras.xls` holds the first case; `excel-fixtures.node.test.ts` checks it.
