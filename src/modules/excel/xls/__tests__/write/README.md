# `.xls` writer: how it is verified

The unit and structure tests here (`biff-writer`, `ptg-encode`, `structure`, `features`) pin records against
[MS-XLS] and run everywhere. `libreoffice.node.test.ts` opens the output in LibreOffice and skips without it.
Microsoft Excel is the final judge, and is driven by hand (scripted Excel needs a desktop session), as recorded
below.

## Excel oracle (Excel for Mac 16, December 2026)

Each source was written to `.xls` (`unsupported: "ignore"`, the report kept), opened in Excel by AppleScript with
alerts **on** (a repair or recalculation prompt blocks `open`, so a hang is a failure), saved by Excel as `.xlsx`,
and that file read back with this library's XLSX reader. Compared against the source model: every non-empty cell's
value (formula text for formula cells, `_xlfn.` stripped), notes' text, hyperlink text and target, sheet names and
states, merges and the autofilter range. A cell the report names as lost is excluded; a merged cell's follower is
excluded (Excel shows its master).

- 28 workbooks: `feature-workbook.ts` and the 27 `.xlsx` files in `src/modules/excel/__tests__/data/` — about
  10,000 facts. All 28 opened with no dialog; **0 differences** beyond the reported losses. The feature workbook's
  `B13` shows `61.99` against the cached `59.97`: Excel recalculated, as it is asked to (below).
- A dedicated workbook with hyperlinks (URL with tooltip, in-document, relative file, `mailto:`), notes on two sheets
  (one with rich runs and CJK text), an autofilter and a legacy workbook password: all present in Excel's save. The
  tooltip is in Excel's XML (`tooltip="tip"`); this library's XLSX reader does not read it back.
- Conditional formatting (`cellIs` > and between, `expression` with a relative reference; bold/italic/colour font,
  solid fill, bottom border): Excel's save carries the same rules, formulas (`MOD(B1,4)=0`) and differential formats.
- RC4 CryptoAPI encryption: Excel opens the file with `open workbook … password "pw"` and shows the values; the
  library's reader decrypts it, and refuses a wrong password.

## The recalculation prompt, and the version stamp

Excel once stopped on open with "Reference cells outside the row and column limit of an earlier version of Excel …
Do you want Excel to recalculate all formulas?". Its cause is the version the file claims:

| BOF stamp                                                                           | `RecalcId`                                    | Excel on open                                                                                              |
| ----------------------------------------------------------------------------------- | --------------------------------------------- | ---------------------------------------------------------------------------------------------------------- |
| Excel 2003 (`verXLHigh` 0, `verLastXLSaved` 0) — the old writer                     | none                                          | recalculates as for an earlier version; that path prompts when a post-2003 function (`IFERROR`) is present |
| Excel 2016 (`0x4F5A`, `0x07CD`, `0x000200C1`, `0x00000806`), as Excel itself writes | Excel's own engine (`0x000EEA35`)             | trusts the cached values (a wrong cache stays)                                                             |
| Excel 2016                                                                          | Excel 2007's engine (124519), or any older id | recalculates silently — **what the writer does**                                                           |
| Excel 2016                                                                          | none                                          | recalculates (not checked for a prompt)                                                                    |

Measured with a cached result deliberately wrong (`A1*3` cached as 999). BIFF8 has no one-off "calculate on load"
flag (`ForceFullCalculation` is a persistent workbook setting Excel would keep), so naming an older engine in
`RecalcId` is the `.xls` form of the XLSX writer's `fullCalcOnLoad="1"`. `features.test.ts` pins both records.

## Still reported as lost

Tables, pivot tables, charts, images and shapes, sparklines, form and legacy controls, threaded comments,
watermarks, sort state, Excel 2007 conditional-format rules (data bars, colour scales, icon sets, top-N, text/date
rules, a fourth rule per range, a number format in a rule), autofilter criteria beyond two values or of the 2007
kinds, a note's box geometry and visibility (the model holds neither; notes are written hidden at Excel's default
place), and the sheet protection password (the model keeps only the SHA-512 hash).
