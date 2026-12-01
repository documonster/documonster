/**
 * The text readers against what Excel itself made of the same files: each `*.excel.xlsx` in `../data/text` is the
 * file beside it opened in Excel 16 for Mac and saved as a workbook (see the README there). Where this reader
 * deliberately differs, the cell is listed with the reason, so an agreement that stops holding fails here.
 */

import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import { Cell, Workbook, Worksheet } from "@excel";
import { addWorksheet, createWorkbook } from "@excel/core/workbook.browser";
import type { WorksheetData } from "@excel/core/worksheet-core";
import { getWidth } from "@excel/surface/column";
import { isHidden as isRowHidden } from "@excel/surface/row";
import { getAutoFilter } from "@excel/surface/worksheet";
import { loaded } from "@excel/xls/__tests__/text/parsed-workbook";
import { parseHtmlWorkbook } from "@excel/xls/text/html/read";
import { parseSpreadsheetMl } from "@excel/xls/text/spreadsheetml/read";
import { describe, expect, it } from "vitest";

const DATA = join(dirname(fileURLToPath(import.meta.url)), "../data/text");
const file = (name: string): Uint8Array => new Uint8Array(readFileSync(join(DATA, name)));

async function excelSheets(name: string): Promise<WorksheetData[]> {
  return Workbook.listWorksheets(await Workbook.read(file(name))) as WorksheetData[];
}

/** A cell as both sides can be compared: a formula by its expression (Excel caches a result this reader cannot). */
function comparable(ws: WorksheetData, row: number, col: number): unknown {
  const value = Cell.getValue(ws, { row, col });
  if (value !== null && typeof value === "object" && "formula" in value) {
    return { formula: value.formula };
  }
  // A time of day: Excel's workbook reads back as a date on 1899-12-31, this reader's as the day fraction.
  if (value instanceof Date && value.getUTCFullYear() < 1900) {
    return Math.round(((value.getTime() - Date.UTC(1899, 11, 31)) / 86400000) * 1e9) / 1e9;
  }
  return typeof value === "number" ? Math.round(value * 1e9) / 1e9 : value;
}

describe("HTML cells typed as Excel types them", () => {
  /**
   * Rows of `unmarked-values.xls` (column B) where the reader does not do what this Excel did, and why. Excel reads
   * the cells as it reads typed input in its own locale — this machine's is day-first with `.` decimals — so its
   * answer for a locale-dependent text is not one a file can be read to; see `value-typing.ts`.
   */
  const DIFFERENT: Record<number, string> = {
    1: "007: Excel drops the zeros, which cannot be undone — kept as text",
    3: "00.5: likewise",
    8: "12-: a trailing minus, which Excel's locale does not use and the reader accepts",
    9: "−12: U+2212, likewise",
    11: "USD 12: a currency code Excel's locale does not know",
    12: "12 USD: likewise",
    15: "£3: a currency Excel's locale does not know",
    16: "¥5: likewise",
    22: "1234567890123456: Excel keeps fifteen digits and zeroes the rest — kept as text",
    25: "2026-11-05T14:30:00: ISO with `T`, which Excel leaves as text",
    26: "11/05/26: day and month order unknown — the column holds both orders",
    27: "13/02/2026: likewise, the column holds both orders",
    42: "1,2345: Excel accepts any grouping; a group of four is not a number here",
    55: "1-2: a day and month with no year, which Excel completes with the current year",
    56: "3/4: likewise"
  };

  it("agrees cell for cell except where listed", async () => {
    const ours = loaded(parseHtmlWorkbook(file("unmarked-values.xls"))).workbook._worksheets.find(
      Boolean
    )!;
    const [excel] = await excelSheets("unmarked-values.excel.xlsx");
    for (let row = 1; row <= 56; row++) {
      const expected = {
        value: comparable(excel!, row, 2),
        numFmt: Cell.getNumFmt(excel!, { row, col: 2 })
      };
      const actual = {
        value: comparable(ours, row, 2),
        numFmt: Cell.getNumFmt(ours, { row, col: 2 })
      };
      if (DIFFERENT[row] === undefined) {
        expect(actual, `B${row}`).toEqual(expected);
      } else {
        expect(actual, `B${row}: ${DIFFERENT[row]}`).not.toEqual(expected);
      }
    }
  });
});

describe("SpreadsheetML read as Excel reads it", () => {
  it("reads page setup and print settings", async () => {
    const ours = loaded(parseSpreadsheetMl(file("spreadsheetml-page-setup.xml")));
    const excel = await excelSheets("spreadsheetml-page-setup.excel.xlsx");
    const sheets = ours.workbook._worksheets.filter(Boolean);
    const keys = [
      "orientation",
      "horizontalCentered",
      "verticalCentered",
      "firstPageNumber",
      "fitToPage",
      "fitToWidth",
      "fitToHeight",
      "paperSize",
      "scale",
      "verticalDpi",
      "showGridLines",
      "showRowColHeaders",
      "blackAndWhite",
      "draft",
      "pageOrder",
      "cellComments",
      "errors",
      "copies"
    ] as const;
    const defaults = (addWorksheet(createWorkbook(), "x") as WorksheetData).pageSetup;
    // Sheet D's `Print` has no `ValidPrinterInfo`: Excel writes `scale="0"`, `paperSize="0"` for it, which reads back
    // as no setting; the reader leaves the defaults.
    for (const [index, ws] of sheets.entries()) {
      const theirs = excel[index]!;
      expect(Worksheet.getName(ws)).toBe(Worksheet.getName(theirs));
      expect(ws.pageSetup.margins, Worksheet.getName(ws)).toEqual(theirs.pageSetup.margins);
      expect(ws.headerFooter.oddHeader ?? null).toBe(theirs.headerFooter.oddHeader ?? null);
      expect(ws.headerFooter.oddFooter ?? null).toBe(theirs.headerFooter.oddFooter ?? null);
      for (const key of keys) {
        if (index === 3 && (key === "scale" || key === "paperSize")) {
          continue;
        }
        expect(ws.pageSetup[key], `${Worksheet.getName(ws)} ${key}`).toEqual(
          // Excel writes `verticalDpi="0"` for a sheet whose printer it does not know: no setting.
          (theirs.pageSetup[key] === 0 ? undefined : theirs.pageSetup[key]) ?? defaults[key]
        );
      }
    }
    expect(sheets[3]!.pageSetup.scale).toBe(100);
    expect(ours.diagnostics.lost).toEqual([]);
  });

  it("shows the rows an autofilter with no criteria covers, and grows it over the rows below", async () => {
    for (const name of ["spreadsheetml-autofilter", "spreadsheetml-autofilter-gap"]) {
      const ws = loaded(parseSpreadsheetMl(file(`${name}.xml`))).workbook._worksheets.find(
        Boolean
      )!;
      const [excel] = await excelSheets(`${name}.excel.xlsx`);
      for (let row = 1; row <= 10; row++) {
        expect(isRowHidden(ws, row), `${name} row ${row}`).toBe(isRowHidden(excel!, row));
      }
      expect(getAutoFilter(ws)).toEqual(getAutoFilter(excel!));
    }
  });

  it("counts column widths in the default font's digits, and makes that font the workbook's", async () => {
    const ours = loaded(parseSpreadsheetMl(file("spreadsheetml-arial-12.xml")));
    const ws = ours.workbook._worksheets.find(Boolean)!;
    expect(ours.workbook._defaultFont).toMatchObject({ name: "Arial", size: 12 });
    // 120 pt is 160 px, and Arial 12's digit is 9 px wide. Excel for Mac counts on a 72-dpi screen, where the digit is
    // 7 px of 120: its widths are each this reader's × 9/7 × 3/4 — the same distance in its own unit.
    const [excel] = await excelSheets("spreadsheetml-arial-12.excel.xlsx");
    for (const [col, points] of [
      [1, 120],
      [2, 80],
      [3, 60],
      [4, 30],
      [5, 10]
    ] as const) {
      expect(getWidth(ws, col)).toBeCloseTo((points * 4) / 3 / 9, 2);
      expect(getWidth(excel!, col)).toBeCloseTo(points / 7, 2);
    }
  });
});
