import { readFileSync } from "node:fs";
import { join } from "node:path";

import { packZipSync, unpackZipSync } from "@archive/zip-one-shot";
import {
  PALETTE_THEME_SHOWN,
  paletteThemeWorkbook
} from "@excel/__tests__/helpers/palette-theme-workbook";
import type { RowData } from "@excel/core/row";
import { ExcelStreamStateError } from "@excel/errors";
import { Stream, Workbook } from "@excel/index";
import { WorkbookReader } from "@excel/stream/workbook-reader";
import { WorkbookReader as BrowserWorkbookReader } from "@excel/stream/workbook-reader.browser";
import { describe, expect, it } from "vitest";

/**
 * `paletteThemeWorkbook` with its parts in the order Excel writes them: the sheets, then the theme and the styles.
 * `.node` because it reads Excel's own `.xlsb` save off disk.
 */
function excelOrdered(): Uint8Array {
  const parts = unpackZipSync(paletteThemeWorkbook());
  const order = [
    "[Content_Types].xml",
    "_rels/.rels",
    "xl/workbook.xml",
    "xl/_rels/workbook.xml.rels",
    "xl/worksheets/sheet1.xml",
    "xl/theme/theme1.xml",
    "xl/styles.xml"
  ];
  return packZipSync(new Map(order.map(path => [path, parts.get(path)!.data])));
}

const EXCEL_XLSB = join(__dirname, "../../__tests__/data/palette-theme.excel.xlsb");

type Reader = WorkbookReader | BrowserWorkbookReader;

/** Each cell's fill colour as `Workbook.resolveColor` answers it for the reader, read as the rows arrive. */
async function streamedFills(reader: Reader): Promise<(string | undefined)[]> {
  const shown: (string | undefined)[] = [];
  for await (const worksheet of reader) {
    for await (const row of worksheet as AsyncIterable<RowData>) {
      const { fill } = Stream.getCellView(Stream.getRowCell(row, 1));
      shown.push(
        Workbook.resolveColor(
          // The browser reader is the browser entry's `Stream.WorkbookReader`; this file runs on the Node one.
          reader as WorkbookReader,
          fill?.type === "pattern" ? fill.fgColor : undefined
        )
      );
    }
  }
  return shown;
}

describe("Workbook.resolveColor on a streaming reader", () => {
  for (const [platform, Reader] of [
    ["Node", WorkbookReader],
    ["browser", BrowserWorkbookReader]
  ] as const) {
    it(`resolves a cell's colour against the workbook's theme and palette, in Excel's part order (${platform})`, async () => {
      // `sharedStrings: "ignore"`: nothing else holds a sheet back, so the styles and theme must.
      const reader = new Reader(excelOrdered(), { styles: "cache", sharedStrings: "ignore" });
      expect(await streamedFills(reader)).toEqual(PALETTE_THEME_SHOWN);
    });

    it(`does so for an .xlsb Excel wrote (${platform})`, async () => {
      const reader = new Reader(new Uint8Array(readFileSync(EXCEL_XLSB)), { styles: "cache" });
      expect(await streamedFills(reader)).toEqual(PALETTE_THEME_SHOWN);
    });
  }

  it("refuses a reader that does not read the styles, and one that has not read them yet", async () => {
    const ignoring = new WorkbookReader(excelOrdered(), { styles: "ignore" });
    expect(() => Workbook.resolveColor(ignoring, { theme: 4 })).toThrow(ExcelStreamStateError);
    const unread = new WorkbookReader(excelOrdered(), { styles: "cache" });
    expect(() => Workbook.resolveColor(unread, { theme: 4 })).toThrow(/has not read/);
  });
});
