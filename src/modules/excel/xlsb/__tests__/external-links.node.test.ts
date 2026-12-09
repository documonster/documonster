/**
 * Links to other workbooks in XLSB, against the workbook Excel itself saved.
 *
 * `data/excel-external-links.xlsb` is the workbook of `xls/__tests__/data/excel-external-links.excel.xlsx` — formulas
 * reading two other workbooks, with values cached of them — saved by Excel 16 as XLSB: a `BrtSupBookSrc` per book in
 * the workbook part and a link part each (`BrtBeginSupBook`, `BrtSupTabs`, a `BrtExternTableStart` … `End` per sheet
 * with cached cells). `data/written-external-links.excel.xlsx` is Excel reading the XLSB this library writes of it.
 *
 * `.node` because it reads fixtures off disk.
 */
import { readFile } from "node:fs/promises";

import { Cell, Stream, Workbook } from "@excel";
import { describe, expect, it } from "vitest";

async function load(path: string): Promise<Uint8Array> {
  return new Uint8Array(await readFile(`src/modules/excel/${path}`));
}

/** A workbook's links, without the ids a write assigns, and its formulas with their cached results. */
async function links(bytes: Uint8Array): Promise<unknown> {
  const { workbook, lost } = await Workbook.readWithDiagnostics(bytes);
  const ws = Workbook.getWorksheets(workbook)[0]!;
  return {
    lost,
    links: workbook.externalLinks.map(({ rId: _rId, preserved: _kept, ...link }) => link),
    formulas: ["A1", "A2", "A3", "A4", "A5"].map(address => [
      Cell.getFormula(ws, address),
      (Cell.getValue(ws, address) as { result?: unknown } | null)?.result
    ])
  };
}

describe("links to other workbooks in XLSB", () => {
  it("are read as Excel reads them: the books, their sheets, the cached values", async () => {
    expect(await links(await load("xlsb/__tests__/data/excel-external-links.xlsb"))).toEqual(
      await links(await load("xls/__tests__/data/excel-external-links.excel.xlsx"))
    );
  });

  it("are written so Excel reads them back the same", async () => {
    const written = await Workbook.toBuffer(
      await Workbook.read(await load("xls/__tests__/data/excel-external-links.excel.xlsx")),
      { format: "xlsb" }
    );
    expect(await links(written)).toEqual(
      await links(await load("xlsb/__tests__/data/written-external-links.excel.xlsx"))
    );
  });

  for (const format of ["xlsx", "xlsb"] as const) {
    it(`are written by the streaming writer, declared before the rows that use them (${format})`, async () => {
      const writer = new Stream.WorkbookWriter({ format });
      const link = Workbook.addExternalLink(writer, {
        target: "ext.xlsx",
        sheetNames: ["Sheet1", "Sheet2"],
        cachedValues: { Sheet1: { A1: 10 }, Sheet2: { A1: 5 } }
      });
      expect(Workbook.listExternalLinks(writer)).toEqual([link]);
      expect(Workbook.getExternalLink(writer, "EXT.xlsx")).toBe(link);
      const ws = Workbook.addWorksheet(writer, "Main");
      ws.addRow([]);
      Cell.setValue(ws, "A1", { formula: "SUM([1]Sheet1:Sheet2!A1)", result: 15 });
      const read = await Workbook.read(await writer.toBuffer());
      expect(read.externalLinks.map(({ rId: _rId, ...rest }) => rest)).toEqual([
        {
          index: 1,
          target: "ext.xlsx",
          targetMode: "External",
          sheetNames: ["Sheet1", "Sheet2"],
          cachedValues: { Sheet1: { A1: 10 }, Sheet2: { A1: 5 } }
        }
      ]);
      expect(Cell.getFormula(Workbook.getWorksheet(read, "Main")!, "A1")).toBe(
        "SUM([1]Sheet1:Sheet2!A1)"
      );
    });
  }
});
