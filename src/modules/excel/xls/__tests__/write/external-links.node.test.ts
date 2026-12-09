import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { Cell, Workbook } from "@excel/index";
import { decodeVirtualPath, externalLinkTarget } from "@excel/xls/read/external-books";
import { virtualPath } from "@excel/xls/write/external-links";
import { describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/${name}`, import.meta.url))));

/** A workbook's links, without the ids a write assigns, and its formulas with their cached results. */
async function links(bytes: Uint8Array): Promise<unknown> {
  const wb = await Workbook.read(bytes);
  const ws = Workbook.getWorksheet(wb, "Main")!;
  return {
    links: wb.externalLinks.map(({ rId: _rId, preserved: _kept, ...link }) => link),
    formulas: ["A1", "A2", "A3", "A4", "A5"].map(address => [
      Cell.getFormula(ws, address),
      (Cell.getValue(ws, address) as { result?: unknown }).result
    ])
  };
}

describe("links to other workbooks written to .xls", () => {
  it("are what Excel 16 reads from the file: the books, their sheets, the cached values, the formulas", async () => {
    // `written-external-links.excel.xlsx` is Excel reading the `.xls` this write makes of Excel's own XLSX.
    const written = await Workbook.toBuffer(
      await Workbook.read(data("excel-external-links.excel.xlsx")),
      { format: "xls" }
    );
    expect(await links(written)).toEqual(await links(data("written-external-links.excel.xlsx")));
  });

  it("write a reference across another workbook's sheets, and one read from BIFF5", async () => {
    const read = await Workbook.read(
      await Workbook.toBuffer(await Workbook.read(data("excel-biff5.xls")), { format: "xls" })
    );
    const ws = Workbook.getWorksheet(read, "Data")!;
    expect(Cell.getFormula(ws, "B39")).toBe("'[2]Sheet One'!$A$1+[1]Sheet1!B2");
    expect(Cell.getFormula(ws, "B40")).toBe("SUM([1]Sheet1:Sheet2!A1)");
  });

  it.each([
    "ext.xlsx",
    "dir/ext%20book.xlsx",
    "../up/book.xls",
    "file:///C:\\data\\book.xlsx",
    "file:///\\\\server\\share\\book.xlsx",
    "https://example.com/book.xlsx"
  ])("store the path %s as Excel encodes one, which reads back as the same target", target => {
    expect(externalLinkTarget(decodeVirtualPath(virtualPath(target)))).toBe(target);
  });
});
