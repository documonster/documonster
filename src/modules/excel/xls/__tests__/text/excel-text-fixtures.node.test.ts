import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { Cell, DataValidation, Workbook, Worksheet } from "@excel/index";
import { buildFeaturesWorkbook } from "@excel/xls/__tests__/read/features-source";
import { loaded } from "@excel/xls/__tests__/text/parsed-workbook";
import { sniffTextWorkbook } from "@excel/xls/text/detect";
import { parseHtmlWorkbook } from "@excel/xls/text/html/read";
import { parseSpreadsheetMl } from "@excel/xls/text/spreadsheetml/read";
import { describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../data/text/${name}`, import.meta.url))));

describe("the XML Spreadsheet 2003 Microsoft Excel saved", () => {
  const bytes = data("spreadsheetml-excel.xml");
  const { workbook, diagnostics } = loaded(parseSpreadsheetMl(bytes));
  const source = buildFeaturesWorkbook();

  it("reads the visible sheets' values, formulas and styles as the source holds them", () => {
    expect(sniffTextWorkbook(bytes)).toBe("spreadsheetml");
    const ws = Workbook.getWorksheet(workbook, "Data")!;
    const want = Workbook.getWorksheet(source, "Data")!;
    for (const address of ["A1", "B1", "C1", "D1", "E1", "F1", "G1", "H1", "A2"]) {
      expect(Cell.getValue(ws, address), address).toEqual(Cell.getValue(want, address));
    }
    expect(Cell.getValue(ws, "B2")).toMatchObject({ formula: "B1*2", result: 84 });
    expect(Cell.getValue(ws, "E2")).toMatchObject({ formula: "Other!A1+1", result: 2 });
    // `Short Date` is built-in format 14, read as the XLSX reader reads that: kept by its id, which has no code.
    expect(Cell.getStyle(ws, "F1").numFmt).toBeUndefined();
    expect(Cell.getStyle(ws, "F1").numFmtId).toBe(14);
    expect(Cell.getFont(ws, "A12")).toMatchObject({ bold: true, italic: true, underline: true });
    expect(Cell.getAlignment(ws, "B12")).toEqual({
      horizontal: "left",
      indent: 2,
      textRotation: 45
    });
    expect(ws.pageSetup.printArea).toBe("A1:H20");
    expect(ws.pageSetup.printTitlesRow).toBe("1:1");
    expect(Worksheet.getModel(ws).mergeCells).toEqual(["A14:C15"]);
  });

  it("reads Excel's list validations, an empty CellRangeList beside a literal list included", () => {
    const ws = Workbook.getWorksheet(workbook, "Data")!;
    expect(DataValidation.find(ws, "B21")).toMatchObject({
      type: "list",
      formulae: ['"Yes,No,Maybe"']
    });
    expect(DataValidation.find(ws, "A20")).toMatchObject({ type: "list", formulae: ["Choices"] });
    expect(diagnostics.lost).toEqual([]);
  });
});

describe("the Single File Web Page Microsoft Excel saved", () => {
  const bytes = data("excel-web-page.mht");

  it("reads one sheet per page the frameset names", () => {
    expect(sniffTextWorkbook(bytes)).toBe("html");
    const { workbook, diagnostics } = loaded(parseHtmlWorkbook(bytes));
    expect(Workbook.getWorksheets(workbook).map(ws => Worksheet.getName(ws))).toEqual([
      "Data",
      "Other"
    ]);
    expect(diagnostics.encoding).toBe("utf-8");
    expect(diagnostics.lost).toEqual([]);
    const ws = Workbook.getWorksheet(workbook, "Data")!;
    expect(Cell.getValue(ws, "A1")).toBe("Text");
    expect(Cell.getValue(ws, "A2")).toBe("Ünïcödé 中文 text");
    // A web page holds what the cell showed, not the value behind it.
    expect(Cell.getValue(ws, "C1")).toBe(3.14);
    expect(Cell.getValue(Workbook.getWorksheet(workbook, "Other")!, "B1")).toBe("one");
  });
});
