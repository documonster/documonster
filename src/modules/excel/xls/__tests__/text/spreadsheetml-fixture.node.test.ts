import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import { readXlsInto } from "@excel/core/workbook-format";
import { createWorkbook } from "@excel/core/workbook.browser";
import { ExcelUnsupportedFeatureError } from "@excel/errors";
import { getHyperlink, getNote, getStyle, getValue } from "@excel/surface/cell";
import { getWidth, isHidden as isColumnHidden } from "@excel/surface/column";
import { find as findValidation } from "@excel/surface/data-validation";
import { getModel as getNamesModel } from "@excel/surface/defined-names";
import { toString as rangeToString } from "@excel/surface/range";
import { getHeight, isHidden as isRowHidden } from "@excel/surface/row";
import { getMergedRegions, getName } from "@excel/surface/worksheet";
import { loaded } from "@excel/xls/__tests__/text/parsed-workbook";
import { sniffTextWorkbook } from "@excel/xls/text/detect";
import { parseSpreadsheetMl } from "@excel/xls/text/spreadsheetml/read";
import { describe, expect, it } from "vitest";

const DATA = join(dirname(fileURLToPath(import.meta.url)), "../data/text");
const bytes = new Uint8Array(readFileSync(join(DATA, "spreadsheetml-2003.xml")));

describe("SpreadsheetML 2003 fixture", () => {
  const { workbook, diagnostics } = loaded(parseSpreadsheetMl(bytes));
  const sheets = workbook._worksheets.filter(Boolean);
  const ws = sheets[0]!;

  it("is sniffed as SpreadsheetML", () => {
    expect(sniffTextWorkbook(bytes)).toBe("spreadsheetml");
  });

  it("reads properties, sheets and their state", () => {
    expect(workbook.creator).toBe("Fixture Author");
    expect(workbook.lastModifiedBy).toBe("Someone Else");
    expect(workbook.title).toBe("Fixture Title");
    expect(workbook.created.toISOString()).toBe("2024-01-15T09:30:00.000Z");
    expect(sheets.map(sheet => getName(sheet))).toEqual(["Data", "Other"]);
    expect(sheets[1]!.state).toBe("hidden");
    expect(ws.properties.tabColor).toEqual({ indexed: 10 });
    expect(ws.views[0]).toMatchObject({ state: "frozen", xSplit: 1, ySplit: 1 });
  });

  it("reads typed data", () => {
    expect(getValue(ws, "A1")).toBe("Name");
    expect(getValue(ws, "A2")).toBe("0012");
    expect(getValue(ws, "B2")).toBe(1234.5);
    expect(getValue(ws, "C2")).toEqual(new Date(Date.UTC(2024, 0, 15)));
    expect(getValue(ws, "D2")).toBe(true);
    expect(getValue(ws, "E2")).toEqual({ error: "#DIV/0!" });
  });

  it("converts R1C1 formulas against their cell", () => {
    expect(getValue(ws, "B3")).toEqual({ formula: "SUM(B2,B2)", result: 2469 });
    expect(getValue(ws, "C3")).toEqual({ formula: "Other!A3*2", result: 84 });
    expect(getValue(ws, "D3")).toEqual({ formula: "ROUND($B$2,0)+SUM($B:$B)", result: 1 });
  });

  it("reads rich text, links, comments and merges", () => {
    expect(getValue(ws, "A4")).toEqual({
      richText: [{ text: "bold", font: { bold: true } }, { text: " plain" }]
    });
    expect(getHyperlink(ws, "A5")).toBe("https://example.com/");
    expect(getNote(ws, "A1")).toBe("Me:a note");
    expect(getValue(ws, "D6")).toBe("after merge");
    expect(getMergedRegions(ws).map(range => rangeToString(range))).toEqual(["A6:C7"]);
  });

  it("resolves styles with their parents and the Default style", () => {
    const head = getStyle(ws, "A1");
    expect(head.font).toMatchObject({ bold: true, color: { argb: "FFFF0000" }, name: "Calibri" });
    expect(head.fill).toEqual({ type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } });
    expect(getStyle(ws, "A2").numFmt).toBe("@");
    expect(getStyle(ws, "B2").numFmt).toBe("#,##0.00");
    expect(getStyle(ws, "B2").border?.top?.style).toBe("thin");
    expect(getStyle(ws, "B2").border?.bottom).toEqual({
      style: "double",
      color: { argb: "FF0000FF" }
    });
    // `Short Date`: built-in format 14, kept by its id, which has no code.
    expect(getStyle(ws, "C2").numFmt).toBeUndefined();
    expect(getStyle(ws, "C2").numFmtId).toBe(14);
    const pct = getStyle(ws, "A8");
    expect(pct.numFmt).toBe("0.00%");
    expect(pct.alignment).toMatchObject({ horizontal: "center", vertical: "top", wrapText: true });
    expect(pct.fill).toEqual({
      type: "pattern",
      pattern: "lightGray",
      fgColor: { argb: "FF808080" },
      bgColor: { argb: "FFC0C0C0" }
    });
  });

  it("reads columns and rows", () => {
    expect(getWidth(ws, 1)).toBeCloseTo(140 / 7, 1);
    expect(getWidth(ws, 3)).toBeCloseTo(80 / 7, 1);
    expect(getWidth(ws, 4)).toBeCloseTo(80 / 7, 1);
    expect(isColumnHidden(ws, 6)).toBe(true);
    expect(getHeight(ws, 2)).toBe(30);
    expect(isRowHidden(ws, 9)).toBe(true);
  });

  it("reads names at both scopes and validation", () => {
    const names = getNamesModel(workbook._definedNames);
    expect(names).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ name: "Amounts", ranges: ["Data!$B$2:$B$3"] }),
        expect.objectContaining({ name: "Rate", hidden: true }),
        expect.objectContaining({ name: "Local", localSheetId: 1 })
      ])
    );
    expect(findValidation(ws, "D11")).toMatchObject({
      type: "list",
      formulae: ['"a,b,c"'],
      prompt: "choose",
      error: "pick one"
    });
    expect(findValidation(ws, "E10")).toMatchObject({
      type: "whole",
      operator: "between",
      formulae: [1, 10]
    });
  });

  it("reports what it dropped", () => {
    expect(diagnostics.lost).toEqual(["Data: conditional formatting"]);
    expect(diagnostics.unknownElements.get("ConditionalFormatting")).toBe(1);
  });

  it("refuses a lossy read under unsupported: error, leaving the target alone", async () => {
    const target = createWorkbook();
    await expect(
      readXlsInto(target, bytes, undefined, { unsupported: "error" })
    ).rejects.toBeInstanceOf(ExcelUnsupportedFeatureError);
    expect(target._worksheets.filter(Boolean)).toHaveLength(0);
    await readXlsInto(target, bytes, "x.xls");
    expect(target.sourceFilePath).toBe("x.xls");
  });
});
