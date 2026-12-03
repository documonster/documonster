import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import type { WorkbookData } from "@excel/core/workbook-core";
import { readXlsInto } from "@excel/core/workbook-format";
import { createWorkbook } from "@excel/core/workbook.browser";
import { ExcelLimitExceededError } from "@excel/errors";
import { getHyperlink, getStyle, getValue } from "@excel/surface/cell";
import { getWidth } from "@excel/surface/column";
import { toString as rangeToString } from "@excel/surface/range";
import { getHeight } from "@excel/surface/row";
import { getMergedRegions, getName } from "@excel/surface/worksheet";
import { loaded } from "@excel/xls/__tests__/text/parsed-workbook";
import { sniffTextWorkbook } from "@excel/xls/text/detect";
import { parseHtmlWorkbook } from "@excel/xls/text/html/read";
import { describe, expect, it } from "vitest";

const DATA = join(dirname(fileURLToPath(import.meta.url)), "../data/text");

function fixture(name: string): Uint8Array {
  return new Uint8Array(readFileSync(join(DATA, name)));
}

function sheet(name: string) {
  const { workbook, diagnostics } = loaded(parseHtmlWorkbook(fixture(name)));
  return { ws: workbook._worksheets.find(Boolean)!, workbook, diagnostics };
}

function merges(ws: Parameters<typeof getMergedRegions>[0]): string[] {
  return getMergedRegions(ws)
    .map(range => rangeToString(range))
    .sort();
}

describe("HTML workbook fixtures", () => {
  it("are all sniffed as HTML", () => {
    for (const name of [
      "excel-export.xls",
      "bare-table.xls",
      "thead-first.xls",
      "tr-only.xls",
      "spans.html",
      "nested.html",
      "windows-1252.xls",
      "undeclared-latin1.xls",
      "bom-utf8.xls",
      "gbk.xls",
      "utf16le.xls"
    ]) {
      expect(sniffTextWorkbook(fixture(name)), name).toBe("html");
    }
  });

  it("reads Excel's own Web Page export by its x: attributes and mso-number-format", () => {
    const { ws, workbook } = sheet("excel-export.xls");
    expect(workbook.title).toBe("Statement");
    expect(getValue(ws, "A1")).toBe("Account");
    expect(getStyle(ws, "A1").font?.bold).toBe(true);
    expect(getStyle(ws, "A1").fill).toMatchObject({ fgColor: { argb: "FFFFFF00" } });
    expect(getStyle(ws, "A1").alignment?.horizontal).toBe("center");
    expect(getValue(ws, "A2")).toBe("0012345678");
    expect(getStyle(ws, "A2").numFmt).toBe("@");
    expect(getValue(ws, "B2")).toEqual(new Date(Date.UTC(2024, 0, 15)));
    // `Short Date`: built-in format 14, kept by its id, which has no code.
    expect(getStyle(ws, "B2").numFmt).toBeUndefined();
    expect(getStyle(ws, "B2").numFmtId).toBe(14);
    expect(getValue(ws, "C2")).toBe(-1234.5);
    expect(getStyle(ws, "C2").numFmt).toBe("#,##0.00");
    expect(getStyle(ws, "C2").font?.color?.argb).toBe("FFFF0000");
    // `x:str="'007"`: the `'` is Excel's quote prefix — Excel 16 for Mac opens this cell as `007`.
    expect(getValue(ws, "A3")).toBe("007");
    expect(getValue(ws, "B3")).toBe(true);
    expect(getValue(ws, "C3")).toEqual({ formula: "1+2", result: 3 });
    expect(getValue(ws, "A4")).toBe("Line one\nLine two");
    expect(getStyle(ws, "A4").alignment?.wrapText).toBe(true);
    expect(getHyperlink(ws, "B4")).toBe("https://example.com/x");
    expect(getValue(ws, "C4")).toEqual({ error: "#N/A" });
    expect(getHeight(ws, 1)).toBe(15);
    expect(getWidth(ws, 1)).toBeCloseTo(120 / 7, 1);
    expect(getWidth(ws, 3)).toBeCloseTo(80 / 7, 1);
  });

  it("types an unmarked table as Excel reads it", () => {
    const { ws } = sheet("bare-table.xls");
    expect(getValue(ws, "A1")).toBe("Name");
    expect(getStyle(ws, "A1").font?.bold).toBe(true);
    expect(getStyle(ws, "A1").border?.top?.style).toBe("thin");
    expect(getValue(ws, "B2")).toBe(12);
    expect(getValue(ws, "C2")).toBe(0.125);
    // Excel 16 formats any percentage with decimals as 0.00%.
    expect(getStyle(ws, "C2").numFmt).toBe("0.00%");
    expect(getValue(ws, "A3")).toBe("Pears & plums");
    expect(getValue(ws, "B3")).toBe(1000);
    expect(getValue(ws, "C3")).toBe(false);
    expect(getValue(ws, "A4")).toBeNull();
    expect(getValue(ws, "B4")).toBe(1234);
    expect(getStyle(ws, "B4").numFmt).toBe("#,##0");
    // Day and month cannot be told apart, and nothing else in the column or the page says which comes first.
    expect(getValue(ws, "C4")).toBe("01/02/2024");
    expect(sheet("bare-table.xls").diagnostics.lost).toContain(
      "Sheet1!C4: dates with ambiguous day/month order kept as text"
    );
  });

  it("reads a fragment that starts at <thead> or <tr>", () => {
    const thead = sheet("thead-first.xls").ws;
    expect(getValue(thead, "A1")).toBe("Date");
    expect(getValue(thead, "B3")).toBe("Rent");
    expect(getValue(thead, "C3")).toBe(1200);
    expect(getValue(thead, "A2")).toEqual(new Date(Date.UTC(2024, 0, 2)));
    const tr = sheet("tr-only.xls").ws;
    expect(getValue(tr, "A1")).toBe("A");
    expect(getValue(tr, "B2")).toBe(2);
  });

  it("lays out spans, captions, text between tables", () => {
    const { ws } = sheet("spans.html");
    expect(getValue(ws, "A1")).toBe("Report");
    expect(getValue(ws, "A2")).toBe("R");
    expect(getValue(ws, "B2")).toBe("Wide");
    expect(getValue(ws, "B3")).toBe("x");
    expect(getValue(ws, "C3")).toBe("y");
    expect(getValue(ws, "C4")).toBe("c");
    expect(getValue(ws, "A5")).toBe("Between");
    expect(getValue(ws, "A6")).toBe("second");
    expect(merges(ws)).toEqual(["A1:C1", "A2:A3", "B2:C2"]);
  });

  it("expands a nested table into the grid", () => {
    const { ws } = sheet("nested.html");
    expect(getValue(ws, "A1")).toBe("Outer");
    expect(getValue(ws, "B1")).toBe("Inner:");
    expect(getValue(ws, "B2")).toBe(1);
    expect(getValue(ws, "C2")).toBe(2);
    expect(getValue(ws, "B3")).toBe(3);
    expect(getValue(ws, "C3")).toBe(4);
    expect(getValue(ws, "A4")).toBe("after");
    expect(getValue(ws, "B4")).toBe("z");
    expect(merges(ws)).toEqual(["A1:A3", "B4:C4"]);
  });

  it("decodes declared, undeclared, BOM-marked and UTF-16 text", () => {
    const cp1252 = sheet("windows-1252.xls");
    expect(cp1252.diagnostics.encoding).toBe("windows-1252");
    expect(getValue(cp1252.ws, "A1")).toBe("Café € 5");
    const fallback = sheet("undeclared-latin1.xls");
    expect(fallback.diagnostics.encoding).toBe("windows-1252");
    expect(getValue(fallback.ws, "A1")).toBe("Café undeclared");
    const bom = sheet("bom-utf8.xls");
    expect(getValue(bom.ws, "A1")).toBe("中文");
    expect(getValue(bom.ws, "B1")).toBe(42);
    const gbk = sheet("gbk.xls");
    expect(gbk.diagnostics.encoding).toBe("gbk");
    expect(getValue(gbk.ws, "A1")).toBe("交易日期");
    expect(getValue(gbk.ws, "B2")).toBe(100);
    expect(getValue(sheet("utf16le.xls").ws, "A1")).toBe("wide");
  });

  it("replaces the caller's workbook and records its origin", async () => {
    const target: WorkbookData = createWorkbook();
    await readXlsInto(target, fixture("bare-table.xls"), "bank.xls");
    expect(target.sourceFilePath).toBe("bank.xls");
    const ws = target._worksheets.find(Boolean)!;
    expect(getName(ws)).toBe("Sheet1");
    expect(getValue(ws, "B2")).toBe(12);
  });

  it("refuses a page past maxRows before touching the workbook", async () => {
    const target = createWorkbook();
    await readXlsInto(target, fixture("excel-export.xls"), "before.xls");
    target._readLost = ["earlier loss"];
    const before = {
      title: target.title,
      source: target.sourceFilePath,
      lost: [...target._readLost],
      sheets: target._worksheets.filter(Boolean).map(ws => getName(ws)),
      a1: getValue(target._worksheets.find(Boolean)!, "A1")
    };
    await expect(
      readXlsInto(target, fixture("bare-table.xls"), "after.xls", { maxRows: 2 })
    ).rejects.toBeInstanceOf(ExcelLimitExceededError);
    expect({
      title: target.title,
      source: target.sourceFilePath,
      lost: target._readLost,
      sheets: target._worksheets.filter(Boolean).map(ws => getName(ws)),
      a1: getValue(target._worksheets.find(Boolean)!, "A1")
    }).toEqual(before);
    expect(before.title).toBe("Statement");
  });
});
