/**
 * Wall-clock budgets for the text `.xls` readers' hostile-input guards.
 *
 * Node only: `text-readers.test.ts` also runs in Chromium, Firefox and WebKit, where a budget measures the engine and
 * the machine as much as the reader. There each guard is asserted structurally — the error it throws before anything is
 * built — and here the budgets are generous, catching only a guard that degrades to quadratic or exponential work.
 */
import { ExcelLimitExceededError } from "@excel/errors";
import { loaded } from "@excel/xls/__tests__/text/parsed-workbook";
import { parseHtmlWorkbook } from "@excel/xls/text/html/read";
import { parseHtml } from "@excel/xls/text/html/tree";
import { parseSpreadsheetMl } from "@excel/xls/text/spreadsheetml/read";
import { describe, expect, it } from "vitest";

const encode = (text: string): Uint8Array => new TextEncoder().encode(text);

/** Ten times what each case takes on a developer machine. */
const BUDGET_MS = 10_000;

/** Run `fn`, returning how long it took in milliseconds and what it threw. */
function timed(fn: () => void): { ms: number; error: unknown } {
  const start = performance.now();
  let error: unknown;
  try {
    fn();
  } catch (caught) {
    error = caught;
  }
  return { ms: performance.now() - start, error };
}

describe("text .xls readers: time budgets", () => {
  it("refuses a page of huge spans quickly", () => {
    const html = `<table><tr>${"<td colspan=1000 rowspan=0>x".repeat(40)}${"<tr><td>y".repeat(50000)}</table>`;
    const { ms, error } = timed(() => loaded(parseHtmlWorkbook(encode(html))));
    expect(error).toBeInstanceOf(ExcelLimitExceededError);
    expect(ms).toBeLessThan(BUDGET_MS);
  });

  it("refuses merges past the merged-cell budget quickly", () => {
    const html = `<table><tr>${"<td rowspan=0><b>x</b>".repeat(300)}${"<tr><td>y".repeat(20000)}</table>`;
    const { ms, error } = timed(() => loaded(parseHtmlWorkbook(encode(html))));
    expect(error).toBeInstanceOf(ExcelLimitExceededError);
    expect(ms).toBeLessThan(BUDGET_MS);
  });

  it.each(["div", "font", "b", "p", "li", "table"])(
    "reads 100 000 nested <%s> in linear time",
    tag => {
      const html = `${`<${tag}>`.repeat(100000)}<table><tr><td>deep</td></tr></table>`;
      const { ms, error } = timed(() => loaded(parseHtmlWorkbook(encode(html))));
      expect(error).toBeUndefined();
      expect(ms).toBeLessThan(BUDGET_MS);
    }
  );

  it("builds a long flat page in linear time", () => {
    const html = `<table>${"<tr><td><p>x<td><li>y<td><option>z".repeat(40000)}</table>`;
    const { ms, error } = timed(() => parseHtml(html));
    expect(error).toBeUndefined();
    expect(ms).toBeLessThan(BUDGET_MS);
  });

  it("reads a SpreadsheetML merge over the whole sheet quickly, and refuses a formatted one quickly", () => {
    const xml = (styleId: string) =>
      `<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">` +
      `<Styles><Style ss:ID="b"><Font ss:Bold="1"/></Style></Styles>` +
      `<Worksheet ss:Name="S"><Table><Row><Cell${styleId} ss:MergeAcross="16383" ss:MergeDown="1048575"/></Row></Table></Worksheet></Workbook>`;
    const plain = timed(() => loaded(parseSpreadsheetMl(encode(xml("")))));
    expect(plain.error).toBeUndefined();
    expect(plain.ms).toBeLessThan(BUDGET_MS);
    const formatted = timed(() => loaded(parseSpreadsheetMl(encode(xml(' ss:StyleID="b"')))));
    expect(formatted.error).toBeInstanceOf(ExcelLimitExceededError);
    expect(formatted.ms).toBeLessThan(BUDGET_MS);
  });
});
