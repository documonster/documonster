import { readFileSync } from "node:fs";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Readable } from "node:stream";
import { fileURLToPath } from "node:url";

import {
  Cell,
  ExcelDecryptionError,
  ExcelEncryptedError,
  ExcelPackageError,
  ExcelUnsupportedFeatureError,
  Row,
  Stream,
  Workbook
} from "@excel/index";
import { isXlsWorkbook } from "@excel/xls/detect";
import { afterAll, beforeAll, describe, expect, it } from "vitest";

const data = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`./data/${name}`, import.meta.url))));

function sample(): Workbook.Handle {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "Form");
  Cell.setValue(ws, "A1", "Name");
  Cell.setValue(ws, "B1", 42.5);
  Cell.setValue(ws, "C1", { formula: "B1*2", result: 85 });
  Row.setHidden(ws, 3, true);
  return wb;
}

describe("the public IO surface reads and writes .xls", () => {
  let dir: string;
  beforeAll(async () => {
    dir = await mkdtemp(join(tmpdir(), "documonster-xls-io-"));
  });
  afterAll(async () => {
    await rm(dir, { recursive: true, force: true });
  });

  it("detects a BIFF8 workbook in Workbook.read", async () => {
    const wb = await Workbook.read(data("features-libreoffice.xls"));
    expect(Workbook.listWorksheets(wb).length).toBeGreaterThan(0);
  });

  it("detects an HTML table and SpreadsheetML in Workbook.read", async () => {
    const html = await Workbook.read(data("text/thead-first.xls"));
    expect(Workbook.listWorksheets(html)).toHaveLength(1);
    const xml = await Workbook.read(data("text/spreadsheetml-2003.xml"));
    expect(Workbook.listWorksheets(xml).length).toBeGreaterThan(0);
  });

  it('writes BIFF8 with format: "xls" and reads it back', async () => {
    const bytes = await Workbook.toBuffer(sample(), { format: "xls" });
    expect(isXlsWorkbook(bytes)).toBe(true);
    const back = await Workbook.read(bytes);
    const ws = Workbook.getWorksheet(back, "Form")!;
    expect(Cell.getValue(ws, "A1")).toBe("Name");
    expect(Cell.getValue(ws, "B1")).toBe(42.5);
    expect(Cell.getFormula(ws, "C1")).toBe("B1*2");
    expect(Row.isHidden(ws, 3)).toBe(true);
  });

  it("takes the format from a .xls path in writeFile and readFile", async () => {
    const path = join(dir, "form.xls");
    await Workbook.writeFile(sample(), path);
    expect(isXlsWorkbook(await readFile(path))).toBe(true);
    const back = await Workbook.readFile(path);
    expect(Cell.getValue(Workbook.getWorksheet(back, "Form")!, "B1")).toBe(42.5);
    expect(back.sourceFilePath).toBe(path);
  });

  it("reads a renamed XLSX at a .xls path by its content", async () => {
    const path = join(dir, "renamed.xls");
    await writeFile(path, await Workbook.toBuffer(sample()));
    const back = await Workbook.readFile(path);
    expect(Cell.getValue(Workbook.getWorksheet(back, "Form")!, "A1")).toBe("Name");
  });

  it("detects a .xls in readStream without a format, and still streams an XLSX", async () => {
    const xls = await Workbook.toBuffer(sample(), { format: "xls" });
    const fromXls = await Workbook.readStream(
      Readable.from([xls.subarray(0, 100), xls.subarray(100)])
    );
    expect(Cell.getValue(Workbook.getWorksheet(fromXls, "Form")!, "B1")).toBe(42.5);
    const html = data("text/bare-table.xls");
    const fromHtml = await Workbook.readStream(new Blob([html.slice()]).stream());
    expect(Workbook.listWorksheets(fromHtml)).toHaveLength(1);
    const xlsx = await Workbook.toBuffer(sample());
    const fromXlsx = await Workbook.readStream(Readable.from([xlsx]));
    expect(Cell.getValue(Workbook.getWorksheet(fromXlsx, "Form")!, "A1")).toBe("Name");
  });

  it("reports a BIFF8 read in readWithDiagnostics", async () => {
    const report = await Workbook.readWithDiagnostics(data("features-libreoffice.xls"));
    expect(Workbook.listWorksheets(report.workbook).length).toBeGreaterThan(0);
    expect(Array.isArray(report.lost)).toBe(true);
    expect(report.unknownRecords).toBeInstanceOf(Map);
    expect(report.unknownElements.size).toBe(0);
    expect(report.encoding).toBeUndefined();
  });

  it("reports a text .xls read's encoding and passed-over elements in readWithDiagnostics", async () => {
    const report = await Workbook.readWithDiagnostics(data("text/spreadsheetml-2003.xml"));
    expect(report.encoding).toBe("utf-8");
    expect(report.lost).toEqual(["Data: conditional formatting"]);
    expect(report.unknownElements.get("ConditionalFormatting")).toBe(1);
    const gbk = await Workbook.readWithDiagnostics(data("text/gbk.xls"));
    expect(gbk.encoding).toBe("gbk");
    expect(gbk.workbook.sourceFilePath).toBeUndefined();
  });

  it("refuses a format that contradicts the bytes", async () => {
    await expect(
      Workbook.read(data("features-libreoffice.xls"), { format: "xlsx" })
    ).rejects.toThrow(ExcelPackageError);
    await expect(
      Workbook.read(await Workbook.toBuffer(sample()), { format: "xls" })
    ).rejects.toThrow(ExcelPackageError);
  });

  it("writes a .xls with a password to open, and reads it back only with the password", async () => {
    const bytes = await Workbook.toBuffer(sample(), { format: "xls", password: "secret" });
    expect(isXlsWorkbook(bytes)).toBe(true);
    await expect(Workbook.read(bytes)).rejects.toThrow(ExcelEncryptedError);
    await expect(Workbook.read(bytes, { password: "wrong" })).rejects.toThrow(ExcelDecryptionError);
    const back = await Workbook.read(bytes, { password: "secret" });
    expect(Cell.getValue(Workbook.getWorksheet(back, "Form")!, "A1")).toBe("Name");
  });

  it("reports what BIFF8 cannot carry, and writes without it on request", async () => {
    const wb = sample();
    const ws = Workbook.getWorksheet(wb, "Form")!;
    // Past row 65,536, the edge of an .xls sheet.
    Cell.setValue(ws, "A70000", 1);
    await expect(Workbook.toBuffer(wb, { format: "xls" })).rejects.toThrow(
      ExcelUnsupportedFeatureError
    );
    const bytes = await Workbook.toBuffer(wb, { format: "xls", unsupported: "ignore" });
    expect(isXlsWorkbook(bytes)).toBe(true);
  });

  it("refuses a .xls in the row-streaming reader with a message that names the way to read it", async () => {
    const xls = await Workbook.toBuffer(sample(), { format: "xls" });
    const reader = new Stream.WorkbookReader(Readable.from([xls]));
    await expect(
      (async () => {
        for await (const _ of reader) {
          // drain
        }
      })()
    ).rejects.toThrow(/legacy \.xls workbook/);
  });
});
