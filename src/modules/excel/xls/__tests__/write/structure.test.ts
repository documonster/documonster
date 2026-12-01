/**
 * The records the `.xls` writer lays down, checked against [MS-XLS] directly: offsets that must point at records,
 * the encodings a value chooses, and the report of what was not written.
 */
import { readCfb } from "@archive/cfb/cfb";
import { Cell, Workbook, Worksheet } from "@excel";
import { buildFeatureWorkbook } from "@excel/xls/__tests__/write/feature-workbook";
import {
  substream,
  u16,
  u32,
  workbookRecords,
  workbookStream,
  type WrittenRecord
} from "@excel/xls/__tests__/write/records";
import { BiffId } from "@excel/xls/biff/record-ids";
import { writeXlsPackage } from "@excel/xls/write/package";
import { describe, expect, it } from "vitest";

async function write(workbook: Workbook.Handle): Promise<{
  readonly bytes: Uint8Array;
  readonly records: WrittenRecord[];
  readonly unsupported: readonly string[];
}> {
  const written = await writeXlsPackage(Workbook.getModel(workbook));
  return { ...written, records: workbookRecords(written.bytes) };
}

function cellAt(
  records: readonly WrittenRecord[],
  row: number,
  column: number
): WrittenRecord | undefined {
  return records.find(
    record =>
      [
        BiffId.Number,
        BiffId.RK,
        BiffId.LabelSst,
        BiffId.BoolErr,
        BiffId.Blank,
        BiffId.Formula
      ].includes(record.id as never) &&
      u16(record.data, 0) === row &&
      u16(record.data, 2) === column
  );
}

describe("xls writer: structure", () => {
  it("points every BoundSheet8 at its sheet's BOF and records the hidden states", async () => {
    const { bytes, records, unsupported } = await write(buildFeatureWorkbook());
    expect(unsupported).toEqual([]);
    const sheets = records.filter(record => record.id === BiffId.BoundSheet8);
    expect(sheets.map(record => record.data[4])).toEqual([0, 1, 2]);
    const stream = workbookStream(bytes);
    for (const sheet of sheets) {
      const at = u32(sheet.data, 0);
      expect(u16(stream, at)).toBe(BiffId.Bof);
      expect(u16(stream, at + 6)).toBe(0x0010);
    }
    const names = readCfb(bytes).map(entry => entry.name);
    expect(names).toContain("\u0005SummaryInformation");
    expect(names).toContain("\u0005DocumentSummaryInformation");
  });

  it("points Index at each DbCell and DbCell back at its first Row", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "Rows");
    for (let row = 1; row <= 70; row++) {
      Cell.setValue(sheet, `A${row}`, row);
    }
    const { records } = await write(workbook);
    const sheetRecords = substream(records, 1);
    const index = sheetRecords.find(record => record.id === BiffId.Index)!;
    expect(u32(index.data, 4)).toBe(0);
    expect(u32(index.data, 8)).toBe(70);
    const stream = new Map(records.map(record => [record.offset, record]));
    expect(stream.get(u32(index.data, 12))?.id).toBe(BiffId.DefColWidth);
    const dbCells = (index.data.length - 16) / 4;
    // 70 rows in blocks of 32: three blocks.
    expect(dbCells).toBe(3);
    for (let block = 0; block < dbCells; block++) {
      const dbCell = stream.get(u32(index.data, 16 + block * 4));
      expect(dbCell?.id).toBe(BiffId.DbCell);
      const firstRow = stream.get(dbCell!.offset - u32(dbCell!.data, 0));
      expect(firstRow?.id).toBe(BiffId.Row);
      expect(u16(firstRow!.data, 0)).toBe(block * 32);
    }
  });

  it("chooses RK when it holds the number exactly, Number otherwise", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "Numbers");
    Cell.setValue(sheet, "A1", 42);
    Cell.setValue(sheet, "A2", 0.1);
    Cell.setValue(sheet, "A3", 1 / 3);
    Cell.setValue(sheet, "A4", -7);
    Cell.setValue(sheet, "A5", "text");
    Cell.setValue(sheet, "A6", false);
    Cell.setValue(sheet, "A7", { error: "#DIV/0!" });
    const { records } = await write(workbook);
    const cells = substream(records, 1);
    expect(cellAt(cells, 0, 0)?.id).toBe(BiffId.RK);
    expect(cellAt(cells, 1, 0)?.id).toBe(BiffId.RK);
    expect(cellAt(cells, 2, 0)?.id).toBe(BiffId.Number);
    expect(new DataView(cellAt(cells, 2, 0)!.data.slice(6).buffer).getFloat64(0, true)).toBe(1 / 3);
    expect(cellAt(cells, 3, 0)?.id).toBe(BiffId.RK);
    expect(cellAt(cells, 4, 0)?.id).toBe(BiffId.LabelSst);
    expect([...cellAt(cells, 5, 0)!.data.subarray(6)]).toEqual([0, 0]);
    expect([...cellAt(cells, 6, 0)!.data.subarray(6)]).toEqual([0x07, 1]);
  });

  it("follows a text-valued formula with its String record", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "F");
    Cell.setValue(sheet, "A1", { formula: '"a"&"b"', result: "ab" });
    const { records } = await write(workbook);
    const cells = substream(records, 1);
    const formula = cells.findIndex(record => record.id === BiffId.Formula);
    expect(cells[formula]!.data[6]).toBe(0x00);
    expect([cells[formula]!.data[12], cells[formula]!.data[13]]).toEqual([0xff, 0xff]);
    expect(cells[formula + 1]!.id).toBe(BiffId.String);
    expect([...cells[formula + 1]!.data]).toEqual([2, 0, 0, 0x61, 0x62]);
  });

  it("writes an array formula's expression once, with every cell of its range pointing at it", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "A");
    Cell.setValue(sheet, "A1", 1);
    Cell.setValue(sheet, "A2", 2);
    Worksheet.fillFormula(sheet, "B1:B2", "A1:A2*10", { results: [10, 20], shareType: "array" });
    const { records, unsupported } = await write(workbook);
    expect(unsupported).toEqual([]);
    const cells = substream(records, 1);
    const array = cells.find(record => record.id === BiffId.Array)!;
    expect([u16(array.data, 0), u16(array.data, 2), array.data[4], array.data[5]]).toEqual([
      0, 1, 1, 1
    ]);
    for (const row of [0, 1]) {
      const formula = cellAt(cells, row, 1)!;
      expect(formula.id).toBe(BiffId.Formula);
      // cce 5: PtgExp naming B1.
      expect([...formula.data.subarray(20)]).toEqual([5, 0, 0x01, 0, 0, 1, 0]);
    }
  });

  it("writes a filled shared formula as one formula per cell", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Cell.setValue(sheet, "A1", 1);
    Cell.setValue(sheet, "A2", 2);
    Worksheet.fillFormula(sheet, "B1:B2", "A1*2", { results: [2, 4] });
    const { records, unsupported } = await write(workbook);
    expect(unsupported).toEqual([]);
    const cells = substream(records, 1);
    // B2's own tokens name A2.
    const b2 = cellAt(cells, 1, 1)!;
    expect([...b2.data.subarray(22, 27)]).toEqual([0x44, 1, 0, 0, 0xc0]);
  });

  it("freezes panes through Window2 and Pane", async () => {
    const { records } = await write(buildFeatureWorkbook());
    const form = substream(records, 1);
    const window2 = form.find(record => record.id === BiffId.Window2)!;
    expect(u16(window2.data, 0) & 0x0108).toBe(0x0108);
    // The active, selected sheet.
    expect(u16(window2.data, 0) & 0x0600).toBe(0x0600);
    const pane = form.find(record => record.id === BiffId.Pane)!;
    expect([
      u16(pane.data, 0),
      u16(pane.data, 2),
      u16(pane.data, 4),
      u16(pane.data, 6),
      pane.data[8]
    ]).toEqual([1, 1, 1, 1, 0]);
    const hidden = substream(records, 2).find(record => record.id === BiffId.Window2)!;
    expect(u16(hidden.data, 0) & 0x0600).toBe(0);
  });

  it("writes print areas and titles as built-in names scoped to their sheet", async () => {
    const { records } = await write(buildFeatureWorkbook());
    const names = records.filter(record => record.id === BiffId.Lbl);
    const builtIn = names.filter(record => (u16(record.data, 0) & 0x0020) !== 0);
    expect(builtIn.map(record => [record.data[15], u16(record.data, 8)])).toEqual([
      [0x06, 1],
      [0x07, 1]
    ]);
  });

  it("splits merges into records of at most 1,026 ranges", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "M");
    for (let row = 1; row <= 1100; row++) {
      Worksheet.merge(sheet, `A${row}:B${row}`);
    }
    const { records } = await write(workbook);
    const merges = substream(records, 1).filter(record => record.id === BiffId.MergeCells);
    expect(merges.map(record => u16(record.data, 0))).toEqual([1026, 74]);
  });

  it("carries a string table larger than one record through Continue records", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "Strings");
    for (let row = 1; row <= 2000; row++) {
      Cell.setValue(sheet, `A${row}`, `value number ${row} ${"ü".repeat(row % 7)}`);
    }
    const { records } = await write(workbook);
    const sst = records.findIndex(record => record.id === BiffId.SST);
    expect(records[sst + 1]!.id).toBe(BiffId.Continue);
    expect(u32(records[sst]!.data, 4)).toBe(2000);
    expect(records.some(record => record.id === BiffId.ExtSST)).toBe(true);
  });
});

describe("xls writer: what it reports", () => {
  it("reports content beyond the edge of an .xls sheet instead of dropping it silently", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "Wide");
    Cell.setValue(sheet, "A70000", 1);
    Cell.setValue(sheet, "IW1", 2);
    Cell.setValue(sheet, "A1", { formula: "A70000+1", result: 2 });
    const { unsupported, records } = await write(workbook);
    expect(unsupported).toContain(
      "Wide: 2 cell(s) beyond row 65,536 or column IV, the edge of an .xls sheet"
    );
    expect(unsupported.some(entry => entry.startsWith("Wide!A1: formula ("))).toBe(true);
    // The formula's cached value is written in its place.
    expect(cellAt(substream(records, 1), 0, 0)?.id).toBe(BiffId.RK);
  });

  it("reports the sheet features BIFF8 is not given", async () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "Features");
    Cell.setValue(sheet, "A1", { text: "site", hyperlink: "https://example.com" });
    const model = Workbook.getModel(workbook);
    const worksheet = model.worksheets[0] as unknown as Record<string, unknown>;
    worksheet.tables = [{ name: "T" }];
    worksheet.conditionalFormattings = [{ ref: "A1", rules: [] }];
    const { unsupported } = await writeXlsPackage(model);
    expect(unsupported).toEqual(expect.arrayContaining(["Features: table"]));
  });
});
