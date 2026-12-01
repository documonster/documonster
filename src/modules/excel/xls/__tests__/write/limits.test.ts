/**
 * BIFF8's size limits: every one the writer can meet is checked before its record is encoded, and what does not
 * fit is reported as a loss — never a `RangeError` from the record encoder — while the file still reads back.
 */
import { Cell, DataValidation, Workbook } from "@excel";
import { ExcelError } from "@excel/errors";
import { substream, u16, workbookRecords } from "@excel/xls/__tests__/write/records";
import { BiffId, MAX_RECORD_DATA } from "@excel/xls/biff/record-ids";
import { encodeContinuedString } from "@excel/xls/biff/writer";
import { encodeBiff8Formula, type Biff8FormulaContext } from "@excel/xls/formula/ptg-encode";
import { writeXlsPackage } from "@excel/xls/write/package";
import { describe, expect, it } from "vitest";

async function roundTrip(workbook: Workbook.Handle): Promise<{
  readonly bytes: Uint8Array;
  readonly unsupported: readonly string[];
  readonly back: Workbook.Handle;
}> {
  const written = await writeXlsPackage(Workbook.getModel(workbook));
  const back = await Workbook.read(written.bytes, { format: "xls" });
  return { ...written, back };
}

function sheetOf(workbook: Workbook.Handle): ReturnType<typeof Workbook.addWorksheet> {
  return Workbook.getWorksheet(workbook, "S")!;
}

function fresh(): { workbook: Workbook.Handle; sheet: ReturnType<typeof Workbook.addWorksheet> } {
  const workbook = Workbook.create();
  return { workbook, sheet: Workbook.addWorksheet(workbook, "S") };
}

describe("xls writer limits: formula string results", () => {
  it("continues a long String record, each Continue with a fresh option byte", async () => {
    const { workbook, sheet } = fresh();
    const text = "x".repeat(20_000);
    const wide = "中".repeat(10_000);
    Cell.setValue(sheet, "A1", { formula: 'REPT("x",20000)', result: text });
    Cell.setValue(sheet, "A2", { formula: 'REPT("中",10000)', result: wide });
    const { bytes, unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toEqual([]);
    const records = substream(workbookRecords(bytes), 1);
    const strings = records.flatMap((record, index) =>
      record.id === BiffId.String ? [index] : []
    );
    expect(strings).toHaveLength(2);
    for (const at of strings) {
      expect(records[at + 1]!.id).toBe(BiffId.Continue);
    }
    expect(records[strings[0]! + 1]!.data[0]).toBe(0);
    expect(records[strings[1]! + 1]!.data[0]).toBe(1);
    expect(Cell.getValue(sheetOf(back), "A1")).toMatchObject({ result: text });
    expect(Cell.getValue(sheetOf(back), "A2")).toMatchObject({ result: wide });
  });

  it("cuts a result past 32,767 characters and says so", async () => {
    const { workbook, sheet } = fresh();
    Cell.setValue(sheet, "A1", { formula: '"a"', result: "y".repeat(40_000) });
    const { unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toEqual(["S!A1: text longer than 32767 characters, cut to fit"]);
    expect(Cell.getValue(sheetOf(back), "A1")).toMatchObject({ result: "y".repeat(32_767) });
  });

  it("splits a string so each record stays within 8,224 bytes", () => {
    const bytes = encodeContinuedString(BiffId.String, "z".repeat(10_000));
    const first = u16(bytes, 2);
    expect(first).toBe(MAX_RECORD_DATA);
    expect(u16(bytes, 4 + first)).toBe(BiffId.Continue);
    expect(u16(bytes, 4 + first + 2)).toBe(10_000 - (MAX_RECORD_DATA - 3) + 1);
  });
});

describe("xls writer limits: formulas", () => {
  it("writes the cached value of a formula over 1,800 bytes and reports it", async () => {
    const { workbook, sheet } = fresh();
    const formula = Array.from({ length: 1500 }, (_, index) => `A${index + 1}`).join("+");
    Cell.setValue(sheet, "B1", { formula, result: 7 });
    const { unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toHaveLength(1);
    expect(unsupported[0]).toMatch(/^S!B1: formula \(a formula of \d+ bytes, more than the 1800/);
    expect(Cell.getValue(sheetOf(back), "B1")).toBe(7);
  });

  it("refuses a call over 30 arguments, as Excel's own .xls save does", async () => {
    const { workbook, sheet } = fresh();
    const args = Array.from({ length: 40 }, (_, index) => String(index + 1)).join(",");
    Cell.setValue(sheet, "A1", { formula: `SUM(${args})`, result: 820 });
    Cell.setValue(sheet, "A2", {
      formula: `SUM(${Array.from({ length: 30 }, () => "1").join(",")})`,
      result: 30
    });
    const { unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toEqual([
      "S!A1: formula (SUM with 40 arguments, more than the 30 Excel 97–2003 allows)"
    ]);
    expect(Cell.getValue(sheetOf(back), "A1")).toBe(820);
    expect(Cell.getFormula(sheetOf(back), "A2")).toMatch(/^SUM\(/);
  });

  it("refuses functions nested past seven levels and keeps seven", async () => {
    const nest = (levels: number): string => `${"ABS(".repeat(levels)}1${")".repeat(levels)}`;
    const { workbook, sheet } = fresh();
    Cell.setValue(sheet, "A1", { formula: nest(9), result: 1 });
    Cell.setValue(sheet, "A2", { formula: nest(8), result: 1 });
    const { unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toEqual([
      "S!A1: formula (functions nested more than 7 levels deep, more than Excel 97–2003 allows)"
    ]);
    expect(Cell.getFormula(sheetOf(back), "A2")).toBe(nest(8));
  });

  it("holds every formula role to the same limit", () => {
    const context: Biff8FormulaContext = {
      ptg: { sheetNames: ["S"], definedNames: [] } as unknown as Biff8FormulaContext["ptg"],
      addins: new Map()
    };
    const long = Array.from({ length: 700 }, () => "1").join("+");
    for (const role of ["name", "conditional", "validation"] as const) {
      expect(() => encodeBiff8Formula(long, context, "x", role)).toThrow(/1800/);
    }
  });
});

describe("xls writer limits: hyperlinks", () => {
  it("drops a target past 2,079 characters and cuts a screen tip to 255", async () => {
    const { workbook, sheet } = fresh();
    Cell.setValue(sheet, "A1", {
      text: "long",
      hyperlink: `https://example.com/${"p".repeat(2100)}`
    });
    Cell.setValue(sheet, "A2", {
      text: "tip",
      hyperlink: "https://example.com/",
      tooltip: "t".repeat(300)
    });
    const { bytes, unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toEqual([
      "S!A1: hyperlink target longer than 2079 characters",
      "S!A2: hyperlink screen tip longer than 255 characters, cut to fit"
    ]);
    const records = substream(workbookRecords(bytes), 1);
    expect(records.filter(record => record.id === BiffId.HLink)).toHaveLength(1);
    expect(Cell.getHyperlink(sheetOf(back), "A2")).toBe("https://example.com/");
    expect(Cell.getHyperlink(sheetOf(back), "A1")).toBeUndefined();
  });
});

describe("xls writer limits: validation texts and headers", () => {
  it("cuts each validation text to what DV holds and reports it", async () => {
    const { workbook, sheet } = fresh();
    DataValidation.add(sheet, "A1", {
      type: "whole",
      operator: "greaterThan",
      formulae: [0],
      showInputMessage: true,
      showErrorMessage: true,
      promptTitle: "p".repeat(40),
      errorTitle: "e".repeat(40),
      prompt: "q".repeat(300),
      error: "r".repeat(300)
    });
    sheet.headerFooter.oddHeader = "h".repeat(300);
    const { unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toEqual([
      "S!A1: data validation promptTitle longer than 32 characters, cut to fit",
      "S!A1: data validation errorTitle longer than 32 characters, cut to fit",
      "S!A1: data validation prompt longer than 255 characters, cut to fit",
      "S!A1: data validation error longer than 225 characters, cut to fit",
      "S: header longer than 255 characters, cut to fit"
    ]);
    expect(DataValidation.find(sheetOf(back), "A1")).toMatchObject({
      promptTitle: "p".repeat(32),
      errorTitle: "e".repeat(32),
      prompt: "q".repeat(255),
      error: "r".repeat(225)
    });
    expect(sheetOf(back).headerFooter.oddHeader).toBe("h".repeat(255));
  });
});

describe("xls writer limits: notes, fonts, properties", () => {
  it("splits more than 1,028 note runs over Continue records", async () => {
    const { workbook, sheet } = fresh();
    const texts = Array.from({ length: 1100 }, (_, index) => ({
      text: `r${index} `,
      font: { bold: index % 2 === 0 }
    }));
    Cell.setNote(sheet, "A1", { texts });
    const { bytes, unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toEqual([]);
    const records = substream(workbookRecords(bytes), 1);
    const txo = records.findIndex(record => record.id === BiffId.TxO);
    const continues = records.slice(txo + 1).filter(record => record.id === BiffId.Continue);
    expect(continues.length).toBeGreaterThanOrEqual(3);
    expect(continues.every(record => record.data.length <= MAX_RECORD_DATA)).toBe(true);
    const note = Cell.getNote(sheetOf(back), "A1") as { texts?: { text: string }[] } | string;
    const text = typeof note === "string" ? note : (note.texts ?? []).map(t => t.text).join("");
    expect(text).toBe(texts.map(piece => piece.text).join(""));
  });

  it("reports fonts past the 512th and gives their cells the default font", async () => {
    const { workbook, sheet } = fresh();
    for (let index = 0; index < 600; index++) {
      Cell.setValue(sheet, `A${index + 1}`, index);
      Cell.setFont(sheet, `A${index + 1}`, { name: "Arial", size: 6 + index / 10 });
    }
    const { unsupported, back } = await roundTrip(workbook);
    expect(unsupported).toHaveLength(1);
    expect(unsupported[0]).toMatch(/^fonts: \d+ distinct fonts, more than the 512/);
    expect(Cell.getValue(sheetOf(back), "A600")).toBe(599);
  });

  it("skips a created date before 1601 instead of throwing", async () => {
    const { workbook } = fresh();
    workbook.created = new Date(Date.UTC(1500, 0, 1));
    const { unsupported } = await roundTrip(workbook);
    expect(unsupported).toEqual([
      "document property created (1500-01-01T00:00:00.000Z), outside the 1601–30828 a property date holds"
    ]);
  });
});

describe("xls writer limits: internal invariants", () => {
  it("refuses an oversized record with the module's error", async () => {
    const { BiffStreamBuilder } = await import("@excel/xls/biff/writer");
    expect(() => new BiffStreamBuilder().append(0x00e5, new Uint8Array(8225))).toThrow(ExcelError);
  });
});
