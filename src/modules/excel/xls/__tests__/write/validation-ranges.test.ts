import { extractAll } from "@archive/unzip/extract";
/**
 * A validation added cell by cell is written as the ranges it covers, in every container, and a rule whose ranges do
 * not fit one record is split over several (issue #298). The XLSB and XLS writers wrote one record holding every cell
 * as its own range: a thousand cells overflowed an `.xls` record and the rule was dropped, and eight thousand made a
 * `BrtDVal` the XLSB reader refused.
 */
import { DataValidation, Workbook } from "@excel";
import { workbookRecords } from "@excel/xls/__tests__/write/records";
import { iterateBiffRecords } from "@excel/xlsb/binary";
import { encodeValidation, readValidation } from "@excel/xlsb/data-validation";
import { requireRecordSpec } from "@excel/xlsb/spec/records";
import { describe, expect, it } from "vitest";

const RULE = {
  type: "list" as const,
  allowBlank: true,
  showErrorMessage: true,
  formulae: ['"Flat,RPM"']
};

/** `DV` (MS-XLS 2.4.122). */
const DV = 0x01be;

function workbookWithCells(rows: readonly number[], rule: object = RULE) {
  const workbook = Workbook.create();
  const sheet = Workbook.addWorksheet(workbook, "Rates");
  for (const row of rows) {
    DataValidation.add(sheet, `B${row}`, rule as never);
  }
  return workbook;
}

const range = (from: number, count: number, step = 1) =>
  Array.from({ length: count }, (_, index) => from + index * step);

async function readBack(bytes: Uint8Array) {
  return Workbook.getWorksheet(await Workbook.read(bytes), "Rates")!;
}

async function brtDValCount(bytes: Uint8Array): Promise<number> {
  const files = await extractAll(bytes);
  const id = requireRecordSpec("BrtDVal").id;
  return [...iterateBiffRecords(files.get("xl/worksheets/sheet1.bin")!.data, "sheet1")].filter(
    entry => entry.id === id
  ).length;
}

describe("validations added cell by cell", () => {
  it.each([
    ["xls", 1100],
    ["xlsb", 8200]
  ] as const)(
    "are one range in %s, and every cell keeps the rule (%i cells)",
    async (format, cells) => {
      const bytes = await Workbook.toBuffer(workbookWithCells(range(2, cells)), { format });
      const sheet = await readBack(bytes);
      expect(DataValidation.list(sheet)).toEqual([{ ref: `B2:B${cells + 1}`, rule: RULE }]);
    }
  );

  it("split over several .xls records when no range joins them", async () => {
    // Every other row: two thousand ranges, eight bytes each, where one record holds 8,224 bytes.
    const rows = range(2, 2000, 2);
    const bytes = await Workbook.toBuffer(workbookWithCells(rows), { format: "xls" });
    expect(workbookRecords(bytes).filter(entry => entry.id === DV).length).toBeGreaterThan(1);
    const sheet = await readBack(bytes);
    for (const row of [rows[0]!, rows[999]!, rows[1000]!, rows.at(-1)!]) {
      expect(DataValidation.find(sheet, `B${row}`)).toEqual(RULE);
    }
    expect(DataValidation.find(sheet, "B3")).toBeUndefined();
  });

  it("split over several BrtDVal records past 8,191 ranges", async () => {
    const rows = range(2, 9000, 2);
    const bytes = await Workbook.toBuffer(workbookWithCells(rows), { format: "xlsb" });
    expect(await brtDValCount(bytes)).toBe(2);
    const sheet = await readBack(bytes);
    for (const row of [rows[0]!, rows[8190]!, rows[8191]!, rows.at(-1)!]) {
      expect(DataValidation.find(sheet, `B${row}`)).toEqual(RULE);
    }
  });

  it.each(["xls", "xlsb"] as const)(
    "restates a relative formula from each record's own corner (%s)",
    async format => {
      const rows = range(2, format === "xls" ? 2000 : 9000, 2);
      const rule = { type: "custom" as const, formulae: ["B2>C2"] };
      const workbook = Workbook.create();
      const source = Workbook.addWorksheet(workbook, "Rates");
      for (const row of rows) {
        DataValidation.add(source, `B${row}`, { ...rule, formulae: [`B${row}>C${row}`] } as never);
      }
      const sheet = await readBack(await Workbook.toBuffer(workbook, { format }));
      const last = rows.at(-1)!;
      expect(DataValidation.find(sheet, `B${last}`)).toEqual({
        ...rule,
        formulae: [`B${last}>C${last}`]
      });
    }
  );

  it("reads a BrtDVal holding more ranges than the specification allows, as Excel does", () => {
    // What this library wrote until its writer split them, and Excel opens.
    const ranges = range(2, 8200, 2).map(row => `B${row}`);
    const payload = encodeValidation({ ranges, rule: RULE as never }, {}, "test")!;
    expect(readValidation(payload, "sheet1")?.ranges).toHaveLength(8200);
  });
});
