/**
 * An array or dynamic-array formula whose cached result is an error is still an array formula after an XLSB read: the
 * reader's error branch used to drop the `BrtArrFmla`'s range and the dynamic-array flag, so the master read back as
 * an ordinary formula — which Excel intersects.
 */
import { Cell, Workbook } from "@excel";
import { describe, expect, it } from "vitest";

describe("XLSB array formula with a cached error", () => {
  it("keeps its kind, its range and its dynamic-array flag", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", {
      formula: "SEQUENCE(3)",
      shareType: "array",
      ref: "A1",
      isDynamicArray: true,
      result: { error: "#REF!" }
    });
    Cell.setValue(ws, "B1", {
      formula: "1/0",
      shareType: "array",
      ref: "B1:B2",
      result: { error: "#DIV/0!" }
    });
    const read = Workbook.getWorksheet(
      await Workbook.read(await Workbook.toBuffer(wb, { format: "xlsb" })),
      "S"
    )!;
    expect(Cell.getValue(read, "A1")).toMatchObject({
      shareType: "array",
      ref: "A1",
      isDynamicArray: true,
      result: { error: "#REF!" }
    });
    expect(Cell.getValue(read, "B1")).toMatchObject({
      shareType: "array",
      ref: "B1:B2",
      result: { error: "#DIV/0!" }
    });
  });

  // A member's error was written as `BrtFmlaNum` 0 — the master's error branch had no counterpart for a follower.
  for (const format of ["xlsb", "xls"] as const) {
    it(`keeps a ${format} follower's cached error`, async () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Cell.setValue(ws, "A1", 1);
      Cell.setValue(ws, "A2", 0);
      Cell.setValue(ws, "B1", 2);
      Cell.setValue(ws, "B2", 0);
      Cell.setValue(ws, "C1", {
        formula: "1/A1:B2",
        shareType: "array",
        ref: "C1:D2",
        result: 1
      });
      Cell.setValue(ws, "D1", 0.5);
      Cell.setValue(ws, "C2", { error: "#DIV/0!" });
      Cell.setValue(ws, "D2", { error: "#DIV/0!" });
      const read = Workbook.getWorksheet(
        await Workbook.read(await Workbook.toBuffer(wb, { format })),
        "S"
      )!;
      expect(Cell.getValue(read, "D1")).toBe(0.5);
      expect(Cell.getValue(read, "C2")).toEqual({ error: "#DIV/0!" });
      expect(Cell.getValue(read, "D2")).toEqual({ error: "#DIV/0!" });
    });

    it(`reports a ${format} follower's error that has no BIFF code`, async () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Cell.setValue(ws, "C1", { formula: "A1:B2", shareType: "array", ref: "C1:D2", result: 1 });
      Cell.setValue(ws, "D2", { error: "#SPILL!" });
      await expect(Workbook.toBuffer(wb, { format })).rejects.toThrow(/S!D2: error value #SPILL!/);
    });
  }
});
