/**
 * A font's charset survives a BIFF round trip unchanged: none is added and none is dropped. The record always carries
 * the byte, so 0 is how "no charset" is written — and a typeface that implies one (宋体, 134) is written with it.
 */
import { Cell, Workbook } from "@excel";
import { describe, expect, it } from "vitest";

describe("BIFF font charset round trip", () => {
  for (const format of ["xls", "xlsb"] as const) {
    it(`adds and drops no charset in ${format}`, async () => {
      const wb = Workbook.create();
      // A default font stating DEFAULT_CHARSET (1), as an Excel-written `.xls` has.
      Workbook.setDefaultFont(wb, { name: "Calibri", size: 11, family: 2, charset: 1 });
      const ws = Workbook.addWorksheet(wb, "S");
      Cell.setValue(ws, "A1", "a");
      Cell.setFont(ws, "A1", { name: "Arial Unicode MS", size: 11 });
      Cell.setValue(ws, "A2", "b");
      Cell.setFont(ws, "A2", { name: "宋体", size: 11, charset: 0 });
      Cell.setValue(ws, "A3", "c");
      Cell.setFont(ws, "A3", { name: "宋体", size: 11 });
      const read = Workbook.getWorksheet(
        await Workbook.read(await Workbook.toBuffer(wb, { format })),
        "S"
      )!;
      // Not the default's charset: it describes Calibri, not this typeface.
      expect(Cell.getFont(read, "A1")?.charset).toBeUndefined();
      // An explicit 0 where the typeface implies 134 is a statement, and is kept.
      expect(Cell.getFont(read, "A2")?.charset).toBe(0);
      // The XLSX writer states 134 for 宋体, and so do both BIFF writers.
      expect(Cell.getFont(read, "A3")?.charset).toBe(134);
    });
  }
});
