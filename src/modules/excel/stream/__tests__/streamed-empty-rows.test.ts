import { Cell, Row, Stream, Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

/**
 * A streamed row with no values is still written when something else is in it, as the buffered writer and the streamed
 * XLSB writer write it: the XLSX branch used to ask for a value or a height, and dropped a note, a style or a hidden
 * row on a row that had none.
 */
describe("a streamed row without values", () => {
  for (const format of ["xlsx", "xlsb"] as const) {
    it(`keeps its notes, styles and settings (${format})`, async () => {
      const writer = new Stream.WorkbookWriter({ useStyles: true, format });
      const ws = Workbook.addWorksheet(writer, "S");
      ws.addRow([]);
      Cell.setNote(ws, "B1", { texts: [{ text: "note" }] });
      ws.addRow([]);
      Cell.setFill(ws, "A2", { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } });
      ws.addRow([]);
      Row.setHidden(ws, 3, true);
      ws.addRow([]);
      const read = Workbook.getWorksheet(await Workbook.read(await writer.toBuffer()), "S")!;
      expect(Cell.getNote(read, "B1")).toBe("note");
      expect(Cell.getFill(read, "A2")).toMatchObject({ fgColor: { argb: "FFFF0000" } });
      expect(Row.isHidden(read, 3)).toBe(true);
    });
  }
});
