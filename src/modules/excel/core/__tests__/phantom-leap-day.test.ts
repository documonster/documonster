/**
 * A date-formatted serial in `[60, 61)` of the 1900 system is Excel's fictitious 1900-02-29. No `Date` holds it, so a
 * reader keeps it as the number: converted, it became 1900-03-01 and was written back as 61 — a plain read and write
 * changed the cell.
 */
import { Cell, Workbook } from "@excel";
import { describe, expect, it } from "vitest";

describe("the fictitious 1900-02-29", () => {
  it.each(["xlsx", "xlsb", "xls"] as const)(
    "reads back as the number it is from %s",
    async format => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      const values = [59.5, 60, 60.75, 61];
      values.forEach((value, index) => {
        Cell.setValue(ws, `A${index + 1}`, value);
        Cell.setNumFmt(ws, `A${index + 1}`, "yyyy-mm-dd hh:mm");
      });
      const once = await Workbook.read(await Workbook.toBuffer(wb, { format }));
      const twice = await Workbook.read(await Workbook.toBuffer(once, { format }));
      for (const book of [once, twice]) {
        const sheet = Workbook.getWorksheet(book, "S")!;
        const read = values.map((_, index) => Cell.getValue(sheet, `A${index + 1}`));
        expect(read[0]).toBeInstanceOf(Date);
        expect(read.slice(1, 3)).toEqual([60, 60.75]);
        expect(read[3]).toEqual(new Date(Date.UTC(1900, 2, 1)));
      }
    }
  );
});
