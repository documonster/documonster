import { Readable } from "node:stream";

import { packZipSync, unpackZipSync } from "@archive/zip-one-shot";
import { Column, Row, Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

/**
 * Rows and columns read by the streaming reader as the full reader reads them. It used to read a `<row>` and a `<col>`
 * itself, keeping a row's height and format and a column's width and format index: a hidden row came back shown, a
 * grouped one ungrouped, a column lost its format, and what an XLSX read keeps of the elements was dropped.
 */
async function sample(): Promise<Uint8Array> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Row.setValues(ws, 1, [1, 2]);
  Row.setValues(ws, 2, [3, 4]);
  Row.setValues(ws, 3, [5, 6]);
  Row.setHidden(ws, 2, true);
  Row.setOutlineLevel(ws, 2, 1);
  Column.setHidden(ws, "B", true);
  Column.setFill(ws, "C", { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } });
  const parts = new Map(
    [...unpackZipSync(await Workbook.toBuffer(wb))].map(([path, entry]) => [
      path,
      new TextDecoder().decode(entry.data)
    ])
  );
  const sheet = parts.get("xl/worksheets/sheet1.xml")!;
  parts.set(
    "xl/worksheets/sheet1.xml",
    sheet.replace(/<row r="3"/, '<row r="3" collapsed="1" thickBot="1"')
  );
  return packZipSync(parts);
}

describe("a streamed read of rows and columns", () => {
  it("reads them as the full reader does, and writes back what it kept", async () => {
    const bytes = await sample();
    const full = Workbook.getWorksheet(await Workbook.read(bytes), "S")!;
    const streamedBook = await Workbook.readStream(Readable.from([bytes]));
    const streamed = Workbook.getWorksheet(streamedBook, "S")!;
    for (const ws of [full, streamed]) {
      expect(Row.isHidden(ws, 2)).toBe(true);
      expect(Row.getOutlineLevel(ws, 2)).toBe(1);
      expect(Row.isCollapsed(ws, 3)).toBe(true);
      expect(Column.isHidden(ws, "B")).toBe(true);
      expect(Column.getFill(ws, "C")).toMatchObject({ fgColor: { argb: "FFFF0000" } });
    }
    const written = new TextDecoder().decode(
      unpackZipSync(await Workbook.toBuffer(streamedBook)).get("xl/worksheets/sheet1.xml")!.data
    );
    expect(written).toMatch(/<row r="3"[^>]*thickBot="1"/);
  });
});
