import { extractAll } from "@archive/unzip/extract";
import { Cell, Column, Row, Stream, Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

/**
 * A note's box size reaches its VML `x:Anchor`, which is all Excel places and sizes the box by: Excel 16 re-saves the
 * anchor these writes produce as it is, and ignores the shape's `width` / `height` style. Each anchor is cells (zero
 * based) and pixel offsets at 96 dpi: left column, offset, top row, offset, right column, offset, bottom row, offset.
 */

async function anchors(bytes: Uint8Array): Promise<string[]> {
  const files = await extractAll(bytes);
  const vml = [...files.entries()].find(([path]) => /vmlDrawing\d+\.vml$/.test(path))![1];
  return [...new TextDecoder().decode(vml.data).matchAll(/<x:Anchor>([^<]*)</g)].map(match =>
    match[1]!.trim()
  );
}

function sheet(): ReturnType<typeof Workbook.create> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "N");
  Cell.setNote(ws, "B3", { texts: [{ text: "big" }], width: 300, height: 200 });
  Cell.setNote(ws, "E3", { texts: [{ text: "default" }] });
  return wb;
}

describe("a note's VML anchor", () => {
  it("spans the box's size over default cells, and keeps the default box when there is none", async () => {
    // 300pt is 400px: 58 left of column C, then C to H at 64 each and 22 into I. 200pt is 266.7px: 6 left of row 2,
    // then 13 rows of 20 and 1 into row 16.
    expect(await anchors(await Workbook.toBuffer(sheet()))).toEqual([
      "2, 6, 1, 14, 8, 22, 15, 1",
      "5, 6, 1, 14, 7, 2, 5, 16"
    ]);
  });

  it("measures the sheet's own column widths and row heights", async () => {
    const wb = sheet();
    const ws = Workbook.getWorksheet(wb, "N")!;
    Column.setWidth(ws, "C", 50);
    Row.setHeight(ws, 2, 100);
    // Column C is 350px, 344 of them after the box's start, so it ends 56px into D. Row 2 is 133px, 119 after the start,
    // so the rest, 147.7px, is seven rows of 20 and 8 into row 10.
    expect((await anchors(await Workbook.toBuffer(wb)))[0]).toBe("2, 6, 1, 14, 3, 56, 9, 8");
  });

  it("is written the same way to XLSB", async () => {
    expect(await anchors(await Workbook.toBuffer(sheet(), { format: "xlsb" }))).toEqual([
      "2, 6, 1, 14, 8, 22, 15, 1",
      "5, 6, 1, 14, 7, 2, 5, 16"
    ]);
  });

  it("is written the same way by the streaming writer", async () => {
    const writer = new Stream.WorkbookWriter({});
    const ws = Workbook.addWorksheet(writer, "N");
    ws.addRow([]);
    ws.addRow([]);
    ws.addRow([]);
    Cell.setNote(ws, "B3", { texts: [{ text: "big" }], width: 300, height: 200 });
    Cell.setNote(ws, "E3", { texts: [{ text: "default" }] });
    expect(await anchors(await writer.toBuffer())).toEqual([
      "2, 6, 1, 14, 8, 22, 15, 1",
      "5, 6, 1, 14, 7, 2, 5, 16"
    ]);
  });

  for (const format of ["xlsx", "xlsb"] as const) {
    it(`measures the rows a streamed note spans, written after it (${format})`, async () => {
      // The note is on row 3; rows 4 and 5, written later, are 100 points (133px) each. Its 200-point box starts 6px
      // before row 2 ends, so it ends in row 5: 6 + 20 + 133 = 159, then 107.7px into row 5.
      const writer = new Stream.WorkbookWriter({ format });
      const ws = Workbook.addWorksheet(writer, "N");
      ws.addRow([]);
      ws.addRow([]);
      ws.addRow([]);
      Cell.setNote(ws, "B3", { texts: [{ text: "big" }], width: 300, height: 200 });
      for (const row of [4, 5]) {
        ws.addRow([]);
        Row.setHeight(ws, row, 100);
      }
      ws.addRow(["after"]);
      expect((await anchors(await writer.toBuffer()))[0]).toBe("2, 6, 1, 14, 8, 22, 4, 108");
    });

    it(`reads back the box it wrote, from either container (${format})`, async () => {
      const wb = sheet();
      Cell.setNote(Workbook.getWorksheet(wb, "N")!, "G3", {
        texts: [{ text: "margins" }],
        margins: { insetmode: "custom", inset: [1, 2, 3, 4] },
        protection: { locked: "False", lockText: "False" },
        editAs: "absolute"
      });
      const read = Workbook.getWorksheet(
        await Workbook.read(await Workbook.toBuffer(wb, { format })),
        "N"
      )!;
      expect(Cell.getNote(read, "B3")).toMatchObject({ width: 300, height: 200 });
      expect(Cell.getNote(read, "E3")).toBe("default");
      expect(Cell.getNote(read, "G3")).toMatchObject({
        margins: { insetmode: "custom", inset: [1, 2, 3, 4] },
        protection: { locked: "False", lockText: "False" },
        editAs: "absolute"
      });
    });
  }

  it("sizes a box by its anchor where the shape's style disagrees, as Excel does", async () => {
    // Excel for Mac states the style in its own pixels; the anchor, which it draws by, spans 124 × 82 pixels at 96 dpi.
    const files = await extractAll(await Workbook.toBuffer(sheet()));
    const path = [...files.keys()].find(name => /vmlDrawing\d+\.vml$/.test(name))!;
    const vml = new TextDecoder()
      .decode(files.get(path)!.data)
      .replace("width:300pt;height:200pt", "width:102pt;height:61pt")
      .replace("2, 6, 1, 14, 8, 22, 15, 1", "2, 6, 1, 14, 4, 2, 5, 20");
    const { createZip } = await import("@archive/zip/zip-bytes");
    const bytes = await createZip(
      [...files.entries()].map(([name, file]) => ({
        name,
        data: name === path ? new TextEncoder().encode(vml) : file.data
      }))
    );
    const read = Workbook.getWorksheet(await Workbook.read(bytes), "N")!;
    expect(Cell.getNote(read, "B3")).toMatchObject({ width: 93, height: 64.5 });
  });
});
