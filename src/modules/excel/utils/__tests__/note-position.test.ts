import { Cell, Column, Row, Stream, Workbook, Worksheet } from "@excel/index";
import {
  modelSheetPixels,
  noteVmlAnchor,
  OOXML_SHEET_LIMITS,
  vmlAnchorPosition
} from "@excel/utils/note-geometry";
import { describe, expect, it } from "vitest";

/** A sheet of default cells: columns 64 pixels wide, rows 20. */
const pixels = modelSheetPixels({});

describe("a note box's position", () => {
  it("starts the VML anchor where it is placed, measured from the cell", () => {
    // B3 (zero-based 2, 1): 150 points right is 200 pixels — three columns and 8 pixels on, column E (4) — and
    // 30 points up is 40 pixels, two rows, to row 1 (zero-based 0).
    const anchor = noteVmlAnchor(
      { row: 2, col: 1 },
      { width: 48, height: 22.5 },
      pixels,
      OOXML_SHEET_LIMITS,
      {
        left: 150,
        top: -30
      }
    );
    expect(anchor).toEqual([4, 8, 0, 0, 5, 8, 1, 10]);
    expect(vmlAnchorPosition(anchor.join(", "), { row: 2, col: 1 }, pixels)).toEqual({
      left: 150,
      top: -30
    });
  });

  it("is absent for the place a new note's box starts", () => {
    const anchor = noteVmlAnchor({ row: 2, col: 1 }, undefined, pixels, OOXML_SHEET_LIMITS);
    expect(vmlAnchorPosition(anchor.join(", "), { row: 2, col: 1 }, pixels)).toBeUndefined();
  });

  for (const format of ["xlsx", "xlsb", "xls"] as const) {
    it(`survives ${format}, and the box stays beside its cell when rows are inserted above`, async () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "N");
      Column.setWidth(ws, "C", 20);
      Row.setHeight(ws, 4, 40);
      Cell.setNote(ws, "B3", {
        texts: [{ text: "placed" }],
        left: 150,
        top: -30,
        width: 120,
        height: 80
      });
      Cell.setNote(ws, "H2", "where Excel puts it");
      const back = await Workbook.read(await Workbook.toBuffer(wb, { format }));
      const sheet = Workbook.getWorksheets(back)[0]!;
      const note = (address: string) =>
        (Worksheet.getModel(sheet).rows ?? [])
          .flatMap(row => row.cells)
          .find(cell => cell.address === address)?.comment?.note;
      // Whole pixels: a file holds the corner to the pixel, which is three quarters of a point.
      expect(note("B3")?.left).toBeCloseTo(150, 0);
      expect(note("B3")?.top).toBeCloseTo(-30, 0);
      expect(note("H2")).not.toHaveProperty("left");
      // Measured from the cell: two rows inserted above move the note to B5, and its box with it.
      Row.insertMany(sheet, 1, [[], []]);
      const moved = await Workbook.read(await Workbook.toBuffer(back));
      const placed = (Worksheet.getModel(Workbook.getWorksheets(moved)[0]!).rows ?? [])
        .flatMap(row => row.cells)
        .find(cell => cell.address === "B5")?.comment?.note;
      expect(placed?.left).toBeCloseTo(150, 0);
      expect(placed?.top).toBeCloseTo(-30, 0);
    });
  }

  it("is kept for a box anywhere but where an unplaced one is written, in that cell too", () => {
    // Column C (zero-based 2), row 1 for a note in B3: Excel's own offsets, not this library's 6 and 14 pixels.
    expect(vmlAnchorPosition("2, 15, 1, 2, 4, 15, 5, 16", { row: 2, col: 1 }, pixels)).toEqual({
      left: 59.3,
      top: -13.5
    });
    expect(
      vmlAnchorPosition("2, 6, 1, 14, 4, 2, 5, 16", { row: 2, col: 1 }, pixels)
    ).toBeUndefined();
  });

  for (const format of ["xlsx", "xlsb", "xls"] as const) {
    it(`keeps a box placed in the cell an unplaced one starts in through ${format}`, async () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "N");
      Cell.setNote(ws, "B3", {
        texts: [{ text: "placed" }],
        left: 55,
        top: -10,
        width: 90,
        height: 50
      });
      const back = await Workbook.read(await Workbook.toBuffer(wb, { format }));
      const note = Cell.getNote(Workbook.getWorksheets(back)[0]!, "B3") as {
        left?: number;
        top?: number;
      };
      expect(note.left).toBeCloseTo(55, 0);
      expect(note.top).toBeCloseTo(-10, 0);
    });
  }

  for (const format of ["xlsx", "xlsb", "xls"] as const) {
    it(`reads a box over a tall row at its size, and a placed one of the default size as unsized, from ${format}`, async () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "N");
      Row.setHeight(ws, 4, 40);
      Cell.setNote(ws, "D5", { texts: [{ text: "sized" }], width: 150, height: 90 });
      Cell.setNote(ws, "B3", { texts: [{ text: "placed" }], left: 20, top: -10 });
      const sheet = Workbook.getWorksheets(
        await Workbook.read(await Workbook.toBuffer(wb, { format }))
      )[0]!;
      const sized = Cell.getNote(sheet, "D5") as { width?: number; height?: number };
      expect(sized.width).toBeCloseTo(150, 0);
      expect(sized.height).toBeCloseTo(90, 0);
      const placed = Cell.getNote(sheet, "B3") as { width?: number; left?: number };
      expect(placed.left).toBeCloseTo(20, 0);
      expect(placed).not.toHaveProperty("width");
    });
  }

  it("writes a placed box of the default size back as the same box, through .xls", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "N");
    Column.setWidth(ws, "F", 30);
    Cell.setNote(ws, "B3", { texts: [{ text: "placed" }], left: 150, top: 0 });
    // The anchor the box has, as XLSX states it.
    const anchor = async (workbook: ReturnType<typeof Workbook.create>) =>
      (
        Cell.getNote(
          Workbook.getWorksheets(await Workbook.read(await Workbook.toBuffer(workbook)))[0]!,
          "B3"
        ) as { anchor?: string }
      ).anchor;
    const once = await Workbook.read(await Workbook.toBuffer(wb, { format: "xls" }));
    const twice = await Workbook.read(await Workbook.toBuffer(once, { format: "xls" }));
    expect(Cell.getNote(Workbook.getWorksheets(once)[0]!, "B3")).not.toHaveProperty("width");
    expect(await anchor(twice)).toBe(await anchor(once));
    expect(await anchor(once)).toBe(await anchor(wb));
  });

  it("is measured over the heights of rows written long before, when streamed", async () => {
    // A box placed thousands of rows up, over a tall row written near the top of the sheet.
    const note = { texts: [{ text: "up" }], left: 10, top: -61_500, width: 60, height: 30 };
    const buffered = Workbook.create();
    const writer = new Stream.WorkbookWriter({});
    const sheets = [Workbook.addWorksheet(buffered, "N"), writer.addWorksheet("N")] as const;
    for (const sheet of sheets) {
      Row.setHeight(sheet, 2, 60);
      for (const row of [2, 4100, 4102]) {
        Cell.setValue(sheet, `A${row}`, row);
      }
      Cell.setNote(sheet, "B4102", note);
    }
    for (const row of [2, 4100, 4102]) {
      Stream.commitRow(sheets[1].getRow(row));
    }
    sheets[1].commit();
    const box = async (bytes: Uint8Array) => {
      const read = Cell.getNote(
        Workbook.getWorksheets(await Workbook.read(bytes))[0]!,
        "B4102"
      ) as {
        top?: number;
        height?: number;
        anchor?: string;
      };
      return { top: read.top, height: read.height, anchor: read.anchor };
    };
    const streamed = await box(await writer.toBuffer());
    expect(streamed.top).toBeCloseTo(-61_500, 0);
    expect(streamed).toEqual(await box(await Workbook.toBuffer(buffered)));
  });

  it("is refused when it is not a number", () => {
    const ws = Workbook.addWorksheet(Workbook.create(), "N");
    expect(() => Cell.setNote(ws, "A1", { left: "far" } as never)).toThrow(/left/);
  });
});
