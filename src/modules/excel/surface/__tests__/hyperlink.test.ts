/**
 * A hyperlink annotates a cell or a range and leaves the value under it alone — in the model, through every container
 * this library reads and writes, and through structural edits.
 *
 * The rule `core/hyperlink.ts` states: a link over one text or formula cell is carried by that cell's value (the
 * `{ text, hyperlink }` form, unchanged), every other link — over a number, a date, a boolean, an empty cell or a
 * range — is held by the sheet beside the values. `Hyperlink.*` answers for both.
 */
import {
  Cell,
  ExcelArgumentError,
  ExcelInvalidAddressError,
  ExcelUnsupportedFeatureError,
  Hyperlink,
  Row,
  Column,
  Stream,
  Workbook,
  Worksheet
} from "@excel/index";
import type { SheetHyperlink } from "@excel/index";
import { describe, expect, it } from "vitest";

const WHEN = new Date(Date.UTC(2024, 4, 17));

/** A sheet with a link over every kind of value, and over a range. */
function linkedWorkbook(): Workbook.Handle {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Workbook.addWorksheet(wb, "Data");
  Cell.setValue(ws, "A1", { text: "text", hyperlink: "https://e.com/t", tooltip: "a tip" });
  Cell.setValue(ws, "A2", 42);
  Hyperlink.add(ws, "A2", { target: "https://e.com/n", tooltip: "number" });
  Cell.setValue(ws, "A3", WHEN);
  Hyperlink.add(ws, "A3", { target: "https://e.com/d" });
  Cell.setValue(ws, "A4", true);
  Hyperlink.add(ws, "A4", { location: "Data!B2" });
  Cell.setValue(ws, "B1", 1);
  Cell.setValue(ws, "C2", "inside");
  Hyperlink.add(ws, "B1:C2", { target: "https://e.com/r", tooltip: "range" });
  Hyperlink.add(ws, "D5", { location: "Data!A1" });
  return wb;
}

const EXPECTED_LINKS: SheetHyperlink[] = [
  { ref: "A1", target: "https://e.com/t", tooltip: "a tip" },
  { ref: "B1:C2", target: "https://e.com/r", tooltip: "range" },
  { ref: "A2", target: "https://e.com/n", tooltip: "number" },
  { ref: "A3", target: "https://e.com/d" },
  { ref: "A4", location: "Data!B2" },
  { ref: "D5", location: "Data!A1" }
];

function sheet(wb: Workbook.Handle): Worksheet.Handle {
  return Workbook.getWorksheet(wb, "S")!;
}

function expectLinkedSheet(ws: Worksheet.Handle): void {
  expect(Hyperlink.list(ws)).toEqual(EXPECTED_LINKS);
  expect(Cell.getValue(ws, "A1")).toEqual({
    text: "text",
    hyperlink: "https://e.com/t",
    tooltip: "a tip"
  });
  expect(Cell.getValue(ws, "A2")).toBe(42);
  expect(Cell.getValue(ws, "A3")).toEqual(WHEN);
  expect(Cell.getValue(ws, "A4")).toBe(true);
  expect(Cell.getValue(ws, "B1")).toBe(1);
  expect(Cell.getValue(ws, "C2")).toBe("inside");
  expect(Cell.getValue(ws, "D5")).toBeNull();
  expect(Cell.getHyperlink(ws, "A2")).toBe("https://e.com/n");
  expect(Cell.getHyperlink(ws, "A4")).toBe("#Data!B2");
  expect(Cell.getHyperlink(ws, "C1")).toBe("https://e.com/r");
  expect(Cell.getHyperlink(ws, "D5")).toBe("#Data!A1");
  expect(Cell.getHyperlink(ws, "D4")).toBeUndefined();
}

describe("Hyperlink in the model", () => {
  it("links any value and leaves it alone", () => {
    expectLinkedSheet(sheet(linkedWorkbook()));
  });

  it("puts a link over one text cell on its value, as the cell value form does", () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", "label");
    expect(Hyperlink.add(ws, "a1", { target: "https://e.com", tooltip: "tip" })).toEqual({
      ref: "A1",
      target: "https://e.com",
      tooltip: "tip"
    });
    expect(Cell.getValue(ws, "A1")).toEqual({
      text: "label",
      hyperlink: "https://e.com",
      tooltip: "tip"
    });
    expect(Hyperlink.remove(ws, "A1")).toBe(true);
    expect(Cell.getValue(ws, "A1")).toBe("label");
    expect(Hyperlink.list(ws)).toEqual([]);
  });

  it("keeps a linked formula's formula", () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", { formula: "1+2", result: 3 });
    Hyperlink.add(ws, "A1", { location: "S!B9" });
    expect(Cell.getValue(ws, "A1")).toMatchObject({ formula: "1+2", hyperlink: "#S!B9" });
    expect(Hyperlink.find(ws, "A1")).toEqual({ ref: "A1", location: "S!B9" });
  });

  it("keeps the link beside a value that changes", () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Hyperlink.add(ws, "B2", { target: "https://e.com" });
    Cell.setValue(ws, "B2", 7);
    expect(Cell.getValue(ws, "B2")).toBe(7);
    expect(Hyperlink.find(ws, { row: 2, col: 2 })).toEqual({ ref: "B2", target: "https://e.com" });
  });

  it("hands out copies", () => {
    const ws = sheet(linkedWorkbook());
    const link = Hyperlink.get(ws, "B1:C2")!;
    link.target = "changed";
    Hyperlink.list(ws)[0]!.target = "changed";
    expect(Hyperlink.get(ws, "B1:C2")!.target).toBe("https://e.com/r");
    expect(Hyperlink.get(ws, "A1")!.target).toBe("https://e.com/t");
  });

  it("replaces the links a new one covers and refuses to cut one in two", () => {
    const ws = sheet(linkedWorkbook());
    Hyperlink.add(ws, "A1:A4", { target: "https://e.com/all" });
    expect(Cell.getValue(ws, "A1")).toBe("text");
    expect(Cell.getValue(ws, "A2")).toBe(42);
    expect(Hyperlink.find(ws, "A3")).toEqual({ ref: "A1:A4", target: "https://e.com/all" });
    expect(() => Hyperlink.add(ws, "C2:C3", { target: "https://e.com" })).toThrow(
      ExcelArgumentError
    );
    expect(Hyperlink.remove(ws, "C2")).toBe(false);
    expect(Hyperlink.remove(ws, "B1:C2")).toBe(true);
    Hyperlink.clear(ws);
    expect(Hyperlink.list(ws)).toEqual([]);
    expect(Cell.getValue(ws, "A2")).toBe(42);
  });

  it("checks its arguments", () => {
    const ws = sheet(linkedWorkbook());
    expect(() => Hyperlink.add(ws, "A1", {})).toThrow(ExcelArgumentError);
    expect(() => Hyperlink.add(ws, "A1", { target: "#S!A1" })).toThrow(ExcelArgumentError);
    expect(() => Hyperlink.add(ws, "A1", { target: "x", tooltip: 3 as never })).toThrow(
      ExcelArgumentError
    );
    expect(() => Hyperlink.add(ws, "Other!A1", { target: "x" })).toThrow(ExcelInvalidAddressError);
    expect(() => Hyperlink.find(ws, "A1:B2")).toThrow(ExcelInvalidAddressError);
    expect(() => Hyperlink.get(ws, 5 as never)).toThrow(ExcelInvalidAddressError);
  });

  it("survives the worksheet model", () => {
    const wb = linkedWorkbook();
    const copy = Workbook.create();
    const ws = Workbook.addWorksheet(copy, "S");
    Workbook.addWorksheet(copy, "Data");
    Worksheet.setModel(ws, Worksheet.getModel(sheet(wb)));
    expectLinkedSheet(ws);
  });
});

describe("Hyperlink through structural edits", () => {
  it("moves, grows and drops the sheet's links with their cells", () => {
    const ws = sheet(linkedWorkbook());
    Row.insertMany(ws, 1, [[], []]);
    expect(Hyperlink.find(ws, "A4")).toEqual({
      ref: "A4",
      target: "https://e.com/n",
      tooltip: "number"
    });
    expect(Hyperlink.get(ws, "B3:C4")).toBeDefined();
    expect(Cell.getHyperlink(ws, "A3")).toBe("https://e.com/t");
    Row.splice(ws, 4, 1);
    expect(Hyperlink.get(ws, "B3:C3")).toBeDefined();
    expect(Hyperlink.find(ws, "A4")).toEqual({ ref: "A4", target: "https://e.com/d" });
    Column.splice(ws, 2, 2);
    expect(Hyperlink.list(ws).map(link => link.ref)).toEqual(["A3", "A4", "A5", "B6"]);
  });
});

describe("Hyperlink through every container", () => {
  for (const format of ["xlsx", "xlsb", "xls"] as const) {
    it(`reads back what it wrote as ${format}`, async () => {
      const bytes = await Workbook.toBuffer(linkedWorkbook(), { format });
      const back = await Workbook.read(bytes, { format });
      expectLinkedSheet(sheet(back));
      // And again, so a second write of what was read is the same file.
      const again = await Workbook.read(await Workbook.toBuffer(back, { format }), { format });
      expectLinkedSheet(sheet(again));
    });
  }

  it("reads the same model from every container", async () => {
    const lists: SheetHyperlink[][] = [];
    for (const format of ["xlsx", "xlsb", "xls"] as const) {
      const back = await Workbook.read(await Workbook.toBuffer(linkedWorkbook(), { format }), {
        format
      });
      lists.push(Hyperlink.list(sheet(back)));
    }
    expect(lists[1]).toEqual(lists[0]);
    expect(lists[2]).toEqual(lists[0]);
  });

  for (const format of ["xlsx", "xlsb"] as const) {
    it(`writes the links a streaming ${format} writer is given`, async () => {
      const wb = new Stream.WorkbookWriter({ useStyles: true, format });
      const ws = wb.addWorksheet("S");
      wb.addWorksheet("Data").commit();
      Cell.setValue(ws, "A1", { text: "text", hyperlink: "https://e.com/t", tooltip: "a tip" });
      Cell.setValue(ws, "A2", 42);
      Hyperlink.add(ws, "A2", { target: "https://e.com/n", tooltip: "number" });
      Cell.setValue(ws, "A3", WHEN);
      Hyperlink.add(ws, "A3", { target: "https://e.com/d" });
      Cell.setValue(ws, "A4", true);
      Hyperlink.add(ws, "A4", { location: "Data!B2" });
      Cell.setValue(ws, "B1", 1);
      Cell.setValue(ws, "C2", "inside");
      Hyperlink.add(ws, "B1:C2", { target: "https://e.com/r", tooltip: "range" });
      Hyperlink.add(ws, "D5", { location: "Data!A1" });
      const back = await Workbook.read(await wb.toBuffer(), { format });
      expectLinkedSheet(sheet(back));
      expect(() => Hyperlink.list(ws as never)).toThrow(ExcelUnsupportedFeatureError);
    });
  }
});
