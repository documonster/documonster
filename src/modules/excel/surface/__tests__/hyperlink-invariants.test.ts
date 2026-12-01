/**
 * The invariants `core/sheet-hyperlinks.ts` keeps over a sheet's links, through every edit that changes a cell's value
 * or moves cells, and every container: one link per cell, a holder that follows the value the cell holds now, and a
 * link that survives a value change.
 */
import { extractAll } from "@archive/unzip/extract";
import { ExcelFormula } from "@excel/bridge/formula";
import { cellGetModel, cellSetModel } from "@excel/core/cell";
import { findCell } from "@excel/core/worksheet-core";
import {
  Cell,
  Column,
  ExcelArgumentError,
  ExcelInvalidAddressError,
  Hyperlink,
  Range,
  Row,
  Stream,
  Table,
  ValueType,
  Workbook,
  Worksheet
} from "@excel/index";
import type { CellValue, SheetHyperlink } from "@excel/index";
import { WorkbookReader } from "@excel/stream/workbook-reader";
import { describe, expect, it } from "vitest";

/** A run font every container writes back as it is — each fills in what a font leaves out. */
const BOLD = { bold: true, name: "Calibri", size: 11, family: 2 };

function newSheet(): { wb: Workbook.Handle; ws: Worksheet.Handle } {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Workbook.addWorksheet(wb, "Data");
  return { wb, ws };
}

async function roundTrip(
  wb: Workbook.Handle,
  format: "xlsx" | "xlsb" | "xls" = "xlsx"
): Promise<Worksheet.Handle> {
  const back = await Workbook.read(await Workbook.toBuffer(wb, { format }), { format });
  return Workbook.getWorksheet(back, "S")!;
}

async function sheetXml(wb: Workbook.Handle): Promise<string> {
  const entries = await extractAll(await Workbook.toBuffer(wb));
  return new TextDecoder().decode(entries.get("xl/worksheets/sheet1.xml")!.data);
}

describe("one link per cell", () => {
  it("a value bringing its own link replaces the sheet's link over the cell", async () => {
    const { wb, ws } = newSheet();
    Cell.setValue(ws, "A1", 5);
    Hyperlink.add(ws, "A1", { target: "https://sheet" });
    Cell.setValue(ws, "A1", { text: "now text", hyperlink: "https://value" });
    expect(Hyperlink.list(ws)).toEqual([{ ref: "A1", target: "https://value" }]);
    expect(Hyperlink.list(await roundTrip(wb))).toEqual([{ ref: "A1", target: "https://value" }]);
  });

  it("Hyperlink.add replaces the link a value carries", () => {
    const { ws } = newSheet();
    Cell.setValue(ws, "A1", { text: "t", hyperlink: "https://value" });
    Hyperlink.add(ws, "A1", { target: "https://added" });
    expect(Hyperlink.list(ws)).toEqual([{ ref: "A1", target: "https://added" }]);
    expect(Cell.getValue(ws, "A1")).toEqual({ text: "t", hyperlink: "https://added" });
  });

  it("a value link inside a range link takes its cell out of the range, losing neither", async () => {
    const { wb, ws } = newSheet();
    Hyperlink.add(ws, "B2:D4", { target: "https://range", tooltip: "r" });
    Cell.setValue(ws, "C3", { text: "x", hyperlink: "https://inner" });
    const expected: SheetHyperlink[] = [
      { ref: "B2:D2", target: "https://range", tooltip: "r" },
      { ref: "B3", target: "https://range", tooltip: "r" },
      { ref: "C3", target: "https://inner" },
      { ref: "D3", target: "https://range", tooltip: "r" },
      { ref: "B4:D4", target: "https://range", tooltip: "r" }
    ];
    expect(Hyperlink.list(ws)).toEqual(expected);
    for (const format of ["xlsx", "xlsb", "xls"] as const) {
      expect(Hyperlink.list(await roundTrip(wb, format))).toEqual(expected);
    }
  });
});

describe("a link follows the value the cell holds now", () => {
  it("a linked number set to text gives the text the link, before and after a save", async () => {
    const { wb, ws } = newSheet();
    Cell.setValue(ws, "A1", 5);
    Hyperlink.add(ws, "A1", { target: "https://sheet", tooltip: "t" });
    Cell.setValue(ws, "A1", "text now");
    const value = { text: "text now", hyperlink: "https://sheet", tooltip: "t" };
    expect(Cell.getValue(ws, "A1")).toEqual(value);
    expect(Cell.getValue(await roundTrip(wb), "A1")).toEqual(value);
  });

  it("linked text set to a number keeps the link beside the number", async () => {
    const { wb, ws } = newSheet();
    Cell.setValue(ws, "A1", { text: "t", hyperlink: "https://v", tooltip: "tip" });
    Cell.setValue(ws, "A1", 7);
    expect(Cell.getValue(ws, "A1")).toBe(7);
    expect(Hyperlink.list(ws)).toEqual([{ ref: "A1", target: "https://v", tooltip: "tip" }]);
    const back = await roundTrip(wb);
    expect(Cell.getValue(back, "A1")).toBe(7);
    expect(Hyperlink.list(back)).toEqual(Hyperlink.list(ws));
  });

  it("new text on linked text keeps the link; Hyperlink.remove drops it", () => {
    const { ws } = newSheet();
    Cell.setValue(ws, "A1", { text: "old", hyperlink: "https://v" });
    Cell.setValue(ws, "A1", "new");
    expect(Cell.getValue(ws, "A1")).toEqual({ text: "new", hyperlink: "https://v" });
    Cell.setValue(ws, "A1", null);
    expect(Cell.getHyperlink(ws, "A1")).toBe("https://v");
    expect(Hyperlink.remove(ws, "A1")).toBe(true);
    expect(Hyperlink.list(ws)).toEqual([]);
  });

  it("Range.setValues, Row.setValues and Column.setValues keep links the same way", () => {
    const { ws } = newSheet();
    Cell.setValue(ws, "A1", { text: "a", hyperlink: "https://a" });
    Cell.setValue(ws, "B1", 2);
    Hyperlink.add(ws, "B1", { target: "https://b" });
    Range.setValues(ws, "A1:B1", [[1, "two"]]);
    expect(Cell.getValue(ws, "A1")).toBe(1);
    expect(Cell.getValue(ws, "B1")).toEqual({ text: "two", hyperlink: "https://b" });
    Row.setValues(ws, 1, ["one", 2]);
    expect(Cell.getValue(ws, "A1")).toEqual({ text: "one", hyperlink: "https://a" });
    expect(Cell.getValue(ws, "B1")).toBe(2);
    Column.setValues(ws, 1, [undefined, 3], { base: 1 } as never);
    Column.setValues(ws, "A", [9], { base: 0 });
    expect(Cell.getValue(ws, "A1")).toBe(9);
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A1", target: "https://a" },
      { ref: "B1", target: "https://b" }
    ]);
  });

  it("a model that puts a sheet link over a text cell loads it onto the value", () => {
    const { wb, ws } = newSheet();
    Cell.setValue(ws, "A1", "t");
    Hyperlink.add(ws, "A2", { target: "https://a2" });
    const model = Worksheet.getModel(ws);
    model.hyperlinks = [{ ref: "A1", target: "https://model" }];
    const other = Workbook.addWorksheet(wb, "Copy");
    Worksheet.setModel(other, { ...model, name: "Copy" });
    expect(Cell.getValue(other, "A1")).toEqual({ text: "t", hyperlink: "https://model" });
  });
});

describe("structural edits", () => {
  function row1(): Worksheet.Handle {
    const { ws } = newSheet();
    Cell.setValue(ws, "A1", { text: "t", hyperlink: "https://v" });
    Cell.setValue(ws, "B1", 5);
    Hyperlink.add(ws, "B1", { target: "https://num" });
    Hyperlink.add(ws, "C1:D1", { target: "https://rng" });
    return ws;
  }

  it("Row.spliceCells moves the sheet's links in the row with their cells", () => {
    const ws = row1();
    Row.spliceCells(ws, 1, 1, 1);
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A1", target: "https://num" },
      { ref: "B1:C1", target: "https://rng" }
    ]);
    expect(Cell.getValue(ws, "A1")).toBe(5);
  });

  it("Row.spliceCells gives an inserted cell no link and splits a link it lands in", () => {
    const ws = row1();
    Row.spliceCells(ws, 1, 4, 0, "new");
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A1", target: "https://v" },
      { ref: "B1", target: "https://num" },
      { ref: "C1", target: "https://rng" },
      { ref: "E1", target: "https://rng" }
    ]);
    expect(Cell.getValue(ws, "D1")).toBe("new");
  });

  it("Row.duplicate copies the links within the row", () => {
    for (const insert of [false, true]) {
      const ws = row1();
      Row.duplicate(ws, 1, 2, { insert });
      expect(Hyperlink.list(ws).map(link => link.ref)).toEqual([
        "A1",
        "B1",
        "C1:D1",
        "A2",
        "B2",
        "C2:D2",
        "A3",
        "B3",
        "C3:D3"
      ]);
    }
  });

  it("a column delete leaves a link's ref canonical", () => {
    const ws = row1();
    Column.splice(ws, 3, 1);
    expect(Hyperlink.list(ws)).toContainEqual({ ref: "C1", target: "https://rng" });
    expect(Hyperlink.get(ws, "C1")).toEqual({ ref: "C1", target: "https://rng" });
  });

  it("a row splice writing text over a linked number re-homes the link", () => {
    const ws = row1();
    Row.splice(ws, 1, 1, ["x", "y"]);
    expect(Cell.getValue(ws, "B1")).toEqual({ text: "y", hyperlink: "https://num" });
    expect(Hyperlink.list(ws).filter(link => link.ref === "B1")).toHaveLength(1);
  });

  it("an overwriting Row.duplicate cuts a link spanning the rows it replaces", async () => {
    const { wb, ws } = newSheet();
    Hyperlink.add(ws, "C1:D1", { target: "https://row" });
    Hyperlink.add(ws, "C2:D3", { target: "https://tall" });
    Row.duplicate(ws, 1, 1);
    const expected: SheetHyperlink[] = [
      { ref: "C1:D1", target: "https://row" },
      { ref: "C2:D2", target: "https://row" },
      { ref: "C3:D3", target: "https://tall" }
    ];
    expect(Hyperlink.list(ws)).toEqual(expected);
    expect(Hyperlink.list(await roundTrip(wb))).toEqual(expected);
  });

  it("Row.spliceCells moving a link onto one spanning other rows splits that one around it", () => {
    const { ws } = newSheet();
    Hyperlink.add(ws, "C1", { target: "https://moved" });
    Hyperlink.add(ws, "B1:B2", { target: "https://tall" });
    Row.spliceCells(ws, 1, 1, 1);
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "B1", target: "https://moved" },
      { ref: "B2", target: "https://tall" }
    ]);
  });
});

describe("merges through row edits", () => {
  it("an overwriting Row.duplicate moves a merge below it as the rows it replaces go", async () => {
    const { wb, ws } = newSheet();
    Worksheet.merge(ws, "E4:F6");
    Worksheet.merge(ws, "D2:E3");
    Row.duplicate(ws, 2, 2);
    // Rows 3-4 are replaced by copies of row 2: the merge's rows 5-6 stay where they were, and the merge over rows 2-3
    // keeps row 2.
    expect(Worksheet.mergedRegions(ws)).toEqual([
      { top: 5, left: 5, bottom: 6, right: 6 },
      { top: 2, left: 4, bottom: 2, right: 5 }
    ]);
    const back = await roundTrip(wb);
    expect(Worksheet.mergedRegions(back)).toHaveLength(2);
  });

  it("a delete ending inside a merge keeps the merge's rows above it", () => {
    const { ws } = newSheet();
    Worksheet.merge(ws, "A1:B4");
    Row.splice(ws, 3, 4);
    expect(Worksheet.mergedRegions(ws)).toEqual([{ top: 1, left: 1, bottom: 2, right: 2 }]);
  });

  it("a splice that removes and inserts nothing keeps every merge's merged cells", () => {
    const { ws } = newSheet();
    Worksheet.merge(ws, "B1:C2");
    Column.splice(ws, 3, 0);
    expect(Cell.getType(ws, "C2")).toBe(ValueType.Merge);
    Row.splice(ws, 1, 0);
    expect(Cell.getType(ws, "C2")).toBe(ValueType.Merge);
  });

  it("Row.duplicate copies a merged cell as empty, not as its master's value", () => {
    const { ws } = newSheet();
    Worksheet.merge(ws, "A1:B2");
    Cell.setValue(ws, "A1", { text: "m", hyperlink: "https://m" });
    Row.duplicate(ws, 2, 1, { insert: true });
    expect(Cell.getValue(ws, "A3")).toBeNull();
    expect(Cell.getValue(ws, "B3")).toBeNull();
    expect(Hyperlink.list(ws)).toEqual([{ ref: "A1", target: "https://m" }]);
  });
});

describe("a formula carrying a link", () => {
  it("is calculated, keeps its link, and feeds the formulas that read it", async () => {
    const { wb, ws } = newSheet();
    Cell.setValue(ws, "A1", 2);
    Cell.setValue(ws, "B1", { formula: "A1*3", hyperlink: "https://x", tooltip: "t" });
    Cell.setValue(ws, "C1", { formula: "B1+1" });
    ExcelFormula.calculate(wb);
    expect(Cell.getValue(ws, "B1")).toEqual({
      text: "6",
      hyperlink: "https://x",
      tooltip: "t",
      formula: "A1*3",
      result: 6
    });
    expect(Cell.getValue(ws, "C1")).toEqual({ formula: "B1+1", result: 7 });
    Cell.setValue(ws, "A1", 5);
    ExcelFormula.calculate(wb);
    expect(Cell.getValue(ws, "B1")).toMatchObject({ text: "15", result: 15 });
    expect(Cell.getValue(ws, "C1")).toEqual({ formula: "B1+1", result: 16 });
    expect(Hyperlink.list(ws)).toEqual([{ ref: "B1", target: "https://x", tooltip: "t" }]);
    expect(Cell.getValue(await roundTrip(wb), "B1")).toMatchObject({
      formula: "A1*3",
      result: 15,
      hyperlink: "https://x"
    });
  });
});

describe("internal writes", () => {
  /** A1 holds linked text (the link on the value), B1 a linked number (the link beside it). */
  function linkedRow(ws: Worksheet.Handle, row = 1): void {
    Cell.setValue(ws, `A${row}`, { text: "old", hyperlink: "https://a" });
    Cell.setValue(ws, `B${row}`, 5);
    Hyperlink.add(ws, `B${row}`, { target: "https://b" });
  }

  it("a table's header and body values keep the links of the cells they land on", () => {
    const { ws } = newSheet();
    linkedRow(ws, 1);
    linkedRow(ws, 2);
    Table.add(ws, {
      name: "T",
      ref: "A1",
      columns: [{ name: "x" }, { name: "y" }],
      rows: [[1, "text"]]
    });
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A1", target: "https://a" },
      { ref: "B1", target: "https://b" },
      { ref: "A2", target: "https://a" },
      { ref: "B2", target: "https://b" }
    ]);
    // The header text now carries the link that sat beside the number; the body number gave its link back.
    expect(Cell.getValue(ws, "B1")).toEqual({ text: "y", hyperlink: "https://b" });
    expect(Cell.getValue(ws, "A2")).toBe(1);
    expect(Cell.getValue(ws, "B2")).toEqual({ text: "text", hyperlink: "https://b" });
  });

  it("Table.addRow moves a row's links with its values and leaves the totals row's in place", () => {
    const { ws } = newSheet();
    const t = Table.add(ws, {
      name: "T",
      ref: "A1",
      totalsRow: true,
      columns: [
        { name: "x", totalsRowLabel: "Sum" },
        { name: "y", totalsRowFunction: "sum" }
      ],
      rows: [
        ["r1", 1],
        ["r2", 2]
      ]
    });
    Hyperlink.add(ws, "A2", { target: "https://r1" });
    Hyperlink.add(ws, "B2", { target: "https://n1" });
    Hyperlink.add(ws, "B4", { target: "https://total" });
    Table.addRow(t, ["new", 9], 0);
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A3", target: "https://r1" },
      { ref: "B3", target: "https://n1" },
      { ref: "B5", target: "https://total" }
    ]);
    expect(Cell.getValue(ws, "A2")).toBe("new");
    expect(Cell.getValue(ws, "A3")).toEqual({ text: "r1", hyperlink: "https://r1" });
    Table.removeRows(t, 0);
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A2", target: "https://r1" },
      { ref: "B2", target: "https://n1" },
      { ref: "B4", target: "https://total" }
    ]);
  });

  it("a moved link wins its new cell from a link over a range", () => {
    const { ws } = newSheet();
    const t = Table.add(ws, {
      name: "T",
      ref: "A1",
      columns: [{ name: "x" }],
      rows: [[1], [2]]
    });
    Hyperlink.add(ws, "A2", { target: "https://moving" });
    Hyperlink.add(ws, "A3:A4", { target: "https://range" });
    Table.addRow(t, [0], 0);
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A3", target: "https://moving" },
      { ref: "A4", target: "https://range" }
    ]);
  });

  it("spilled results keep the links over the cells they land on, and so does a spill that shrinks", () => {
    const { ws, wb } = newSheet();
    Cell.setValue(ws, "A1", { formula: "SEQUENCE(Data!A1)" } as never);
    Cell.setValue(Workbook.getWorksheet(wb, "Data")!, "A1", 3);
    // A value in the way would block the spill, so the cells it lands on hold only their links.
    Hyperlink.add(ws, "A2", { target: "https://a2" });
    Hyperlink.add(ws, "A3", { target: "https://a3" });
    ExcelFormula.calculate(wb);
    expect(Cell.getValue(ws, "A2")).toBe(2);
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A2", target: "https://a2" },
      { ref: "A3", target: "https://a3" }
    ]);
    Cell.setValue(Workbook.getWorksheet(wb, "Data")!, "A1", 1);
    ExcelFormula.calculate(wb);
    expect(Cell.getValue(ws, "A2")).toBeNull();
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A2", target: "https://a2" },
      { ref: "A3", target: "https://a3" }
    ]);
  });

  it("a spilled text result takes the sheet link over its cell onto the value", () => {
    const { ws, wb } = newSheet();
    Cell.setValue(ws, "A1", { formula: 'IF(SEQUENCE(2)=1,"x","y")' } as never);
    Hyperlink.add(ws, "A2", { target: "https://a2" });
    ExcelFormula.calculate(wb);
    expect(Cell.getValue(ws, "A2")).toEqual({ text: "y", hyperlink: "https://a2" });
  });

  it("column headers keep the links of the cells they are written into", () => {
    const { ws } = newSheet();
    linkedRow(ws, 1);
    Column.setHeader(ws, "B", "Head");
    expect(Cell.getValue(ws, "B1")).toEqual({ text: "Head", hyperlink: "https://b" });
    Worksheet.setColumns(ws, [{ header: "A head" }, { header: ["B1", "B2"] }]);
    expect(Cell.getValue(ws, "A1")).toEqual({ text: "A head", hyperlink: "https://a" });
    expect(Cell.getValue(ws, "B1")).toEqual({ text: "B1", hyperlink: "https://b" });
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A1", target: "https://a" },
      { ref: "B1", target: "https://b" }
    ]);
  });

  it("Worksheet.addRow, fillFormula and Cell.setDateParts keep links too", () => {
    const { ws } = newSheet();
    Hyperlink.add(ws, "A1", { target: "https://new-row" });
    Worksheet.addRow(ws, ["text"]);
    expect(Cell.getValue(ws, "A1")).toEqual({ text: "text", hyperlink: "https://new-row" });
    Cell.setValue(ws, "C1", { text: "t", hyperlink: "https://c1" });
    Worksheet.fillFormula(ws, "C1:C2", "1");
    Cell.setValue(ws, "D1", { text: "t", hyperlink: "https://d1" });
    Cell.setDateParts(ws, "D1", { year: 2024, month: 1, day: 2 });
    expect(Hyperlink.list(ws)).toEqual([
      { ref: "A1", target: "https://new-row" },
      { ref: "C1", target: "https://c1" },
      { ref: "D1", target: "https://d1" }
    ]);
  });
});

describe("Hyperlink.add and find arguments", () => {
  it("refuses an empty location and a target that is a place in the workbook", () => {
    const { ws } = newSheet();
    expect(() => Hyperlink.add(ws, "A1", { location: "#" })).toThrow(ExcelArgumentError);
    expect(() => Hyperlink.add(ws, "A1", { target: "#Data!A1" })).toThrow(ExcelArgumentError);
    expect(Hyperlink.list(ws)).toEqual([]);
  });

  it("find checks the address before the sheet", () => {
    expect(() => Hyperlink.find(null as never, "nope")).toThrow(ExcelInvalidAddressError);
  });

  it("finds the link over any cell of a tall range", () => {
    const { ws } = newSheet();
    Hyperlink.add(ws, "A1:A100000", { target: "https://tall" });
    Hyperlink.add(ws, "B50000", { target: "https://b" });
    expect(Cell.getHyperlink(ws, "A99999")).toBe("https://tall");
    expect(Cell.getHyperlink(ws, "B50000")).toBe("https://b");
    expect(Cell.getHyperlink(ws, "B50001")).toBeUndefined();
  });
});

describe("streaming writer", () => {
  it("refuses a link over a cell another link covers", () => {
    const wb = new Stream.WorkbookWriter({});
    const ws = wb.addWorksheet("S");
    Hyperlink.add(ws, "A1:B2", { target: "https://a" });
    expect(() => Hyperlink.add(ws, "B2:C3", { target: "https://b" })).toThrow(ExcelArgumentError);
    expect(() => Hyperlink.add(ws, "A1:B2", { target: "https://c" })).toThrow(ExcelArgumentError);
  });

  it("refuses a value bringing its own link inside a range link where the value is given", () => {
    const wb = new Stream.WorkbookWriter({});
    const ws = wb.addWorksheet("S");
    Hyperlink.add(ws, "A1:B2", { target: "https://a" });
    const linked = { text: "t", hyperlink: "https://value" };
    expect(() => Cell.setValue(ws, "A1", linked)).toThrow(ExcelArgumentError);
    expect(() => Range.setValues(ws, "B1:B1", [[linked]])).toThrow(ExcelArgumentError);
    expect(() => Row.setValues(ws, 1, ["plain", linked])).toThrow(ExcelArgumentError);
    expect(() => ws.addRow(["plain", linked])).toThrow(ExcelArgumentError);
    expect(() => ws.addRows([["ok"], [linked]])).toThrow(ExcelArgumentError);
    expect(ws.findRow(1)).toBeUndefined();
    const row = ws.addRow(["plain"]);
    expect(() => Stream.setCellValue(Stream.getRowCell(row, 2), linked)).toThrow(
      ExcelArgumentError
    );
    // Outside the range link a value's own link is accepted.
    Cell.setValue(ws, "C1", linked);
    Row.commit(ws, 1);
  });

  it("refuses a range link over a pending cell whose value carries one", () => {
    const wb = new Stream.WorkbookWriter({});
    const ws = wb.addWorksheet("S");
    Cell.setValue(ws, "B2", { text: "t", hyperlink: "https://value" });
    expect(() => Hyperlink.add(ws, "A1:C3", { target: "https://a" })).toThrow(ExcelArgumentError);
  });

  it("refuses a link over a committed cell whose value carries one", () => {
    const wb = new Stream.WorkbookWriter({});
    const ws = wb.addWorksheet("S");
    Cell.setValue(ws, "A1", { text: "t", hyperlink: "https://value" });
    Row.commit(ws, 1);
    expect(() => Hyperlink.add(ws, "A1:B1", { target: "https://b" })).toThrow(ExcelArgumentError);
  });
});

describe("XLSX", () => {
  it("writes an internal link's attributes in the order it always has, display last", async () => {
    const { wb, ws } = newSheet();
    Cell.setValue(ws, "A1", { text: "in", hyperlink: "#S!B2", tooltip: "tip" });
    Cell.setValue(ws, "A2", 1);
    Hyperlink.add(ws, "A2", { location: "S!B3", tooltip: "t2", display: "d" });
    const xml = await sheetXml(wb);
    expect(xml).toContain('<hyperlink ref="A1" tooltip="tip" location="S!B2"/>');
    expect(xml).toContain('<hyperlink ref="A2" tooltip="t2" location="S!B3" display="d"/>');
  });

  it("keeps a place inside an external destination apart, as it was read, in every reader", async () => {
    const { wb, ws } = newSheet();
    Cell.setValue(ws, "A1", "text");
    Hyperlink.add(ws, "A1", { target: "other.xlsx", location: "Sheet1!A1", tooltip: "t" });
    const link = { ref: "A1", target: "other.xlsx", location: "Sheet1!A1", tooltip: "t" };
    expect(Hyperlink.list(ws)).toEqual([link]);
    expect(Cell.getValue(ws, "A1")).toBe("text");
    expect(Cell.getHyperlink(ws, "A1")).toBe("other.xlsx#Sheet1!A1");
    const xml = await sheetXml(wb);
    expect(xml).toMatch(/<hyperlink ref="A1" r:id="rId\d+" tooltip="t" location="Sheet1!A1"\/>/);
    for (const format of ["xlsx", "xlsb", "xls"] as const) {
      const back = await roundTrip(wb, format);
      expect(Hyperlink.list(back), format).toEqual([link]);
      expect(Cell.getValue(back, "A1"), format).toBe("text");
    }

    const reader = new WorkbookReader(await Workbook.toBuffer(wb), {
      worksheets: "emit",
      hyperlinks: "cache"
    });
    for await (const sheet of reader) {
      for await (const _row of sheet) {
        // drain
      }
      const links = (sheet as unknown as { hyperlinks?: Record<string, Record<string, string>> })
        .hyperlinks;
      if ((sheet as unknown as { name?: string }).name === "S" || links?.A1 !== undefined) {
        const read = links!.A1;
        expect(read.location).toBe("Sheet1!A1");
        expect(read.target).toBeUndefined();
        expect(
          reader.getHyperlinkTarget((sheet as unknown as { sheetNo: number }).sheetNo, read.rId)
        ).toBe("other.xlsx");
      }
    }
  });
});

describe("values under links", () => {
  it("a shared formula's master keeps its formula and its dependents", async () => {
    const { wb, ws } = newSheet();
    Cell.setValue(ws, "A1", { formula: "1", result: 1 } as never);
    Cell.setValue(ws, "A2", { sharedFormula: "A1", result: 1 } as never);
    Hyperlink.add(ws, "A1", { target: "https://master" });
    expect(Cell.getValue(ws, "A1")).toEqual({ formula: "1", result: 1 });
    expect(Cell.getType(ws, "A1")).toBe(ValueType.Formula);
    const back = await roundTrip(wb);
    expect(Cell.getValue(back, "A2")).toEqual({ sharedFormula: "A1", result: 1 });
    expect(Hyperlink.list(back)).toEqual([{ ref: "A1", target: "https://master" }]);
  });

  it("rich text under a link keeps its runs through XLSB", async () => {
    const { wb, ws } = newSheet();
    const richText = [{ text: "bold", font: BOLD }, { text: " plain" }];
    Cell.setValue(ws, "A1", { richText, hyperlink: "https://r" } as never);
    const back = await roundTrip(wb, "xlsb");
    expect(Cell.getValue(back, "A1")).toEqual(Cell.getValue(ws, "A1"));
    expect(Cell.getType(back, "A1")).toBe(ValueType.Hyperlink);
  });

  it("a rich-text cell is still rich text after its model is read and set back", () => {
    const { ws } = newSheet();
    Cell.setValue(ws, "A1", { richText: [{ text: "a", font: { italic: true } }] });
    const cell = findCell(ws as never, "A1")!;
    expect(cellGetModel(cell).type).toBe(ValueType.RichText);
    cellSetModel(cell, cellGetModel(cell));
    expect(Cell.getType(ws, "A1")).toBe(ValueType.RichText);
    cellSetModel(cell, { ...cellGetModel(cell), type: ValueType.String });
    expect(Cell.getType(ws, "A1")).toBe(ValueType.RichText);
  });
});

describe("every link kind over every value kind, through every container", () => {
  const values: [string, CellValue][] = [
    ["text", "label"],
    ["rich", { richText: [{ text: "r", font: BOLD }, { text: "t" }] }],
    ["number", 42],
    ["date", new Date(Date.UTC(2024, 0, 2))],
    ["boolean", true],
    ["error", { error: "#N/A" }],
    ["formula", { formula: "1+1", result: 2 } as CellValue],
    ["empty", null]
  ];
  const links: { target?: string; location?: string; tooltip?: string; display?: string }[] = [
    { target: "https://e.com/x" },
    { target: "https://e.com/x#frag", tooltip: "tip" },
    { location: "Data!B2", display: "shown" },
    { target: "other.xlsx", location: "Sheet1!A1" }
  ];

  function build(): Workbook.Handle {
    const { wb, ws } = newSheet();
    values.forEach(([, value], r) => {
      links.forEach((link, c) => {
        const addr = { row: r + 1, col: c + 1 };
        if (value !== null) {
          Cell.setValue(ws, addr, value);
        }
        Hyperlink.add(ws, `${String.fromCharCode(65 + c)}${r + 1}`, link);
      });
    });
    Hyperlink.add(ws, "F1:G3", { target: "https://range", tooltip: "r" });
    Cell.setValue(ws, "F2", 3);
    return wb;
  }

  for (const format of ["xlsx", "xlsb", "xls"] as const) {
    it(`reads back the same links and values from ${format}`, async () => {
      const wb = build();
      const ws = Workbook.getWorksheet(wb, "S")!;
      const back = await roundTrip(wb, format);
      expect(Hyperlink.list(back)).toEqual(Hyperlink.list(ws));
      for (let r = 1; r <= values.length; r++) {
        for (let c = 1; c <= links.length; c++) {
          const original = Cell.getValue(ws, { row: r, col: c });
          const read = Cell.getValue(back, { row: r, col: c });
          expect(read, `${format} ${values[r - 1][0]} / link ${c}`).toEqual(original);
        }
      }
    });
  }
});
