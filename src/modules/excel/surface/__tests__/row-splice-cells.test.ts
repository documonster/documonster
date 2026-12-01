import {
  Cell,
  ExcelArgumentError,
  ExcelMergeConflictError,
  Row,
  Stream,
  ValueType,
  Workbook,
  Worksheet
} from "@excel/index";
import { describe, expect, it } from "vitest";

function sheet() {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Row.setValues(ws, 1, ["a", "b", "c"]);
  Cell.setFont(ws, "B1", { bold: true });
  Cell.setNote(ws, "B1", "note");
  return ws;
}

// Expected values are what exceljs 4.4.0's `row.splice` produces for the same sheet.
describe("Row.spliceCells", () => {
  it("moves values, styles and notes left when removing", () => {
    const ws = sheet();
    Row.spliceCells(ws, 1, 1, 1);
    expect(Row.getValues(ws, 1)).toEqual(["b", "c"]);
    expect(Cell.getFont(ws, "A1")).toEqual({ bold: true });
    expect(Cell.getNote(ws, "A1")).toBe("note");
    expect(Cell.getNote(ws, "B1")).toBeUndefined();
    expect(Cell.has(ws, "C1")).toBe(false);
  });

  it("moves cells right and inserts unstyled values", () => {
    const ws = sheet();
    Row.spliceCells(ws, 1, 2, 0, "x", "y");
    expect(Row.getValues(ws, 1)).toEqual(["a", "x", "y", "b", "c"]);
    expect(Cell.getFont(ws, "B1")).toBeUndefined();
    expect(Cell.getNote(ws, "B1")).toBeUndefined();
    expect(Cell.getFont(ws, "D1")).toEqual({ bold: true });
    expect(Cell.getNote(ws, "D1")).toBe("note");
  });

  it("replaces in place when as many values are inserted as removed", () => {
    const ws = sheet();
    Row.spliceCells(ws, 1, 2, 1, "z");
    expect(Row.getValues(ws, 1)).toEqual(["a", "z", "c"]);
    expect(Cell.getFont(ws, "B1")).toBeUndefined();
  });

  it("refuses a wrong argument before changing anything", () => {
    const ws = sheet();
    expect(() => Row.spliceCells(ws, 1, 0, 1)).toThrow(ExcelArgumentError);
    expect(() => Row.spliceCells(ws, 1, 1, -1)).toThrow(ExcelArgumentError);
    expect(() => Row.spliceCells(ws, 1, 1, 0, Symbol("x") as never)).toThrow(ExcelArgumentError);
    expect(Row.getValues(ws, 1)).toEqual(["a", "b", "c"]);
  });

  it("refuses to put a value or move a cell past XFD before it changes anything", () => {
    const ws = sheet();
    Cell.setValue(ws, "XFD1", "edge");
    // The second inserted value lands past XFD; the first used to be written before that was found.
    expect(() => Row.spliceCells(ws, 2, 16384, 0, "first", "second")).toThrow(ExcelArgumentError);
    expect(Row.getValues(ws, 2)).toEqual([]);
    expect(Cell.has(ws, "XFD2")).toBe(false);
    // XFD1 would move past the edge.
    expect(() => Row.spliceCells(ws, 1, 2, 0, "x")).toThrow(/past 16384/);
    expect(Cell.getValue(ws, "XFD1")).toBe("edge");
    expect(Row.getValues(ws, 1).slice(0, 3)).toEqual(["a", "b", "c"]);
    // Deleting first makes the room an insertion needs.
    Row.spliceCells(ws, 1, 2, 1, "x");
    expect(Row.getValues(ws, 1).slice(0, 3)).toEqual(["a", "x", "c"]);
    expect(Cell.getValue(ws, "XFD1")).toBe("edge");
  });
});

// Excel's "insert/delete cells, shift right/left": a merge the shifted cells hold whole moves, one they would tear is
// refused.
describe("Row.spliceCells and merges", () => {
  function merged(...ranges: string[]) {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Row.setValues(ws, 1, ["a", "b", "c", "d", "e"]);
    Row.setValues(ws, 2, ["f", "g", "h", "i", "j"]);
    ranges.forEach(range => Worksheet.merge(ws, range));
    const regions = () =>
      Worksheet.mergedRegions(ws)
        .map(m => `${m.left},${m.top}:${m.right},${m.bottom}`)
        .sort();
    return { wb, ws, regions };
  }

  it("moves a merge confined to the row with its cells, and it survives a write", async () => {
    const { wb, ws, regions } = merged("C1:D1", "A2:B2");
    Row.spliceCells(ws, 1, 2, 0, "x");
    expect(regions()).toEqual(["1,2:2,2", "4,1:5,1"]);
    expect(Cell.getValue(ws, "D1")).toBe("c");
    expect(Cell.getType(ws, "E1")).toBe(ValueType.Merge);
    Row.spliceCells(ws, 1, 1, 2);
    expect(regions()).toEqual(["1,2:2,2", "2,1:3,1"]);
    const back = await Workbook.read(await Workbook.toBuffer(wb));
    const ws2 = Workbook.getWorksheet(back, "S")!;
    expect(
      Worksheet.mergedRegions(ws2)
        .map(m => m.left)
        .sort((a, b) => a - b)
    ).toEqual([1, 2]);
    expect(Cell.getValue(ws2, "B1")).toBe("c");
  });

  it("removes a merge lying wholly within the removed cells, and leaves one left of the edit alone", () => {
    const { ws, regions } = merged("A1:B1", "C1:D1");
    Row.spliceCells(ws, 1, 3, 2);
    expect(regions()).toEqual(["1,1:2,1"]);
    expect(Cell.getValue(ws, "C1")).toBe("e");
  });

  it.each([
    ["a merge spanning other rows that the shifted cells reach", "D1:E2", 1, 0, ["x"]],
    ["a merge the splice point cuts", "B1:D1", 3, 0, ["x"]],
    ["a merge the end of the removed cells cuts", "B1:D1", 1, 2, []],
    ["a merge an overwrite reaches part of", "B1:C1", 2, 1, ["x"]]
  ] as const)("refuses to tear %s, changing nothing", (_, range, start, count, inserts) => {
    const { ws, regions } = merged(range);
    const before = [regions(), Row.getValues(ws, 1)];
    expect(() => Row.spliceCells(ws, 1, start, count, ...inserts)).toThrow(ExcelMergeConflictError);
    expect([regions(), Row.getValues(ws, 1)]).toEqual(before);
  });

  it("leaves a merge on other rows, and one left of the edit spanning rows, alone", () => {
    const { ws, regions } = merged("A1:B2", "D2:E2");
    Row.spliceCells(ws, 1, 3, 1);
    expect(regions()).toEqual(["1,1:2,2", "4,2:5,2"]);
  });
});

describe("Row.spliceCells and merges on a streaming writer", () => {
  it("moves a merge with its cells, and refuses to tear one", async () => {
    const wb = new Stream.WorkbookWriter({});
    const ws = wb.addWorksheet("S");
    Row.setValues(ws, 1, ["a", "b", "c"]);
    Worksheet.merge(ws, "B1:C1");
    Worksheet.merge(ws, "E1:F2");
    expect(() => Row.spliceCells(ws, 1, 1, 0, "x")).toThrow(ExcelMergeConflictError);
    Row.setValues(ws, 3, ["p", "q", "r"]);
    Worksheet.merge(ws, "B3:C3");
    Row.spliceCells(ws, 3, 1, 0, "x");
    expect(Cell.getValue(ws, "C3")).toBe("q");
    expect(Cell.getType(ws, "D3")).toBe(ValueType.Merge);
    expect(Cell.getType(ws, "B3")).not.toBe(ValueType.Merge);
    await wb.commit();
  });
});
