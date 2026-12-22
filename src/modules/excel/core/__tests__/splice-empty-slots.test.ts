/**
 * What a row or column splice leaves in a slot that held nothing: nothing. A slot whose content moved away with
 * nothing moving in, and a gap between the cells of a row that moves, show the format of the row and the column they
 * are in, as they did before the edit; neither gains an empty cell of its own.
 */

import { Cell, Column, Row, Workbook, Worksheet } from "@excel";
import { describe, expect, it } from "vitest";

function sheet() {
  return Workbook.addWorksheet(Workbook.create(), "S");
}

describe("a splice of cells within a row", () => {
  it("leaves a slot nothing moves into empty, showing its row's format", () => {
    // E7 is removed and F7, which held nothing, takes its place: an empty, unformatted cell was left there, hiding the
    // row's bold.
    const ws = sheet();
    Row.setFont(ws, 7, { bold: true });
    Cell.setValue(ws, "E7", 1);
    Cell.setValue(ws, "H7", 2);
    Column.splice(ws, 5, 1);
    expect(Cell.has(ws, "E7")).toBe(false);
    expect(Cell.getFont(ws, "E7")?.bold).toBe(true);
    expect(Cell.getValue(ws, "G7")).toBe(2);
  });

  it("leaves a slot nothing moves into empty, showing its column's format", () => {
    const ws = sheet();
    Column.setNumFmt(ws, 6, "0.0");
    Cell.setValue(ws, "E7", 1);
    Cell.setValue(ws, "H7", 2);
    Column.splice(ws, 5, 1);
    expect(Cell.has(ws, "E7")).toBe(false);
    expect(Cell.getNumFmt(ws, "E7")).toBe("0.0");
  });

  it("gives a merge whose first column it removes a first cell in its row's format", () => {
    const ws = sheet();
    Worksheet.merge(ws, { top: 7, left: 5, bottom: 10, right: 7 });
    Row.setFont(ws, 7, { bold: true });
    Column.setNumFmt(ws, 8, "0.0");
    Column.splice(ws, 5, 1);
    expect(Worksheet.getMergedRegions(ws)).toEqual([{ top: 7, left: 5, bottom: 10, right: 6 }]);
    expect(Cell.getFont(ws, "E7")?.bold).toBe(true);
    expect(Cell.getFont(ws, "F7")?.bold).toBe(true);
    expect(Cell.getNumFmt(ws, "G7")).toBe("0.0");
  });
});

describe("a row that moves", () => {
  it("brings only the cells it holds", () => {
    // Its cells were copied slot by slot up to the last, making an empty cell in every gap of both rows.
    const ws = sheet();
    Cell.setFont(ws, "F6", { bold: true });
    Cell.setValue(ws, "B7", 1);
    Cell.setValue(ws, "G7", 2);
    Row.splice(ws, 6, 1);
    expect(Cell.getValue(ws, "B6")).toBe(1);
    expect(Cell.getValue(ws, "G6")).toBe(2);
    for (const address of ["A6", "C6", "D6", "E6", "F6"]) {
      expect(Cell.has(ws, address)).toBe(false);
    }
    expect(Cell.getFont(ws, "F6")?.bold).toBeUndefined();
    expect(Row.getCellCount(ws, 6)).toBe(7);
  });

  it("is duplicated with only the cells it holds", () => {
    const ws = sheet();
    Row.setFont(ws, 2, { italic: true });
    Cell.setValue(ws, "A2", 1);
    Cell.setValue(ws, "E2", 2);
    Row.duplicate(ws, 2, 2, { insert: true });
    for (const row of [3, 4]) {
      expect(Cell.getValue(ws, { row, col: 5 })).toBe(2);
      expect(Cell.has(ws, { row, col: 3 })).toBe(false);
      expect(Cell.getFont(ws, { row, col: 3 })?.italic).toBe(true);
    }
  });

  it("deletes every row it removes when fewer rows follow them", () => {
    // Only the rows a move wrote over or left were cleared, so deleting rows 2 to 4 of five kept rows 3 and 4.
    const ws = sheet();
    for (let row = 1; row <= 5; row++) {
      Cell.setValue(ws, { row, col: 1 }, row);
    }
    Row.splice(ws, 2, 3);
    expect([1, 2, 3, 4, 5].map(row => Cell.getValue(ws, { row, col: 1 }))).toEqual([
      1,
      5,
      null,
      null,
      null
    ]);
    expect(Worksheet.rowCount(ws)).toBe(2);
  });

  it("past a merge it shortens, leaves the rows it deletes deleted", () => {
    // Rows 6 and 7 go; the merge over 7 and 8 becomes a single cell and is dropped. Row 7's value came back.
    const ws = sheet();
    Worksheet.merge(ws, { top: 7, left: 1, bottom: 8, right: 1 });
    Cell.setValue(ws, "G7", 6);
    Row.splice(ws, 6, 2);
    expect(Worksheet.getMergedRegions(ws)).toEqual([]);
    for (let row = 5; row <= 9; row++) {
      expect(Cell.getValue(ws, { row, col: 7 })).toBeNull();
    }
  });
});
