import { Cell, Table, Workbook, Worksheet } from "@excel";
import { describe, expect, it } from "vitest";

function source(tables = true): Workbook.Handle {
  const workbook = Workbook.create();
  const sheet = Workbook.addWorksheet(workbook, "S");
  Cell.setValue(sheet, "A2", 1);
  if (!tables) {
    return workbook;
  }
  Table.add(sheet, { name: "Sales", ref: "A1", columns: [{ name: "x" }], rows: [[1], [2]] });
  Cell.setValue(sheet, "C1", { formula: "SUM(Sales[x])", result: 3 });
  return workbook;
}

/**
 * The `.xls` and XLSB readers build the workbook in one of their own and hand its contents to the caller's, rather
 * than round-tripping it through a model. What the caller's workbook ends up holding must be what that round trip gave.
 */
describe.each(["xlsb", "xls"] as const)("reading %s into a workbook", format => {
  it("replaces what it held and keeps its sheets attached to it", async () => {
    const target = Workbook.create();
    Workbook.addWorksheet(target, "Old");
    await Workbook.read(target, await Workbook.toBuffer(source(false), { format }));
    expect(Workbook.listWorksheets(target).map(ws => Worksheet.getName(ws))).toEqual(["S"]);
    const sheet = Workbook.getWorksheet(target, "S")!;
    expect(Cell.getValue(sheet, "A2")).toBe(1);
    // An edit through the target reaches the sheet, and the sheet knows its workbook.
    Cell.setValue(sheet, "A2", 5);
    const again = await Workbook.read(await Workbook.toBuffer(target, { format }));
    expect(Cell.getValue(Workbook.getWorksheet(again, "S")!, "A2")).toBe(5);
  });

  it("keeps the caller's user functions", async () => {
    const target = Workbook.create();
    Workbook.registerFunction(target, "TWICE", (value: unknown) => Number(value) * 2);
    await Workbook.read(target, await Workbook.toBuffer(source(false), { format }));
    expect(target.userFunctions?.has("TWICE")).toBe(true);
  });
});

describe("reading xlsb into a workbook", () => {
  it("registers the tables it read, so another cannot take their names", async () => {
    const target = await Workbook.read(await Workbook.toBuffer(source(), { format: "xlsb" }));
    const sheet = Workbook.getWorksheet(target, "S")!;
    expect(Table.list(sheet).map(table => Table.getName(table))).toEqual(["Sales"]);
    expect(() =>
      Table.add(sheet, { name: "sales", ref: "E1", columns: [{ name: "y" }], rows: [[1]] })
    ).toThrow(/already/);
  });
});
