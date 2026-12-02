import { expectValidXlsb } from "@excel/__tests__/helpers/expect-valid-xlsb";
import { expectValidXlsx } from "@excel/__tests__/helpers/expect-valid-xlsx";
import {
  Cell,
  Column,
  ExcelArgumentError,
  Range,
  Row,
  Stream,
  Table,
  ValueType,
  Workbook,
  Worksheet
} from "@excel/index";
import type { CellSharedFormulaMasterValue } from "@excel/index";
import { escapeRegExp } from "@utils/regexp";
import { describe, it, expect } from "vitest";

describe("Worksheet", () => {
  describe("Shared Formulae", () => {
    it("Fills formula using 2D array values", () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb);

      Worksheet.fillFormula(ws, "A1:B2", "ROW()+COLUMN()", [
        [2, 3],
        [3, 4]
      ]);
      expect(Cell.getValue(ws, "A1")).toEqual({
        formula: "ROW()+COLUMN()",
        shareType: "shared",
        ref: "A1:B2",
        result: 2
      });
      expect(Cell.getValue(ws, "B1")).toEqual({
        sharedFormula: "A1",
        result: 3
      });
      expect(Cell.getValue(ws, "A2")).toEqual({
        sharedFormula: "A1",
        result: 3
      });
      expect(Cell.getValue(ws, "B2")).toEqual({
        sharedFormula: "A1",
        result: 4
      });
    });

    it("Translates formulae to slave cells", () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb);

      Cell.setValue(ws, "A1", 1);
      Cell.setValue(ws, "B1", 2);
      Worksheet.fillFormula(ws, "A2:B3", "A1", [
        [1, 2],
        [1, 2]
      ]);
      expect(Cell.getValue(ws, "A2")).toEqual({
        formula: "A1",
        shareType: "shared",
        ref: "A2:B3",
        result: 1
      });

      expect(Cell.getValue(ws, "B2")).toEqual({
        sharedFormula: "A2",
        result: 2
      });
      expect(Cell.getFormula(ws, "B2")).toBe("B1");

      expect(Cell.getValue(ws, "A3")).toEqual({
        sharedFormula: "A2",
        result: 1
      });
      expect(Cell.getFormula(ws, "A3")).toBe("A2");

      expect(Cell.getValue(ws, "B3")).toEqual({
        sharedFormula: "A2",
        result: 2
      });
      expect(Cell.getFormula(ws, "B3")).toBe("B2");
    });

    it("Fills formula down using 1D array values", () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb);

      Worksheet.fillFormula(ws, "A1:A4", "ROW()+COLUMN()", [2, 3, 4, 5]);
      expect(Cell.getValue(ws, "A1")).toEqual({
        formula: "ROW()+COLUMN()",
        shareType: "shared",
        ref: "A1:A4",
        result: 2
      });
      expect(Cell.getValue(ws, "A2")).toEqual({
        sharedFormula: "A1",
        result: 3
      });
      expect(Cell.getValue(ws, "A3")).toEqual({
        sharedFormula: "A1",
        result: 4
      });
      expect(Cell.getValue(ws, "A4")).toEqual({
        sharedFormula: "A1",
        result: 5
      });
    });

    it("Fills formula across using 1D array values", () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb);

      Worksheet.fillFormula(ws, "A1:D1", "ROW()+COLUMN()", [2, 3, 4, 5]);
      expect(Cell.getValue(ws, "A1")).toEqual({
        formula: "ROW()+COLUMN()",
        shareType: "shared",
        ref: "A1:D1",
        result: 2
      });
      expect(Cell.getValue(ws, "B1")).toEqual({
        sharedFormula: "A1",
        result: 3
      });
      expect(Cell.getValue(ws, "C1")).toEqual({
        sharedFormula: "A1",
        result: 4
      });
      expect(Cell.getValue(ws, "D1")).toEqual({
        sharedFormula: "A1",
        result: 5
      });
    });

    it("Fills formula down and across using 1D array values", () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb);

      Worksheet.fillFormula(ws, "A1:B2", "ROW()+COLUMN()", [2, 3, 3, 4]);
      expect(Cell.getValue(ws, "A1")).toEqual({
        formula: "ROW()+COLUMN()",
        shareType: "shared",
        ref: "A1:B2",
        result: 2
      });
      expect(Cell.getValue(ws, "B1")).toEqual({
        sharedFormula: "A1",
        result: 3
      });
      expect(Cell.getValue(ws, "A2")).toEqual({
        sharedFormula: "A1",
        result: 3
      });
      expect(Cell.getValue(ws, "B2")).toEqual({
        sharedFormula: "A1",
        result: 4
      });
    });

    it("Fills formula using function", () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb);

      Worksheet.fillFormula(ws, "A1:B2", "ROW()+COLUMN()", (r, c) => r + c);
      expect(Cell.getValue(ws, "A1")).toEqual({
        formula: "ROW()+COLUMN()",
        shareType: "shared",
        ref: "A1:B2",
        result: 2
      });
      expect(Cell.getValue(ws, "B1")).toEqual({
        sharedFormula: "A1",
        result: 3
      });
      expect(Cell.getValue(ws, "A2")).toEqual({
        sharedFormula: "A1",
        result: 3
      });
      expect(Cell.getValue(ws, "B2")).toEqual({
        sharedFormula: "A1",
        result: 4
      });
    });

    it("Fills formula for a single cell range", () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb);

      Worksheet.fillFormula(ws, "C3:C3", "SUM(A3:B3)", [10]);
      expect(Cell.getValue(ws, "C3")).toEqual({
        formula: "SUM(A3:B3)",
        shareType: "shared",
        ref: "C3:C3",
        result: 10
      });
    });

    it("fillFormula with callback receives correct row and column", () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb);

      const calls: Array<[number, number]> = [];
      Worksheet.fillFormula(ws, "B2:C3", "ROW()", (r, c) => {
        calls.push([r, c]);
        return r * 10 + c;
      });

      expect(calls).toEqual([
        [2, 2],
        [2, 3],
        [3, 2],
        [3, 3]
      ]);
      expect(Cell.getValue(ws, "B2")).toMatchObject({ result: 22 });
      expect(Cell.getValue(ws, "C3")).toMatchObject({ result: 33 });
    });
  });

  // Writing into a fill's first cell leaves the rest of the fill its formulas, as Excel does (issue #274).
  describe("replacing a shared formula's master", () => {
    /** B2:B4 filled with `A2*2`, read back so the master is one a file made: `<f t="shared" ref="B2:B4" si="0">`. */
    async function filled(): Promise<{ wb: Workbook.Handle; ws: Worksheet.Handle }> {
      const source = Workbook.create();
      const sheet = Workbook.addWorksheet(source, "S");
      Row.addMany(sheet, [["Value", "Double"], [1], [2], [3]]);
      Worksheet.fillFormula(sheet, "B2:B4", "A2*2", [2, 4, 6]);
      const wb = await Workbook.read(await Workbook.toBuffer(source));
      return { wb, ws: Workbook.getWorksheet(wb, "S")! };
    }

    function formulas(
      ws: Parameters<typeof Cell.getFormula>[0],
      ...addresses: string[]
    ): Array<string | undefined> {
      return addresses.map(address => Cell.getFormula(ws, address));
    }

    async function expectWrittenInEveryFormat(
      wb: Workbook.Handle,
      expected: Record<string, string | undefined>
    ): Promise<void> {
      for (const format of ["xlsx", "xlsb", "xls"] as const) {
        const bytes = await Workbook.toBuffer(wb, { format });
        // The package itself, not only this library's reading of it: a shared group that lost its master is what
        // Office repairs.
        if (format === "xlsx") {
          await expectValidXlsx(bytes, { label: format });
        } else if (format === "xlsb") {
          await expectValidXlsb(bytes, { label: format });
        }
        const back = await Workbook.read(bytes, { format });
        const ws = Workbook.getWorksheet(back, "S")!;
        expect(
          Object.fromEntries(Object.keys(expected).map(a => [a, Cell.getFormula(ws, a)])),
          format
        ).toEqual(expected);
      }
    }

    it.each([100, null, "text"])("keeps the dependents' formulas under %j", async value => {
      const { wb, ws } = await filled();
      Cell.setValue(ws, "B2", value);
      expect(Cell.getValue(ws, "B3")).toEqual({ formula: "A3*2", result: 4 });
      expect(Cell.getValue(ws, "B4")).toEqual({ formula: "A4*2", result: 6 });
      await expectWrittenInEveryFormat(wb, { B3: "A3*2", B4: "A4*2" });
    });

    it("keeps the dependents' formulas under another formula", async () => {
      const { wb, ws } = await filled();
      Cell.setValue(ws, "B2", { formula: "A2*3" });
      expect(formulas(ws, "B2", "B3", "B4")).toEqual(["A2*3", "A3*2", "A4*2"]);
      await expectWrittenInEveryFormat(wb, { B2: "A2*3", B3: "A3*2", B4: "A4*2" });
    });

    it("keeps a dependent shared from a plain formula, written through a range", () => {
      const ws = Workbook.addWorksheet(Workbook.create(), "S");
      Cell.setValue(ws, "B1", { formula: "A1*2" });
      Cell.setValue(ws, "B2", { sharedFormula: "B1", result: 4 });
      Range.setValues(ws, "B1", [[7]]);
      expect(Cell.getValue(ws, "B2")).toEqual({ formula: "A2*2", result: 4 });
    });

    it("leaves the fill shared when a dependent is written over", async () => {
      const { ws } = await filled();
      Cell.setValue(ws, "B3", 100);
      expect(Cell.getValue(ws, "B4")).toEqual({ sharedFormula: "B2", result: 6 });
    });

    it("keeps the dependents' formulas when a splice overwrites the master's row", async () => {
      const { wb, ws } = await filled();
      // Row 2 is overwritten and row 3 deleted: B4 moves up to B3 and reads A3, which was A4.
      Row.splice(ws, 2, 2, [10, 20]);
      expect(formulas(ws, "B2", "B3")).toEqual([undefined, "A3*2"]);
      await expectWrittenInEveryFormat(wb, { B3: "A3*2" });
    });

    it("keeps the dependents' formulas when a splice overwrites the master's column", () => {
      const ws = Workbook.addWorksheet(Workbook.create(), "S");
      Worksheet.fillFormula(ws, "B1:D1", "A1*2");
      Column.splice(ws, 2, 1, ["x"]);
      expect(Cell.getValue(ws, "C1")).toEqual({ formula: "B1*2" });
      expect(Cell.getValue(ws, "D1")).toEqual({ formula: "C1*2" });
    });

    it("keeps the dependents' formulas when the master is merged into the cell before it", async () => {
      const { wb, ws } = await filled();
      Worksheet.merge(ws, "A2:B2");
      expect(formulas(ws, "B3", "B4")).toEqual(["A3*2", "A4*2"]);
      await expectWrittenInEveryFormat(wb, { B3: "A3*2", B4: "A4*2" });
    });

    it("lets a value that declares the same fill again keep it, with its new formula", async () => {
      const { wb, ws } = await filled();
      const master = Cell.getValue(ws, "B2") as CellSharedFormulaMasterValue;
      expect(master).toEqual({ formula: "A2*2", shareType: "shared", ref: "B2:B4", result: 2 });
      Cell.setValue(ws, "B2", { ...master, formula: "A2*3" });
      expect(Cell.getValue(ws, "B3")).toEqual({ sharedFormula: "B2", result: 4 });
      expect(formulas(ws, "B3", "B4")).toEqual(["A3*3", "A4*3"]);
      await expectWrittenInEveryFormat(wb, { B2: "A2*3", B3: "A3*3", B4: "A4*3" });
    });

    it("leaves a fill as it was when its master's own value is written back", async () => {
      const { ws } = await filled();
      Cell.setValue(ws, "B2", Cell.getValue(ws, "B2"));
      Row.setValues(ws, 2, Row.getValues(ws, 2));
      expect(Cell.getValue(ws, "B4")).toEqual({ sharedFormula: "B2", result: 6 });
    });

    it("unshares only the dependents a narrower fill no longer covers", async () => {
      const { wb, ws } = await filled();
      Cell.setValue(ws, "B2", { formula: "A2*3", shareType: "shared", ref: "B2:B3" });
      expect(Cell.getValue(ws, "B3")).toMatchObject({ sharedFormula: "B2" });
      expect(Cell.getValue(ws, "B4")).toEqual({ formula: "A4*2", result: 6 });
      await expectWrittenInEveryFormat(wb, { B3: "A3*3", B4: "A4*2" });
    });

    it("keeps the dependents' formulas when the master's row is given new values", async () => {
      const { wb, ws } = await filled();
      Row.setValues(ws, 2, [10, 20]);
      expect(formulas(ws, "B2", "B3", "B4")).toEqual([undefined, "A3*2", "A4*2"]);
      await expectWrittenInEveryFormat(wb, { B3: "A3*2", B4: "A4*2" });
    });

    it("leaves a dependent a row write gives the new master as written, and unshares the rest", async () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Cell.setValue(ws, "A1", 1);
      Worksheet.fillFormula(ws, "B1:C2", "A1*2");
      Row.setValues(ws, 1, [2, { formula: "A1*3" }, { sharedFormula: "B1" }]);
      expect(Cell.getValue(ws, "C1")).toEqual({ sharedFormula: "B1" });
      expect(formulas(ws, "B1", "C1", "B2", "C2")).toEqual(["A1*3", "B1*3", "A2*2", "B2*2"]);
      expect(Cell.getValue(ws, "C2")).toEqual({ formula: "B2*2" });
      await expectWrittenInEveryFormat(wb, { B1: "A1*3", C1: "B1*3", B2: "A2*2", C2: "B2*2" });
    });

    it("keeps the dependents' formulas when the master is given a model", async () => {
      const { wb, ws } = await filled();
      Cell.setModel(ws, "B2", { address: "B2", type: ValueType.Number, value: 5 });
      expect(formulas(ws, "B3", "B4")).toEqual(["A3*2", "A4*2"]);
      await expectWrittenInEveryFormat(wb, { B3: "A3*2", B4: "A4*2" });
    });

    it("keeps the dependents' formulas when a cell splice overwrites the master", async () => {
      const { wb, ws } = await filled();
      Row.spliceCells(ws, 2, 2, 1, "x");
      expect(formulas(ws, "B3", "B4")).toEqual(["A3*2", "A4*2"]);
      await expectWrittenInEveryFormat(wb, { B3: "A3*2", B4: "A4*2" });
    });

    it("keeps the text of every formula a cell splice moves, as it keeps a plain formula's", async () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Cell.setValue(ws, "A1", 1);
      Worksheet.fillFormula(ws, "C1:E1", "A1*2");
      Cell.setValue(ws, "F1", { formula: "A1*3" });
      // Deleting B1 shifts C1:F1 left without rewriting what they say.
      Row.spliceCells(ws, 1, 2, 1);
      expect(formulas(ws, "B1", "C1", "D1", "E1")).toEqual(["A1*2", "B1*2", "C1*2", "A1*3"]);
      await expectWrittenInEveryFormat(wb, { B1: "A1*2", C1: "B1*2", D1: "C1*2", E1: "A1*3" });
    });

    it.each(["$B$1", "B$1", "b1", "B01", "$B$01"])(
      "stores a dependent naming its master as %j by the master's own address",
      async master => {
        const wb = Workbook.create();
        const ws = Workbook.addWorksheet(wb, "S");
        Cell.setValue(ws, "B1", { formula: "A1*2" });
        Cell.setValue(ws, "B2", { sharedFormula: master });
        expect(Cell.getValue(ws, "B2")).toEqual({ sharedFormula: "B1" });
        await expectWrittenInEveryFormat(wb, { B2: "A2*2" });
        Row.insert(ws, 1, []);
        expect(Cell.getValue(ws, "B3")).toEqual({ sharedFormula: "B2" });
        await expectWrittenInEveryFormat(wb, { B3: "A3*2" });
        Cell.setValue(ws, "B2", 0);
        expect(Cell.getValue(ws, "B3")).toEqual({ formula: "A3*2" });
      }
    );

    it.each(["B$$1", "B0", "XFE1", "B1048577", "B1:B2"])(
      "refuses %j as a master's address, as no writer could find it",
      master => {
        const ws = Workbook.addWorksheet(Workbook.create(), "S");
        Cell.setValue(ws, "B1", { formula: "A1*2" });
        expect(() => Cell.setValue(ws, "B2", { sharedFormula: master })).toThrow(
          ExcelArgumentError
        );
      }
    );

    it("finds a master a streamed sheet holds after it has written earlier rows", async () => {
      const writer = new Stream.WorkbookWriter({});
      const ws = Workbook.addWorksheet(writer, "S");
      // More rows than the writer's buffer keeps before it compacts, so its rows no longer start at index 0.
      for (let row = 1; row <= 1100; row++) {
        Row.add(ws, [row]);
        Row.commit(ws, row);
      }
      Cell.setValue(ws, "B1101", { formula: "A1101*2" });
      Cell.setValue(ws, "B1102", { sharedFormula: "B1101" });
      expect(Cell.getFormula(ws, "B1102")).toBe("A1102*2");
      const back = Workbook.getWorksheet(await Workbook.read(await writer.toBuffer()), "S")!;
      expect(Cell.getFormula(back, "B1102")).toBe("A1102*2");
    });

    it.each(["xlsx", "xlsb"] as const)(
      "writes a streamed %s dependent its own formula when its master's row is written without declaring it",
      async format => {
        const writer = new Stream.WorkbookWriter({ format });
        const ws = Workbook.addWorksheet(writer, "S");
        // C1 is written with its master, so the row shares it; B2 comes after the master has gone out.
        Row.add(ws, [1, { formula: "A1*2" }, { sharedFormula: "B1" }]);
        Row.add(ws, [2, { sharedFormula: "B1" }]);
        Row.add(ws, [3, { formula: "A3*2", shareType: "shared", ref: "B3:B4" }]);
        Row.add(ws, [4, { sharedFormula: "B3" }]);
        Row.add(ws, [5, { sharedFormula: "B3" }]);
        const bytes = await writer.toBuffer();
        if (format === "xlsx") {
          await expectValidXlsx(bytes);
        } else {
          await expectValidXlsb(bytes);
        }
        const back = Workbook.getWorksheet(await Workbook.read(bytes, { format }), "S")!;
        expect(formulas(back, "C1", "B2", "B4", "B5")).toEqual(["B1*2", "A2*2", "A4*2", "A5*2"]);
        expect(Cell.getValue(back, "C1")).toMatchObject({ sharedFormula: "B1" });
      }
    );

    it("numbers each fill of a streamed xlsx sheet apart", async () => {
      const writer = new Stream.WorkbookWriter({});
      const ws = Workbook.addWorksheet(writer, "S");
      Row.add(ws, [1, { formula: "A1*2", shareType: "shared", ref: "B1:B2" }]);
      Row.add(ws, [2, { sharedFormula: "B1" }]);
      Row.add(ws, [3, { formula: "A3*3", shareType: "shared", ref: "B3:B4" }]);
      Row.add(ws, [4, { sharedFormula: "B3" }]);
      const bytes = await writer.toBuffer();
      await expectValidXlsx(bytes);
      const back = Workbook.getWorksheet(await Workbook.read(bytes), "S")!;
      expect(formulas(back, "B2", "B4")).toEqual(["A2*2", "A4*3"]);
    });

    it("finds a dependent that names its master with `$`", () => {
      const ws = Workbook.addWorksheet(Workbook.create(), "S");
      Cell.setValue(ws, "B1", { formula: "A1*2" });
      Cell.setValue(ws, "B2", { sharedFormula: "$B$1" });
      Cell.setValue(ws, "B1", 0);
      expect(Cell.getValue(ws, "B2")).toEqual({ formula: "A2*2" });
    });

    it("leaves a cell alone that stopped being a dependent", () => {
      const ws = Workbook.addWorksheet(Workbook.create(), "S");
      Cell.setValue(ws, "B1", { formula: "A1*2" });
      Cell.setValue(ws, "B2", { sharedFormula: "B1" });
      Cell.setValue(ws, "B2", { formula: "A2*5" });
      Cell.setValue(ws, "B3", { sharedFormula: "B1" });
      Cell.setValue(ws, "B3", 7);
      Cell.setValue(ws, "B1", 0);
      expect(Cell.getValue(ws, "B2")).toEqual({ formula: "A2*5" });
      expect(Cell.getValue(ws, "B3")).toBe(7);
    });

    it.each(["xlsx", "xlsb"] as const)(
      "keeps the dependents' formulas in a streamed %s sheet",
      async format => {
        const writer = new Stream.WorkbookWriter({ format });
        const ws = Workbook.addWorksheet(writer, "S");
        Row.add(ws, [1, { formula: "A1*2", shareType: "shared", ref: "B1:B3" }]);
        Row.add(ws, [2, { sharedFormula: "B1" }]);
        Row.add(ws, [3, { sharedFormula: "B1" }]);
        Cell.setValue(ws, "B1", 100);
        expect(formulas(ws, "B2", "B3")).toEqual(["A2*2", "A3*2"]);
        const back = Workbook.getWorksheet(
          await Workbook.read(await writer.toBuffer(), { format }),
          "S"
        )!;
        expect(formulas(back, "B1", "B2", "B3")).toEqual([undefined, "A2*2", "A3*2"]);
      }
    );

    it("finds every dependent of a fill large enough to compact its index while it is made", async () => {
      const wb = Workbook.create();
      const ws = Workbook.addWorksheet(wb, "S");
      Worksheet.fillFormula(ws, "B1:B3000", "A1*2");
      Cell.setValue(ws, "B1", 0);
      const missing: number[] = [];
      for (let row = 2; row <= 3000; row++) {
        if (Cell.getFormula(ws, `B${row}`) !== `A${row}*2`) {
          missing.push(row);
        }
      }
      expect(missing).toEqual([]);
      await Workbook.toBuffer(wb);
    });

    it("keeps its index of dependents within a constant factor of the live ones", () => {
      const ws = Workbook.addWorksheet(Workbook.create(), "S");
      Worksheet.fillFormula(ws, "B1:B2000", "A1*2");
      // Each insertion gives every dependent a value naming the master's new place, and drops the old cells.
      for (let i = 0; i < 10; i++) {
        Row.insert(ws, 1, []);
      }
      const index = ws._sharedFollowers!;
      const entries = [...index.masters.values()].reduce((n, cells) => n + cells.size, 0);
      expect(index.size).toBe(entries);
      expect(entries).toBeLessThan(4 * 1999);
      expect(Cell.getFormula(ws, "B2010")).toBe("A2010*2");
    });

    it("lets a streamed sheet forget the masters of the rows it has written", async () => {
      const writer = new Stream.WorkbookWriter({});
      const ws = Workbook.addWorksheet(writer, "S");
      Row.add(ws, [1, { formula: "A1*2", shareType: "shared", ref: "B1:B2" }]);
      Row.add(ws, [2, { sharedFormula: "B1" }]);
      expect(ws._sharedFollowers?.masters.size).toBe(1);
      Row.commit(ws, 2);
      expect(ws._sharedFollowers?.masters.size).toBe(0);
      await writer.toBuffer();
    });
  });

  // Every call that writes cells checks a dependent's master as `Cell.setValue` does, before it writes anything — with
  // the values the same call writes, at the places they will have (issue #274).
  describe("checking a dependent's master in every call that writes one", () => {
    const M = { formula: "A1*2" };
    type Sheet = Worksheet.Handle;
    const table = (rows: unknown[][], ref = "A1") =>
      ({
        name: "T",
        ref,
        columns: rows[0]?.map((_, j) => ({ name: `c${j}` })) ?? [],
        rows
      }) as never;

    const accepted: Array<[string, (ws: Sheet) => void]> = [
      ["Row.add, a master to the left", ws => void Row.add(ws, [1, M, { sharedFormula: "B1" }])],
      [
        "Row.addMany, a fill down",
        ws =>
          void Row.addMany(ws, [
            [1, M],
            [2, { sharedFormula: "B1" }]
          ])
      ],
      [
        "Row.add by column key",
        ws => {
          Column.setDefinitions(ws, [{ key: "a" }, { key: "b" }]);
          Row.add(ws, { a: 1, b: M });
          Row.add(ws, { a: 2, b: { sharedFormula: "B1" } });
        }
      ],
      [
        "Row.setValues with { base: 0 }",
        ws => {
          Row.add(ws, [1, M]);
          Row.setValues(ws, 2, [2, { sharedFormula: "B1" }], { base: 0 });
        }
      ],
      [
        "Row.insert below its master",
        ws => {
          Row.add(ws, [1, M]);
          Row.insert(ws, 2, [2, { sharedFormula: "B1" }]);
        }
      ],
      [
        "Row.insertMany, a fill",
        ws =>
          void Row.insertMany(ws, 1, [
            [1, M],
            [2, { sharedFormula: "B1" }]
          ])
      ],
      [
        "Row.splice",
        ws => {
          Row.add(ws, [1, M]);
          Row.splice(ws, 2, 0, [2, { sharedFormula: "B1" }]);
        }
      ],
      [
        "Row.spliceCells",
        ws => {
          Row.add(ws, [1, M]);
          Row.spliceCells(ws, 1, 3, 0, { sharedFormula: "B1" });
        }
      ],
      [
        "Range.setValues, the master in the same call",
        ws => Range.setValues(ws, "B1:C1", [[M, { sharedFormula: "B1" }]])
      ],
      [
        "Column.setValues, a fill",
        ws => Column.setValues(ws, "B", [M, { sharedFormula: "B1" }], { base: 0 })
      ],
      ["Column.splice, a fill", ws => Column.splice(ws, 2, 0, [M, { sharedFormula: "B1" }])],
      ["Column.setHeader", ws => Column.setHeader(ws, "B", [M, { sharedFormula: "B1" }] as never)],
      ["Worksheet.addAoa", ws => void Worksheet.addAoa(ws, [[M], [{ sharedFormula: "A1" }]])],
      [
        "Worksheet.addJson",
        ws => void Worksheet.addJson(ws, [{ a: M }, { a: { sharedFormula: "A2" } }])
      ],
      ["Table.add, a fill", ws => void Table.add(ws, table([[M], [{ sharedFormula: "A2" }]]))],
      [
        "Table.addRow",
        ws => Table.addRow(Table.add(ws, table([[M]])), [{ sharedFormula: "A2" }] as never)
      ],
      [
        "Table.addColumn",
        ws => {
          const t = Table.add(ws, table([[1], [2]]));
          Table.addColumn(t, { name: "y" }, [M, { sharedFormula: "B2" }] as never);
        }
      ],
      [
        "a master written into a merge, named by the merge's first cell, where it lands",
        ws => {
          Worksheet.merge(ws, "B1:C1");
          Range.setValues(ws, "C1:D1", [[M, { sharedFormula: "B1" }]]);
        }
      ],
      [
        "a dependent written into a merge, which lands on its first cell",
        ws => {
          Cell.setValue(ws, "B1", M);
          Worksheet.merge(ws, "C2:D2");
          Cell.setValue(ws, "D2", { sharedFormula: "B1" });
        }
      ],
      [
        "Table.setModel, a master outside the old table",
        ws => {
          Cell.setValue(ws, "A2", M);
          const t = Table.add(ws, table([[1]], "A3"));
          Table.setModel(t, table([[{ sharedFormula: "A2" }]], "A3"));
        }
      ]
    ];

    it.each(accepted)("accepts %s, and writes it", async (_, write) => {
      const wb = Workbook.create();
      write(Workbook.addWorksheet(wb, "S"));
      for (const format of ["xlsx", "xlsb"] as const) {
        await Workbook.toBuffer(wb, { format });
      }
    });

    const refused: Array<[string, (ws: Sheet) => void, string, string]> = [
      [
        "Row.add, no master",
        ws => void Row.add(ws, [1, { sharedFormula: "Z1" }]),
        "Row.add",
        "values[1]"
      ],
      [
        "Row.addMany, the master below",
        ws =>
          void Row.addMany(ws, [
            [1, { sharedFormula: "B2" }],
            [2, M]
          ]),
        "Row.addMany",
        "values[0][1]"
      ],
      [
        "Row.addMany, a chain",
        ws =>
          void Row.addMany(ws, [
            [1, M],
            [2, { sharedFormula: "B1" }],
            [3, { sharedFormula: "B2" }]
          ]),
        "Row.addMany",
        "values[2][1]"
      ],
      [
        "Row.addMany, an array formula as master",
        ws =>
          void Row.addMany(ws, [
            [1, { formula: "A1:A2", shareType: "array", ref: "B1:B1" }],
            [2, { sharedFormula: "B1" }]
          ]),
        "Row.addMany",
        "values[1][1]"
      ],
      [
        "Row.setValues over its own master",
        ws => {
          Row.add(ws, [1, M]);
          Row.setValues(ws, 1, [5, 5, { sharedFormula: "B1" }]);
        },
        "Row.setValues",
        "values[2]"
      ],
      [
        "Row.setValues with { base: 1 }, naming the caller's index",
        ws => Row.setValues(ws, 1, [null, M, { sharedFormula: "Z1" }], { base: 1 }),
        "Row.setValues",
        "values[2]"
      ],
      [
        "Column.setValues with { base: 0 }, naming the caller's index",
        ws => Column.setValues(ws, "B", [M, { sharedFormula: "Z1" }], { base: 0 }),
        "Column.setValues",
        "values[1]"
      ],
      [
        "Column.setValues with { base: 1 }, naming the caller's index",
        ws => Column.setValues(ws, "B", [null, M, { sharedFormula: "Z1" }], { base: 1 }),
        "Column.setValues",
        "values[2]"
      ],
      [
        "Row.insert, a master the insertion pushes down",
        ws => {
          Row.addMany(ws, [[1], [2, M]]);
          Row.insert(ws, 2, [3, { sharedFormula: "B2" }]);
        },
        "Row.insert",
        "values[1]"
      ],
      [
        "Row.spliceCells, a master it removes",
        ws => {
          Row.add(ws, [1, M]);
          Row.spliceCells(ws, 1, 2, 1, 7, { sharedFormula: "B1" });
        },
        "Row.spliceCells",
        "inserts[1]"
      ],
      [
        "Cell.setValue, a linked master",
        ws => {
          Cell.setValue(ws, "B1", { ...M, hyperlink: "https://example.com" });
          Cell.setValue(ws, "B2", { sharedFormula: "B1" });
        },
        "Cell.setValue",
        "value"
      ],
      [
        "Cell.setModel, no master",
        ws =>
          Cell.setModel(ws, "B2", { address: "B2", type: ValueType.Formula, sharedFormula: "Z9" }),
        "Cell.setModel",
        "model"
      ],
      [
        "Range.setValues, a hole over the master it names",
        ws => {
          Cell.setValue(ws, "B1", M);
          // eslint-disable-next-line no-sparse-arrays
          Range.setValues(ws, "B1:C1", [[, { sharedFormula: "B1" }]]);
        },
        "Range.setValues",
        "values[0][1]"
      ],
      [
        "a master named by a merged cell its value does not land on",
        ws => {
          Worksheet.merge(ws, "B1:C1");
          Range.setValues(ws, "C1:D1", [[M, { sharedFormula: "C1" }]]);
        },
        "Range.setValues",
        "values[0][1]"
      ],
      [
        "Column.splice, a master the insertion pushes right",
        ws => {
          Cell.setValue(ws, "B1", M);
          Column.splice(ws, 1, 0, [], [1, { sharedFormula: "C1" }]);
        },
        "Column.splice",
        "inserts[1][1]"
      ],
      [
        "Column.setDefinitions, a header naming a header",
        ws =>
          Column.setDefinitions(ws, [
            { header: "x" },
            { header: [1, { sharedFormula: "B1" }] as never }
          ]),
        "Column.setDefinitions",
        "definitions[1].header[1]"
      ],
      [
        "Worksheet.addJson, naming the header row",
        ws => void Worksheet.addJson(ws, [{ a: { sharedFormula: "A1" } }]),
        "Worksheet.addJson",
        "data[0].a"
      ],
      [
        "Table.add, naming the header row",
        ws => void Table.add(ws, table([[{ sharedFormula: "A1" }]])),
        "Table.add",
        "model.rows[0][0]"
      ],
      [
        "Table.addRow, a master the new row pushes down",
        ws => Table.addRow(Table.add(ws, table([[M]])), [{ sharedFormula: "A2" }] as never, 0),
        "Table.addRow",
        "values[0]"
      ]
    ];

    it.each(refused)("refuses %s, before writing anything", (_, write, where, field) => {
      const ws = Workbook.addWorksheet(Workbook.create(), "S");
      let error: unknown;
      try {
        write(ws);
      } catch (thrown) {
        error = thrown;
      }
      expect(error).toBeInstanceOf(ExcelArgumentError);
      expect((error as ExcelArgumentError).message).toMatch(
        new RegExp(`^${escapeRegExp(where)}: ${escapeRegExp(field)}\\.sharedFormula must be`)
      );
    });

    it("leaves the sheet as it was when a batch is refused", () => {
      const ws = Workbook.addWorksheet(Workbook.create(), "S");
      expect(() =>
        Row.addMany(ws, [
          [1, { sharedFormula: "B2" }],
          [2, M]
        ])
      ).toThrow(ExcelArgumentError);
      expect(Row.getCount(ws)).toBe(0);
    });

    it("leaves the master as it was when a range write with a hole over it is refused", () => {
      const ws = Workbook.addWorksheet(Workbook.create(), "S");
      Cell.setValue(ws, "B1", M);
      // eslint-disable-next-line no-sparse-arrays
      expect(() => Range.setValues(ws, "B1:C1", [[, { sharedFormula: "B1" }]])).toThrow(
        ExcelArgumentError
      );
      expect(Cell.getValue(ws, "B1")).toEqual(M);
      expect(Cell.getValue(ws, "C1")).toBeNull();
    });

    it.each([
      ["Row.add", (ws: Stream.WorksheetWriter) => void Row.add(ws, [1, { sharedFormula: "Z1" }])],
      [
        "WorksheetWriter.addRows",
        (ws: Stream.WorksheetWriter) =>
          void ws.addRows([
            [1, { sharedFormula: "B2" }],
            [2, M]
          ])
      ],
      [
        "Stream.setCellValue",
        (ws: Stream.WorksheetWriter) => {
          ws.addRow([1]);
          Stream.setCellValue(ws.getCell(1, 2), { sharedFormula: "Z9" });
        }
      ]
    ])("refuses a dependent with no master in a streamed sheet, through %s", (where, write) => {
      const ws = Workbook.addWorksheet(new Stream.WorkbookWriter({}), "S");
      expect(() => write(ws)).toThrow(new RegExp(`^${where.replace(".", "\\.")}: `));
    });
  });
});
