/**
 * The XLSB reader remembers what it read as `modelHash(getWorkbookModelForHash(workbook))` — the model with its rows
 * built one at a time as the walk reaches them — and a write compares that against `modelHash(getWorkbookModel(…))`.
 * The two must agree on every workbook, or an unchanged one loses the passthrough; and the deferred form must still
 * see an edit to a row.
 */
import { readFile } from "node:fs/promises";

import { Cell, Table, Workbook, Worksheet } from "@excel";
import { getWorkbookModel, getWorkbookModelForHash } from "@excel/core/workbook-model";
import { DeferredList } from "@excel/utils/deferred-list";
import { modelHash, sameHash } from "@excel/xlsb/model-hash";
import { describe, expect, it } from "vitest";

const hashes = (workbook: Workbook.Handle) => [
  modelHash(getWorkbookModel(workbook as never)),
  modelHash(getWorkbookModelForHash(workbook as never))
];

describe("getWorkbookModelForHash", () => {
  it("hashes a deferred list as the array of its items, and tells arrays and objects apart", () => {
    expect(
      sameHash(modelHash([1, { a: 2 }]), modelHash(new DeferredList(() => [1, { a: 2 }])))
    ).toBe(true);
    expect(sameHash(modelHash([{}, { k: 1 }]), modelHash([{ k: { k: 1 } }]))).toBe(false);
    expect(sameHash(modelHash([[], 1]), modelHash([[1]]))).toBe(false);
  });

  it("hashes as the whole model does — sparse rows, styles, merges and several sheets", () => {
    const workbook = Workbook.create();
    const sheet = Workbook.addWorksheet(workbook, "S");
    Worksheet.addAoa(sheet, [["a", 1], [], ["c", { formula: "B1*2", result: 2 }]]);
    Cell.setValue(sheet, "D40", "far");
    Cell.setStyle(sheet, "A1", { font: { bold: true } });
    Worksheet.merge(sheet, "E1:F2");
    Workbook.addWorksheet(workbook, "Empty");
    const [whole, deferred] = hashes(workbook);
    expect(sameHash(whole, deferred)).toBe(true);
  });

  it("restates a renamed table's references in the deferred rows as the whole model does", () => {
    const source = Workbook.create();
    const sheet = Workbook.addWorksheet(source, "S");
    Worksheet.addAoa(sheet, [["x"], [1], [2]]);
    Table.add(sheet, { name: "Tb", ref: "A1", columns: [{ name: "x" }], rows: [[1], [2]] });
    // A table a file names `T2` is stored as `_T2`; a formula still naming `T2` is restated in the model.
    const model = JSON.parse(
      JSON.stringify(Workbook.getModel(source)).replaceAll('"Tb"', '"T2"')
    ) as ReturnType<typeof Workbook.getModel>;
    const workbook = Workbook.create();
    Workbook.setModel(workbook, model);
    Cell.setValue(Workbook.getWorksheet(workbook, "S")!, "C1", { formula: "SUM(T2[x])" });
    const restated = getWorkbookModel(workbook as never).worksheets[0]!.rows!.flatMap(
      row => row.cells
    );
    expect(restated.some(cell => (cell as { formula?: string }).formula === "SUM(_T2[x])")).toBe(
      true
    );
    const [whole, deferred] = hashes(workbook);
    expect(sameHash(whole, deferred)).toBe(true);
  });

  it("agrees on a workbook read from XLSB, and sees a cell edit", async () => {
    const bytes = await readFile(new URL("data/table-this-row.excel.xlsb", import.meta.url));
    const workbook = await Workbook.read(new Uint8Array(bytes));
    const [whole, deferred] = hashes(workbook);
    expect(sameHash(whole, deferred)).toBe(true);
    Cell.setValue(Workbook.listWorksheets(workbook)[0]!, "A1", "edited");
    expect(sameHash(deferred, modelHash(getWorkbookModelForHash(workbook as never)))).toBe(false);
  });
});
