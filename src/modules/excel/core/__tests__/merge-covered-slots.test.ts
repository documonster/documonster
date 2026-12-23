/**
 * A merge's covered slots hold a cell only when they have something of their own (`findMergeMaster` in
 * `core/worksheet-core`). Every reader answers for the others as for the merged cell they would have been, so a sheet
 * whose file wrote no record for them reads exactly as one whose file wrote an empty one for each — and a merge costs
 * one record however much of the sheet it covers.
 */
import { Archive } from "@archive/index";
import { Cell, Column, Range, Row, Stream, Workbook, Worksheet } from "@excel";
import { ExcelCsv } from "@excel/bridge/csv";
import { ExcelMarkdown } from "@excel/bridge/markdown";
import type { RangeData } from "@excel/core/range";
import { mergeRange } from "@excel/core/worksheet";
import { mergeCellCount, type WorksheetData } from "@excel/core/worksheet-core";
import { iterateInterpretableRecords } from "@excel/xlsb/binary";
import { recordSpec } from "@excel/xlsb/spec/records";
import { describeWorkbook } from "@test/workbook-describe";
import { describe, expect, it } from "vitest";

const SHEET = "xl/worksheets/sheet1.xml";

/** `bytes` with its first sheet part rewritten. */
async function withSheet(bytes: Uint8Array, edit: (xml: string) => string): Promise<Uint8Array> {
  const parts = await Archive.unpackZip(bytes);
  return Archive.packZipSync(
    [...parts].map(([name, entry]): [string, Uint8Array] => [
      name,
      name === SHEET
        ? new TextEncoder().encode(edit(new TextDecoder().decode(entry.data)))
        : entry.data
    ])
  );
}

/** A sheet with values around the merge B5:D8, whose file writes an empty cell for each covered slot or none. */
async function mergedSheet(writesCoveredCells: boolean): Promise<Uint8Array> {
  const wb = Workbook.create();
  const ws = Workbook.addWorksheet(wb, "S");
  Cell.setValue(ws, "A1", 1);
  Cell.setValue(ws, "B5", "m");
  Cell.setValue(ws, "F2", 2);
  return withSheet(await Workbook.toBuffer(wb), xml => {
    let out = xml.replace(/<dimension ref="[^"]*"\/>/, "");
    if (writesCoveredCells) {
      const covered = (row: number) =>
        ["B", "C", "D"]
          .filter(col => row > 5 || col !== "B")
          .map(col => `<c r="${col}${row}"/>`)
          .join("");
      out = out.replace(/(<c r="B5"[^>]*>.*?<\/c>)/, `$1${covered(5)}`);
      out = out.replace(
        "</sheetData>",
        [6, 7, 8].map(row => `<row r="${row}">${covered(row)}</row>`).join("") + "</sheetData>"
      );
    }
    return out.replace(
      "</sheetData>",
      '</sheetData><mergeCells count="1"><mergeCell ref="B5:D8"/></mergeCells>'
    );
  });
}

/** Everything a caller can read of the sheet, without changing it. */
async function observe(bytes: Uint8Array): Promise<Record<string, unknown>> {
  const wb = await Workbook.read(bytes);
  const ws = Workbook.listWorksheets(wb)[0]!;
  const cells: unknown[] = [];
  for (let row = 1; row <= 9; row++) {
    for (let col = 1; col <= 6; col++) {
      const at = { row, col };
      cells.push([
        Cell.has(ws, at),
        Cell.getValue(ws, at),
        Cell.getType(ws, at),
        Cell.isMerged(ws, at),
        Cell.getMergeMasterAddress(ws, at),
        Cell.getText(ws, at)
      ]);
    }
  }
  const rows: unknown[] = [];
  for (let row = 1; row <= 10; row++) {
    rows.push([
      Row.has(ws, row),
      Row.getValues(ws, row),
      Row.getCellCount(ws, row),
      Row.getActualCellCount(ws, row),
      Row.hasValues(ws, row),
      Row.getDimensions(ws, row)
    ]);
  }
  const columns: unknown[] = [];
  for (let col = 1; col <= 6; col++) {
    const addresses: string[] = [];
    Column.eachAddress(ws, col, address => addresses.push(address));
    columns.push([Column.has(ws, col), Column.getValues(ws, col), addresses]);
  }
  const eachRow: number[] = [];
  Row.each(ws, row => eachRow.push(row));
  const eachColumn: number[] = [];
  Column.each(ws, col => eachColumn.push(col));
  return {
    counts: [
      Worksheet.rowCount(ws),
      Worksheet.actualRowCount(ws),
      Worksheet.columnCount(ws),
      Worksheet.actualColumnCount(ws),
      Column.getCount(ws)
    ],
    dimensions: Worksheet.getDimensions(ws),
    range: Range.getValues(ws, "A1:F10"),
    sheetValues: [Worksheet.getValues(ws), Worksheet.getValues(ws, { base: 0 })],
    json: [Worksheet.toJson(ws, { header: 1 }), Worksheet.toAoa(ws)],
    cells,
    rows,
    columns,
    eachRow,
    eachColumn,
    csv: new TextDecoder().decode(await ExcelCsv.toBuffer(wb)),
    markdown: ExcelMarkdown.format(wb),
    described: describeWorkbook(wb)
  };
}

describe("a covered slot the sheet holds no cell for", () => {
  it("reads as the merged cell a file's empty record would have made", async () => {
    const held = await observe(await mergedSheet(true));
    const unheld = await observe(await mergedSheet(false));
    for (const key of Object.keys(held)) {
      expect({ [key]: unheld[key] }).toEqual({ [key]: held[key] });
    }
    // And what both answer is the merge: its covered cells read as the master, and count toward the sheet.
    expect(unheld.counts).toEqual([8, 6, 6, 5, 6]);
    expect((unheld.range as unknown[][])[7]).toEqual([null, "m", "m", "m", null, null]);
  });

  it("is edited as the merged cell it reads as", async () => {
    const results: unknown[] = [];
    for (const writesCoveredCells of [true, false]) {
      const ws = Workbook.listWorksheets(
        await Workbook.read(await mergedSheet(writesCoveredCells))
      )[0]!;
      Cell.setValue(ws, "C6", "z");
      Cell.setFont(ws, "D7", { bold: true });
      const afterWrite = [Cell.getValue(ws, "B5"), Cell.getType(ws, "D7"), Cell.isMerged(ws, "D7")];
      Row.insert(ws, 6, ["i"]);
      Column.splice(ws, 3, 0, ["k"]);
      Row.splice(ws, 8, 1);
      results.push([
        afterWrite,
        Worksheet.getMergedRegions(ws),
        Range.getValues(ws, "A1:G10"),
        Worksheet.rowCount(ws)
      ]);
    }
    expect(results[1]).toEqual(results[0]);
  });

  it("holds nothing once unmerged, where a cell the file wrote stays", async () => {
    const counts: number[] = [];
    for (const writesCoveredCells of [true, false]) {
      const ws = Workbook.listWorksheets(
        await Workbook.read(await mergedSheet(writesCoveredCells))
      )[0]!;
      Worksheet.unmerge(ws, "C6");
      expect(Cell.getValue(ws, "C6")).toBeNull();
      expect(Cell.isMerged(ws, "B5")).toBe(false);
      counts.push(Worksheet.rowCount(ws));
    }
    expect(counts).toEqual([8, 5]);
  });

  it("is not written, as Excel writes none", async () => {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "B2", "m");
    Worksheet.merge(ws, "B2:D4");
    const parts = await Archive.unpackZip(await Workbook.toBuffer(wb));
    const xml = new TextDecoder().decode(parts.get(SHEET)!.data);
    expect(xml.match(/<c /g)).toHaveLength(1);
    expect(xml).toContain('<mergeCell ref="B2:D4"/>');
    expect(xml).toContain('<dimension ref="B2:D4"/>');
  });

  it("is left to the merge by an empty value of a replaced row, and keeps a value given to it", () => {
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    Worksheet.merge(ws, "A1:C2");
    Row.setValues(ws, 1, ["Title", null, null]);
    expect([Cell.getValue(ws, "A1"), Cell.getValue(ws, "C1"), Cell.isMerged(ws, "C1")]).toEqual([
      "Title",
      "Title",
      true
    ]);
    // A value is the slot's own, as a replaced row's values always were, and not a write over the title.
    Row.setValues(ws, 2, [null, "own"]);
    expect([Cell.getValue(ws, "A1"), Cell.getValue(ws, "B2")]).toEqual(["Title", "own"]);
  });

  it("is given a cell where a merge copies a format onto it", () => {
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    Cell.setValue(ws, "B2", "m");
    Cell.setFill(ws, "B2", { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } });
    Worksheet.merge(ws, "B2:C3");
    expect(Cell.getFill(ws, "C3")).toEqual(Cell.getFill(ws, "B2"));
    expect(Row.getModel(ws, 3)?.cells).toHaveLength(2);
  });
});

describe("a merge's first cell", () => {
  it("lends its text to every slot it covers", () => {
    // The master's value stringified: "[object Object]" for a formula, a hyperlink or rich text.
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    Cell.setValue(ws, "C6", { formula: "B2+11", result: 11 });
    Worksheet.merge(ws, "C6:E9");
    expect(["C6", "D6", "C7", "E9"].map(a => Cell.getText(ws, a))).toEqual([
      "11",
      "11",
      "11",
      "11"
    ]);
    Cell.setValue(ws, "C6", { text: "x", hyperlink: "https://a.test" });
    expect(Cell.getText(ws, "D8")).toBe("x");
    Cell.setValue(ws, "C6", { richText: [{ text: "r" }] });
    expect(Cell.getText(ws, "E7")).toBe("r");
  });

  it("is still the merge's after its row's values are replaced", async () => {
    // The row was given new cells and the merge's cells went on naming the old first cell, reading its old value.
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    Column.setNumFmt(ws, "B", "0.0");
    Cell.setValue(ws, "B6", 1);
    Worksheet.merge(ws, "B6:B8");
    Row.setValues(ws, 6, [null, 73]);
    expect(["B6", "B7", "B8"].map(a => Cell.getValue(ws, a))).toEqual([73, 73, 73]);
    expect(Cell.getMergeMasterAddress(ws, "B8")).toBe("B6");
    Row.setValues(ws, 6, []);
    expect(["B6", "B7", "B8"].map(a => Cell.getValue(ws, a))).toEqual([null, null, null]);
    expect(Cell.isMerged(ws, "B6")).toBe(true);
  });

  it("is still the merge's on a streaming writer after its row's values are replaced", async () => {
    const wb = new Stream.WorkbookWriter({ useStyles: true });
    const ws = Workbook.addWorksheet(wb, "S");
    ws.addRow([1, 2]);
    Worksheet.merge(ws, "A1:C4");
    Row.setValues(ws, 1, [9]);
    expect(Cell.getValue(ws, "C4")).toBe(9);
    Stream.commitRow(ws.getRow(2));
    expect(Cell.getValue(ws, "B3")).toBe(9);
    const back = Workbook.listWorksheets(await Workbook.read(await wb.toBuffer()))[0]!;
    expect(Cell.getValue(back, "A1")).toBe(9);
    expect(Cell.getValue(back, "C4")).toBe(9);
  });
});

describe("a value a file stores in a covered slot", () => {
  it.each(["xlsx", "xlsb", "xls"] as const)("is kept by the %s reader", async format => {
    // A slot `Row.setValues` gave a value of its own is written with it; reading it back merged the value away.
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A10", "m");
    Worksheet.merge(ws, "A10:A13");
    Row.setValues(ws, 11, [64]);
    expect(Cell.getValue(ws, "A11")).toBe(64);
    const back = Workbook.getWorksheet(
      await Workbook.read(await Workbook.toBuffer(wb, { format })),
      "S"
    )!;
    expect(["A10", "A11", "A12"].map(a => Cell.getValue(back, a))).toEqual(["m", 64, "m"]);
    expect(Worksheet.getMergedRegions(back)).toEqual([{ top: 10, left: 1, bottom: 13, right: 1 }]);
  });
});

describe("a merge's reservation", () => {
  function heldCells(ws: WorksheetData): number {
    return ws._rows.reduce((n, row) => n + (row?.cells.filter(Boolean).length ?? 0), 0);
  }

  it.each([
    ["nothing formatted", () => {}],
    ["a formatted top-left cell", (ws: WorksheetData) => Cell.setNumFmt(ws, "B2", "0.0")],
    [
      "borders around the range",
      (ws: WorksheetData) => Cell.setBorder(ws, "D5", { top: { style: "thin" } })
    ],
    [
      "formatted rows and columns that cross, beside cells of their own",
      (ws: WorksheetData) => {
        Row.setFont(ws, 3, { bold: true });
        Row.setFont(ws, 5, { italic: true });
        Column.setNumFmt(ws, "C", "0.00");
        Column.setNumFmt(ws, "E", "0%");
        Cell.setValue(ws, "C4", 1);
        Cell.setValue(ws, "E3", 2);
        Cell.setValue(ws, "D6", 3);
        Row.setHeight(ws, 6, 30);
      }
    ]
  ])("is the number of cells it makes, with %s", (_, prepare) => {
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    Cell.setValue(ws, "B2", "m");
    Cell.setValue(ws, "Z9", "outside");
    prepare(ws);
    const before = heldCells(ws);
    const range = { top: 2, left: 2, bottom: 7, right: 6 } as RangeData;
    const counted = mergeCellCount(ws, range);
    expect(heldCells(ws)).toBe(before);
    mergeRange(ws, range);
    expect(counted).toBe(heldCells(ws) - before);
  });

  it.each([
    ["on an empty sheet", () => {}],
    ["in a row held for its height", (ws: WorksheetData) => Row.setHeight(ws, 2, 30)],
    ["in a formatted row", (ws: WorksheetData) => Row.setFont(ws, 2, { bold: true })],
    ["in a formatted column", (ws: WorksheetData) => Column.setNumFmt(ws, "B", "0.0")]
  ])("counts the master it makes when the sheet holds none, %s", (_, prepare) => {
    // A merge always makes its master; a reader's budget counted only the slots it gave a cell.
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    prepare(ws);
    const before = heldCells(ws);
    const range = { top: 2, left: 2, bottom: 4, right: 3 } as RangeData;
    const counted = mergeCellCount(ws, range);
    mergeRange(ws, range);
    expect(counted).toBe(heldCells(ws) - before);
    expect(counted).toBeGreaterThan(0);
  });

  it("counts merges before any is made as each counts when it is made", () => {
    // Formatted masters, formatted rows and columns, borders and cells of their own, across several merges: counted
    // before any is made — as an HTML page's are — the total is what making them all adds.
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    Row.setFont(ws, 3, { bold: true });
    Column.setNumFmt(ws, "F", "0%");
    Cell.setValue(ws, "B2", "m");
    Cell.setNumFmt(ws, "B2", "0.0");
    Cell.setValue(ws, "E2", "n");
    Cell.setValue(ws, "E5", 1);
    Cell.setValue(ws, "H2", "o");
    Cell.setBorder(ws, "I6", { right: { style: "thin" } });
    const ranges = [
      { top: 2, left: 2, bottom: 4, right: 3 },
      { top: 2, left: 5, bottom: 7, right: 6 },
      { top: 2, left: 8, bottom: 6, right: 9 }
    ] as RangeData[];
    const before = heldCells(ws);
    const counted = ranges.reduce((n, range) => n + mergeCellCount(ws, range), 0);
    ranges.forEach(range => mergeRange(ws, range));
    expect(counted).toBe(heldCells(ws) - before);
  });
});

describe("many merges", () => {
  it("are unmerged from the bottom up, between writes, without re-measuring the rest", () => {
    // Each write asks how far the merges reach, just after the one at their edge went: that re-measured all of them,
    // and twenty thousand took thirty-five seconds.
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    for (let r = 1; r <= 40_000; r += 2) {
      Worksheet.merge(ws, { top: r, left: 1, bottom: r + 1, right: 2 });
    }
    const started = performance.now();
    for (let r = 39_999; r >= 1; r -= 2) {
      Worksheet.unmerge(ws, { top: r, left: 1, bottom: r, right: 1 });
      Cell.setValue(ws, { row: r, col: 5 }, r);
    }
    expect(performance.now() - started).toBeLessThan(5000);
    expect(Worksheet.getMergedRegions(ws)).toEqual([]);
    expect(Worksheet.rowCount(ws)).toBe(39_999);
  });
});

describe("a merge over the whole sheet", () => {
  it("costs what the sheet holds under it, not its perimeter", () => {
    // Each of these merges has two million slots on its edges and a hundred thousand rows with no cell in them; the
    // merge looks at the cells there are. Three hundred used to take half a minute.
    const ws = Workbook.addWorksheet(Workbook.create(), "S");
    Cell.setValue(ws, "A1", "first");
    const started = performance.now();
    for (let col = 1; col <= 300; col++) {
      Worksheet.merge(ws, { top: 1, left: col, bottom: 1_048_576, right: col });
    }
    for (let row = 1; row <= 300; row++) {
      Worksheet.merge(ws, {
        top: 1_048_576 - row,
        left: 301,
        bottom: 1_048_576 - row,
        right: 16_384
      });
    }
    expect(performance.now() - started).toBeLessThan(5000);
    expect(Worksheet.getMergedRegions(ws)).toHaveLength(600);
    expect(Cell.getValue(ws, "A1048576")).toBe("first");
    expect(Row.getModel(ws, 1_048_576)).toBeUndefined();
  });

  async function wholeSheet(format: "xlsx" | "xlsb"): Promise<Uint8Array> {
    const wb = Workbook.create();
    const ws = Workbook.addWorksheet(wb, "S");
    Cell.setValue(ws, "A1", "all");
    Worksheet.merge(ws, "A1:B2");
    const bytes = await Workbook.toBuffer(wb, { format });
    if (format === "xlsx") {
      return withSheet(bytes, xml =>
        xml.replace('<mergeCell ref="A1:B2"/>', '<mergeCell ref="A1:XFD1048576"/>')
      );
    }
    const parts = await Archive.unpackZip(bytes);
    return Archive.packZipSync(
      [...parts].map(([name, entry]): [string, Uint8Array] => {
        const data = entry.data.slice();
        if (name === "xl/worksheets/sheet1.bin") {
          for (const record of iterateInterpretableRecords(data, name)) {
            if (recordSpec(record.id)?.name === "BrtMergeCell") {
              // `rwLast` and `colLast`, the second and fourth 32-bit fields, zero-based.
              const view = new DataView(record.payload.buffer, record.payload.byteOffset);
              view.setUint32(4, 1_048_575, true);
              view.setUint32(12, 16_383, true);
            }
          }
        }
        return [name, data];
      })
    );
  }

  it.each(["xlsx", "xlsb"] as const)(
    "%s: is read and written back as one merge, not seventeen billion cells",
    async format => {
      const wb = await Workbook.read(await wholeSheet(format));
      const ws = Workbook.listWorksheets(wb)[0]!;
      expect(Worksheet.rowCount(ws)).toBe(1_048_576);
      expect(Worksheet.columnCount(ws)).toBe(16_384);
      expect(Cell.getValue(ws, "XFD1048576")).toBe("all");
      expect(Cell.getMergeMasterAddress(ws, "XFD1048576")).toBe("A1");
      expect(Row.getValues(ws, 1_048_576)).toHaveLength(16_384);
      for (const out of ["xlsx", "xlsb"] as const) {
        const back = await Workbook.read(await Workbook.toBuffer(wb, { format: out }));
        expect(Worksheet.getMergedRegions(Workbook.listWorksheets(back)[0]!)).toEqual([
          { top: 1, left: 1, bottom: 1_048_576, right: 16_384 }
        ]);
      }
    }
  );
});
